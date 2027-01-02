import React, { startTransition, useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { onAuthStateChanged, User } from 'firebase/auth';
import {
  AlertTriangle,
  Archive,
  ArrowLeft,
  BarChart3,
  BookMarked,
  BookOpen,
  Bot,
  Calculator,
  Check,
  CheckCircle2,
  ChevronDown,
  ClipboardList,
  Cloud,
  Code2,
  Command,
  Copy,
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
  Minus,
  Monitor,
  Package,
  PackageCheck,
  Palette,
  PanelLeftClose,
  PanelLeftOpen,
  Pin,
  Printer,
  QrCode,
  Radio,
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
  Smartphone,
  Stamp,
  Star,
  Table2,
  Trash2,
  TrendingUp,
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
  PersistedSapBillingRecoSnapshot,
  PreDemandLineOverride,
  QuickPlanMode,
  RouteFreightRateCard,
  RoutePlanLine,
  RowWiseDemandLine,
  SapBillingExcelLine,
  SapBillingMatchedLineObd,
  SapBillingPlantSyncItem,
  SheetTabId,
  ShortNameAliases,
  ToastNotice,
  UndoActionSnapshot,
  UserRolePreset,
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
  isFirestoreInternalAssertionError,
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
  BotCloudSyncState,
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
  pullWorkspaceStateFromCloud,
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
  computeCreatedShortVariantsSnapshot,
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
  formatDisplayDate,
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
  parseInlinePartyTokenSpec,
  parseUnitWeightKg,
  pickHigherDemandStatus,
  previewQuickInputDemand,
  reconcileCleanedDataForDeductedChange,
  routeMatches,
  syncManualEntryIntoPendingList,
  tokenizeInSequence,
} from './utils/demandEngine';
import {
  applyFairRationingToMatrix,
  buildCombinedRecoArchiveWithBackups,
  buildDailyDispatchAudit,
  buildEffectiveFgStock,
  buildFgDiffSummary,
  buildFullWorkspaceJsonPayload,
  buildMonthlyMisSummary,
  buildPendingBaseline,
  buildShiftHandoverText,
  buildUnmatchedSapDemandGroups,
  buildWhatsAppDispatchSlip,
  computePendingDiff,
  createDemandsFromSapBillingGroups,
  createEmptyWorkspaceOpsConfig,
  DEFAULT_WORKSPACE_OPS_CONFIG,
  enrichVariantShortagesWithPipeline,
  findMatchingExistingDemandForSapGroup,
  fitAvailableFgFifoToMatrix,
  mergeMultipleDemandsInArchive,
  mergeObdStrings,
  mergeSapRowsIntoExistingDemand,
  parseFullWorkspaceJsonPayload,
  reconcileSapBillingAgainstArchive,
} from './utils/opsEngine';
import { idbDeleteKey, idbGetJson, idbSetJson } from './utils/localDbStorage';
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
import {
  fitAllPrintableSheetsInDocument,
  resetAllPrintableSheetsInDocument,
} from './utils/printAutoFit';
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
import { OpsRadarReportsView, OpsRadarSubTab } from './components/OpsRadarReportsView';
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
  DeliveryProofSlipsModal,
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
  DEMAND_PRINT_SETTINGS_STORAGE_KEY,
  loadDemandPrintSettings,
} from './utils/demandPrintSettings';
import { ManualDemandModal } from './components/ManualDemandModal';
import {
  ManualExcelPlanSubmitPayload,
  ManualExcelUploadModal,
} from './components/ManualExcelUploadModal';
import { PasteVa05RowsModal } from './components/PasteVa05RowsModal';
import {
  autoLinkManualRecordsToRealSapSos,
  mergePastedPendingRows,
  Va05DemandImpact,
} from './utils/sanityGuard';
import { GlobalSearchModal } from './components/GlobalSearchModal';
import { QuickCopyButton } from './components/CopyableValue';
import { LoadingFloorView, FreightSettlementView } from './components/LoadingFloorAndFreightViews';
import { TruckLoadingSequenceView } from './components/TruckLoadingSequenceView';
import {
  SapBillingMismatchSyncItem,
  SapBillingReconcilerModal,
  WhatsAppOrderParserModal,
} from './components/SmartOpsModals';
import { HardCopyDemandModal } from './components/HardCopyDemandModal';
import { MasterSheetView } from './components/MasterSheetView';
import { SelfBuilderView } from './components/SelfBuilderView';
import { SkippedOrdersModal } from './components/SkippedOrdersModal';
import { ThemeSettingsModal } from './components/ThemeSettingsModal';
import {
  DisplayElementCustomizer,
  SCREEN_ACTUAL_PRESET,
  ScreenGroupTabId,
} from './components/DisplayElementCustomizer';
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
  normalizeSalesOrderKey,
} from './utils/soCopyTracker';
import { OfflineIndicator, PWAInstallButton } from './components/PWAInstallControls';
import { SoundControlsPopover } from './components/VisualEffects';
import { classifyToastSound, loadSoundSettings, playSoundFx, saveSoundSettings, speakAlert } from './utils/soundFx';
import { OfflinePortableModal } from './components/OfflinePortableModal';
import { WatchFolderModal } from './components/WatchFolderModal';
import { SapCleanSummaryModal, SapSummaryModalTab } from './components/SapCleanSummaryModal';
import {
  SpotlightActionItem,
  SpotlightCommandModal,
  SpotlightTCodeItem,
} from './components/SpotlightCommandModal';
import { TruckBalancerModal } from './components/TruckBalancerModal';
import { PartyHistoryDrawer, PartyHistoryTarget } from './components/PartyHistoryDrawer';
import {
  CalcLoadRequest,
  FloatingCalculatorWidget,
} from './components/FloatingCalculatorWidget';
import { MultiFileSapDropModal } from './components/MultiFileSapDropModal';
import { DailyAuditModal } from './components/DailyAuditModal';
import { FloatingSapPunchStrip } from './components/FloatingSapPunchStrip';
import { FioriVl01nBotModal } from './components/FioriVl01nBotModal';
import { InAppBotHudWidget, InAppHudTab } from './components/InAppBotHudWidget';
import {
  buildTargetedBotArg,
  RemoteBotControlModal,
} from './components/RemoteBotControlModal';
import {
  BotRemoteAction,
  fetchBotRemoteRelayOnce,
  formatVl01nStatusForRelay,
  loadPcRemoteReceiverEnabled,
  publishPcBotRelayStatus,
  savePcRemoteReceiverEnabled,
  sendRemoteBotCommand,
  subscribeToBotRemoteRelay,
  WorkspaceBotRelayState,
} from './utils/botRemoteRelay';
import {
  BILL_BOT_LIVE_STATUS_KEY,
  BillBotLiveStatus,
  computeLiveBotTodayStats,
  LiveBotStatusStrip,
  readCachedBillLiveStatus,
  readCachedSapSyncLiveStatus,
  readCachedVl01nLiveStatus,
  VL01N_BOT_LIVE_STATUS_KEY,
  Vl01nBotLiveStatus,
} from './components/LiveBotStatusStrip';
import {
  buildCsvFileFromSapSyncPayload,
  SAP_SYNC_LIVE_STATUS_KEY,
  SAP_SYNC_PAYLOAD_KEY,
  SapSyncBotLiveStatus,
  SapSyncDatasetPayload,
} from './utils/fioriSapSyncExtension';
import { SapVl01nDemoModal } from './components/SapVl01nDemoSandbox';
import {
  applySkuLedgerToQueuePayload,
  buildFioriVl01nQueuePayload,
  buildManualDoneEntriesForOrder,
  buildManualDoneEntriesForTruck,
  buildUnifiedVl01nQueueState,
  cacheVl01nQueueForPull,
  clearVl01nDemandMemoryInExtension,
  clearVl01nQueueInExtension,
  DEFAULT_DC10_SEPARATE_OBD_SKUS,
  DemandBotSignalEntry,
  FioriVl01nSalesOrderJob,
  FioriVl01nTruckQueue,
  loadDc10SeparateSkuPatterns,
  mergeSkuLedgerByUpdatedAt,
  NEW_ORDER_ALERTS_MIRROR_KEY,
  publishVl01nDemandSignal,
  publishVl01nQueueToExtension,
  REOBD_DEMANDS_MIRROR_KEY,
  requestVl01nSyncFromExtension,
  saveDc10SeparateSkuPatterns,
  SKU_LEDGER_MIRROR_KEY,
  SkuLedgerEntry,
  syncLiveVl01nQueueToExtension,
  syncSkuLedgerToExtension,
  Vl01nQueueScope,
} from './utils/fioriVl01nExtension';
import { ThermalTicketModal } from './components/ThermalTicketModal';
import {
  DEFAULT_EXCEL_SHEET_LAYOUT,
  ExcelBottomSheetBar,
  ExcelFocusedCellInfo,
  ExcelRibbonTabId,
  ExcelSheetCanvasFrame,
  ExcelSheetLayoutPrefs,
  ExcelTableColWidthMap,
  ExcelTopRibbon,
  loadExcelSheetLayout,
  loadExcelTableColWidths,
  saveExcelSheetLayout,
  saveExcelTableColWidths,
} from './components/ExcelWorkbookChrome';
import {
  SAP_TCODE_CATALOG,
  SapBottomStatusBar,
  SapFloorplanTabId,
  SapSheetCanvasFrame,
  SapTopShellBar,
} from './components/SapFioriChrome';
import {
  getOsEditionPreset,
  getOsWallpaperPreset,
  loadOsEdition,
  loadOsWallpaper,
  OsBottomDock,
  OsDesktopCanvasFrame,
  OsEditionId,
  OsTopMenuBar,
  OsWallpaperId,
  saveOsEdition,
  saveOsWallpaper,
} from './components/OsWorkspaceChrome';
import {
  loadOsAdvanceSettings,
  loadOsLockPin,
  loadOsMotionEnabled,
  loadOsShiftNotes,
  OsAdvanceSettings,
  OsClipboardDrawer,
  OsClipboardItem,
  OsLockScreenOverlay,
  OsNightLightFilter,
  OsPowerMenuModal,
  OsPowerPhase,
  OsPowerTransitionOverlay,
  OsSettingsModal,
  OsShiftNoteItem,
  OsShiftNotesDrawer,
  OsShiftNoteTag,
  saveOsAdvanceSettings,
  saveOsLockPin,
  saveOsMotionEnabled,
  saveOsShiftNotes,
} from './components/OsSystemExperience';
import {
  loadFlexToolbarOpen,
  loadTableBoxHeights,
  saveFlexToolbarOpen,
  saveTableBoxHeights,
  StandardGridFlexToolbar,
  TableBoxHeightMap,
  UniversalGridFlexSurface,
} from './components/GridFlexSurface';
import {
  AdminConsoleModal,
  AppHealthSnapshot,
  AuthAccountModal,
  AuthModalTab,
} from './components/AuthAccountModal';
import {
  exportAndroidApkBuilderKit,
  exportExactOfflineHtmlApp,
  exportPortableExeBuilderKit,
  exportWindowsPortableLauncherKit,
} from './utils/offlineHtmlExporter';
import { exportCompleteOfflineExcelSoftwareZip } from './utils/vbaExporter';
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
  getSpreadsheetFileAccept,
  getWatchProcessedHash,
  getWatchProcessedKind,
  getWatchProcessedName,
  isAndroidMobileRuntime,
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
  LAPTOP_COMFORT_DISPLAY_SIZE,
  getSavedDefaultDisplaySize,
  getSavedDefaultThemeId,
  getThemeDefinition,
  isDisplaySizeEqual,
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
  TabBarLayoutMode,
  TabBarScopeMode,
  TabBarSizeMode,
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
  lastSapReco: 'gaadidispatch_v24_last_sap_reco',
  rolePreset: 'gaadidispatch_v25_role_preset',
};

const FG_DEDUCTION_MODE_TS_KEY = 'gaadidispatch_v17_fg_mode_ts';
const FG_BASELINE_AT_KEY = 'gaadidispatch_v26_fg_baseline_at';
const FG_BASELINE_TS_KEY = 'gaadidispatch_v26_fg_baseline_ts';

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
  { id: 'ops_radar', label: 'Ops Radar & Reports', sheetCode: 'Ops_Radar_Reports', shortcut: 'Ctrl+Alt+8', icon: TrendingUp },
  { id: 'row_wise', label: 'Row-Wise Demand', sheetCode: 'Demand_Row_Wise', shortcut: 'Alt+5', icon: List },
  { id: 'all_merged', label: 'All Merged', sheetCode: 'All_Demands_Merged', shortcut: 'Alt+⇧+G', icon: Layers },
  { id: 'all_individual', label: 'All Individual', sheetCode: 'All_Demands_Individual', shortcut: 'Alt+⇧+I', icon: Layers },
  { id: 'sap_punch', label: 'SAP Punch List', sheetCode: 'OBD_Punch_Sheet', shortcut: 'Alt+6', icon: ClipboardList },
  { id: 'vl06o_reco', label: 'VL06O Reco', sheetCode: 'VL06O_Reconciliation', shortcut: 'Alt+V', icon: FileSpreadsheet },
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
    'ops_radar',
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
    'ops_radar',
    'all_individual',
    'freight_ledger',
    'master_sheet',
    'daily_summary',
    'demand_archive',
  ],
};

const ROLE_PRESET_TABS: Record<UserRolePreset, SheetTabId[] | null> = {
  FULL_ADMIN: null,
  DISPATCH_PLANNER: [
    'quick_input',
    'route_planner',
    'fg_pipeline',
    'demand_view',
    'row_wise',
    'all_individual',
    'all_merged',
    'remaining_balance',
    'cleaned_data',
    'demand_archive',
    'daily_summary',
    'ops_radar',
    'master_sheet',
  ],
  SAP_OPERATOR: [
    'sap_punch',
    'vl06o_reco',
    'quick_input',
    'demand_view',
    'partial_materials',
    'dispatch_register',
    'ops_radar',
    'demand_archive',
    'cleaned_data',
  ],
  LOADING_SUPERVISOR: [
    'loading_floor',
    'loading_sequence',
    'demand_view',
    'ops_radar',
    'all_individual',
    'daily_summary',
    'product_tally',
    'master_sheet',
    'demand_archive',
  ],
  ACCOUNTS_FREIGHT: [
    'freight_ledger',
    'dispatch_register',
    'ops_radar',
    'vl06o_reco',
    'master_sheet',
    'daily_summary',
    'demand_archive',
    'self_builder',
  ],
};

const ROLE_PRESET_LABELS: Array<{ id: UserRolePreset; label: string }> = [
  { id: 'FULL_ADMIN', label: 'Full Admin' },
  { id: 'DISPATCH_PLANNER', label: 'Planner' },
  { id: 'SAP_OPERATOR', label: 'SAP Ops' },
  { id: 'LOADING_SUPERVISOR', label: 'Supervisor' },
  { id: 'ACCOUNTS_FREIGHT', label: 'Accounts' },
];

const EMPTY_STRING_SET = new Set<string>();

export function App() {
  const [activeTab, setActiveTab] = useState<SheetTabId>('quick_input');
  const [pendingNavTab, setPendingNavTab] = useState<SheetTabId | null>(null);
  const [tabHistory, setTabHistory] = useState<SheetTabId[]>([]);
  const prevActiveTabForHistoryRef = useRef<SheetTabId>('quick_input');
  const skipNextHistoryPushRef = useRef<boolean>(false);
  const visualActiveTab = pendingNavTab ?? activeTab;
  const switchTabInstant = useCallback((nextTab: SheetTabId) => {
    setPendingNavTab(nextTab);
    startTransition(() => {
      setActiveTab(nextTab);
    });
  }, []);
  useEffect(() => {
    setPendingNavTab(null);
    const prevTab = prevActiveTabForHistoryRef.current;
    if (prevTab !== activeTab) {
      if (!skipNextHistoryPushRef.current) {
        setTabHistory((hist) => {
          const filtered = hist[hist.length - 1] === prevTab ? hist : [...hist, prevTab];
          return filtered.length > 25 ? filtered.slice(-25) : filtered;
        });
      }
      skipNextHistoryPushRef.current = false;
      prevActiveTabForHistoryRef.current = activeTab;
    }
  }, [activeTab]);
  const [sidebarOpen, setSidebarOpen] = useState(false);
  const [deskMode, setDeskMode] = useState<DeskMode>(() => {
    try {
      const saved = localStorage.getItem(STORAGE_KEYS.deskMode);
      return saved === 'GODOWN' || saved === 'GATE' ? saved : 'BILLING';
    } catch {
      return 'BILLING';
    }
  });
  const [userRolePreset, setUserRolePreset] = useState<UserRolePreset>(() => {
    try {
      const saved = localStorage.getItem(STORAGE_KEYS.rolePreset) as UserRolePreset | null;
      if (saved && saved in ROLE_PRESET_TABS) return saved;
      return 'FULL_ADMIN';
    } catch {
      return 'FULL_ADMIN';
    }
  });
  const [showAllDeskTabs, setShowAllDeskTabs] = useState(false);
  const [showMultiSapDropModal, setShowMultiSapDropModal] = useState(false);
  const [showDailyAuditModal, setShowDailyAuditModal] = useState(false);
  const [showMobileToolsPopover, setShowMobileToolsPopover] = useState(false);
  const mobileToolsPopoverRef = useRef<HTMLDivElement | null>(null);
  const [showDesktopToolsPopover, setShowDesktopToolsPopover] = useState(false);
  const desktopToolsPopoverRef = useRef<HTMLDivElement | null>(null);
  const [cleanWorkMode, setCleanWorkMode] = useState<boolean>(() => {
    try {
      const saved = localStorage.getItem('gd_clean_work_mode');
      return saved === null ? true : saved === '1';
    } catch {
      return true;
    }
  });
  const handleToggleCleanWorkMode = useCallback(() => {
    setCleanWorkMode((prev) => {
      const next = !prev;
      try {
        localStorage.setItem('gd_clean_work_mode', next ? '1' : '0');
      } catch {
        // Ignore storage error
      }
      return next;
    });
  }, []);

  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_KEYS.deskMode, deskMode);
    } catch {
      // Ignore storage error
    }
  }, [deskMode]);

  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_KEYS.rolePreset, userRolePreset);
    } catch {
      // Ignore storage error
    }
  }, [userRolePreset]);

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
  const [showCustomizeTabsPopover, setShowCustomizeTabsPopover] = useState(false);
  const [activeTabGroupTab, setActiveTabGroupTab] = useState<ScreenGroupTabId>('all');
  const customizeTabsPopoverRef = useRef<HTMLDivElement | null>(null);
  const [showUndoPopover, setShowUndoPopover] = useState(false);
  const undoPopoverRef = useRef<HTMLDivElement | null>(null);

  // Focus / Clean Workspace Mode, 1-Click Excel Workbook Mode & Custom Quick-Pin Bar
  const [focusMode, setFocusMode] = useState(false);
  const [excelWorkspaceMode, setExcelWorkspaceMode] = useState<boolean>(() => {
    try {
      return localStorage.getItem('gaadidispatch_v23_excel_workspace_mode') === '1';
    } catch {
      return false;
    }
  });
  const [sapWorkspaceMode, setSapWorkspaceMode] = useState<boolean>(() => {
    try {
      const sapOn = localStorage.getItem('gaadidispatch_v26_sap_workspace_mode') === '1';
      const xlOn = localStorage.getItem('gaadidispatch_v23_excel_workspace_mode') === '1';
      const osOn = localStorage.getItem('gaadidispatch_v27_os_workspace_mode') === '1';
      return sapOn && !xlOn && !osOn;
    } catch {
      return false;
    }
  });
  const [osWorkspaceMode, setOsWorkspaceMode] = useState<boolean>(() => {
    try {
      const rawOs = localStorage.getItem('gaadidispatch_v27_os_workspace_mode');
      const xlOn = localStorage.getItem('gaadidispatch_v23_excel_workspace_mode') === '1';
      const sapOn = localStorage.getItem('gaadidispatch_v26_sap_workspace_mode') === '1';
      if (xlOn || sapOn) return false;
      const isApk = typeof window !== 'undefined' && Boolean(window.GaadiAndroidBridge);
      if (isApk) {
        const migrated = localStorage.getItem('gaadidispatch_v17_apk_coloros_boot');
        if (!migrated) {
          localStorage.setItem('gaadidispatch_v17_apk_coloros_boot', '1');
          localStorage.setItem('gaadidispatch_v27_os_workspace_mode', '1');
          localStorage.setItem('gaadidispatch_v28_os_edition', 'color_os');
          localStorage.setItem('gaadidispatch_v27_os_wallpaper', 'coloros_coral_wave');
          return true;
        }
      }
      if (rawOs === '1') return true;
      if (rawOs === null && isApk) {
        return true;
      }
      return false;
    } catch {
      return false;
    }
  });
  const [osEdition, setOsEdition] = useState<OsEditionId>(() => {
    try {
      const saved = localStorage.getItem('gaadidispatch_v28_os_edition');
      if (!saved && typeof window !== 'undefined' && Boolean(window.GaadiAndroidBridge)) {
        return 'color_os';
      }
    } catch {
      // ignore
    }
    return loadOsEdition();
  });
  const [osWallpaperId, setOsWallpaperId] = useState<OsWallpaperId>(() => {
    try {
      const saved = localStorage.getItem('gaadidispatch_v27_os_wallpaper');
      if (!saved && typeof window !== 'undefined' && Boolean(window.GaadiAndroidBridge)) {
        return 'coloros_coral_wave';
      }
    } catch {
      // ignore
    }
    return loadOsWallpaper();
  });
  const [osDesktopMinimized, setOsDesktopMinimized] = useState(false);
  const [osWindowMaximized, setOsWindowMaximized] = useState(false);
  const [osStartMenuOpen, setOsStartMenuOpen] = useState(false);
  const [osSettingsOpen, setOsSettingsOpen] = useState(false);
  const [osPowerMenuOpen, setOsPowerMenuOpen] = useState(false);
  const [osLocked, setOsLocked] = useState(false);
  const [osPowerPhase, setOsPowerPhase] = useState<OsPowerPhase>('active');
  const [osLockPin, setOsLockPin] = useState<string>(() => loadOsLockPin());
  const [osMotionEnabled, setOsMotionEnabled] = useState<boolean>(() => loadOsMotionEnabled());
  const [osAdvanceSettings, setOsAdvanceSettings] = useState<OsAdvanceSettings>(() =>
    loadOsAdvanceSettings()
  );
  const [osClipboardOpen, setOsClipboardOpen] = useState(false);
  const [osShiftNotesOpen, setOsShiftNotesOpen] = useState(false);
  const [osShiftNotes, setOsShiftNotes] = useState<OsShiftNoteItem[]>(() => loadOsShiftNotes());
  const [osClipboardHistory, setOsClipboardHistory] = useState<OsClipboardItem[]>(() => {
    try {
      const raw = localStorage.getItem('gaadidispatch_v28_os_clipboard');
      if (!raw) return [];
      const parsed = JSON.parse(raw);
      return Array.isArray(parsed) ? parsed.slice(0, 15) : [];
    } catch {
      return [];
    }
  });
  const osPowerTimerRef = useRef<number | null>(null);
  useEffect(() => {
    return () => {
      if (osPowerTimerRef.current !== null) {
        window.clearTimeout(osPowerTimerRef.current);
      }
    };
  }, []);
  const [excelRibbonTab, setExcelRibbonTab] = useState<ExcelRibbonTabId>('home');
  const [excelRibbonCollapsed, setExcelRibbonCollapsed] = useState(false);
  const [sapFloorplanTab, setSapFloorplanTab] = useState<SapFloorplanTabId>('dispatch');
  const [sapRibbonCollapsed, setSapRibbonCollapsed] = useState(false);
  const [excelFocusedCell, setExcelFocusedCell] = useState<ExcelFocusedCellInfo>({
    ref: 'A1',
    label: '',
    value: '',
  });
  const [excelSheetLayout, setExcelSheetLayout] = useState<ExcelSheetLayoutPrefs>(() =>
    loadExcelSheetLayout()
  );
  const [excelTableColWidths, setExcelTableColWidths] = useState<ExcelTableColWidthMap>(() =>
    loadExcelTableColWidths()
  );
  const [tableBoxHeights, setTableBoxHeights] = useState<TableBoxHeightMap>(() =>
    loadTableBoxHeights()
  );
  const [defaultBoxMaxHeightPx, setDefaultBoxMaxHeightPx] = useState<number>(0);
  const [flexToolbarOpen, setFlexToolbarOpen] = useState<boolean>(() => loadFlexToolbarOpen());
  const handleToggleFlexToolbar = useCallback(() => {
    setFlexToolbarOpen((prev) => {
      const next = !prev;
      saveFlexToolbarOpen(next);
      return next;
    });
  }, []);
  const handleChangeExcelSheetLayout = useCallback((next: ExcelSheetLayoutPrefs) => {
    setExcelSheetLayout(next);
    saveExcelSheetLayout(next);
  }, []);
  const handleChangeExcelTableColWidths = useCallback((next: ExcelTableColWidthMap) => {
    setExcelTableColWidths(next);
    saveExcelTableColWidths(next);
  }, []);
  const handleChangeTableBoxHeights = useCallback((next: TableBoxHeightMap) => {
    setTableBoxHeights(next);
    saveTableBoxHeights(next);
  }, []);
  const handleResetExcelGridSizing = useCallback(() => {
    setExcelSheetLayout(DEFAULT_EXCEL_SHEET_LAYOUT);
    saveExcelSheetLayout(DEFAULT_EXCEL_SHEET_LAYOUT);
    setDefaultBoxMaxHeightPx(0);
    setExcelTableColWidths((prev) => {
      const next: ExcelTableColWidthMap = {};
      Object.keys(prev).forEach((k) => {
        if (!k.startsWith(`${activeTab}::`)) next[k] = prev[k];
      });
      saveExcelTableColWidths(next);
      return next;
    });
    setTableBoxHeights((prev) => {
      const next: TableBoxHeightMap = {};
      Object.keys(prev).forEach((k) => {
        if (!k.startsWith(`${activeTab}::`)) next[k] = prev[k];
      });
      saveTableBoxHeights(next);
      return next;
    });
  }, [activeTab]);
  const handleChangeOsWallpaper = useCallback((id: OsWallpaperId) => {
    setOsWallpaperId(id);
    saveOsWallpaper(id);
  }, []);
  const handleChangeOsEdition = useCallback((edition: OsEditionId) => {
    setOsEdition(edition);
    saveOsEdition(edition);
    const defaultWp = getOsEditionPreset(edition).defaultWallpaper;
    setOsWallpaperId(defaultWp);
    saveOsWallpaper(defaultWp);
  }, []);
  const handleToggleOsMotion = useCallback((enabled: boolean) => {
    setOsMotionEnabled(enabled);
    saveOsMotionEnabled(enabled);
  }, []);
  const handleChangeOsLockPin = useCallback((pin: string) => {
    setOsLockPin(pin);
    saveOsLockPin(pin);
  }, []);
  const handleChangeOsAdvanceSettings = useCallback((next: OsAdvanceSettings) => {
    setOsAdvanceSettings(next);
    saveOsAdvanceSettings(next);
  }, []);
  const pushOsClipboardEntry = useCallback((rawText: string) => {
    const clean = rawText.trim();
    if (!clean) return;
    setOsClipboardHistory((prev) => {
      const existing = prev.find((i) => i.text === clean);
      const nextItem: OsClipboardItem = {
        id: existing?.id || `clip-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
        text: clean.slice(0, 1200),
        copiedAtIso: new Date().toISOString(),
        pinned: existing?.pinned || false,
      };
      const merged = [nextItem, ...prev.filter((i) => i.text !== clean)].slice(0, 15);
      try {
        localStorage.setItem('gaadidispatch_v28_os_clipboard', JSON.stringify(merged));
      } catch {
        // ignore storage quota errors
      }
      return merged;
    });
  }, []);
  const saveClipboardList = useCallback((next: OsClipboardItem[]) => {
    setOsClipboardHistory(next);
    try {
      localStorage.setItem('gaadidispatch_v28_os_clipboard', JSON.stringify(next));
    } catch {
      // ignore storage errors
    }
  }, []);
  const handleAddOsShiftNote = useCallback((tag: OsShiftNoteTag, text: string) => {
    const clean = text.trim();
    if (!clean) return;
    setOsShiftNotes((prev) => {
      const next: OsShiftNoteItem[] = [
        {
          id: `note-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
          tag,
          text: clean.slice(0, 320),
          createdAtIso: new Date().toISOString(),
        },
        ...prev,
      ].slice(0, 30);
      saveOsShiftNotes(next);
      return next;
    });
  }, []);
  const handleRemoveOsShiftNote = useCallback((id: string) => {
    setOsShiftNotes((prev) => {
      const next = prev.filter((item) => item.id !== id);
      saveOsShiftNotes(next);
      return next;
    });
  }, []);

  /* Auto-Lock Inactivity Idle Timer */
  useEffect(() => {
    if (!osWorkspaceMode || osPowerPhase !== 'active' || osLocked) return;
    const mins = osAdvanceSettings.autoLockMinutes;
    if (!mins || mins <= 0) return;

    let idleTimer = window.setTimeout(() => {
      setOsLocked(true);
    }, mins * 60 * 1000);

    const resetIdle = () => {
      window.clearTimeout(idleTimer);
      idleTimer = window.setTimeout(() => {
        setOsLocked(true);
      }, mins * 60 * 1000);
    };

    const events: Array<keyof WindowEventMap> = [
      'mousemove',
      'mousedown',
      'keydown',
      'touchstart',
      'scroll',
    ];
    events.forEach((ev) => window.addEventListener(ev, resetIdle, { passive: true }));
    return () => {
      window.clearTimeout(idleTimer);
      events.forEach((ev) => window.removeEventListener(ev, resetIdle));
    };
  }, [osWorkspaceMode, osPowerPhase, osLocked, osAdvanceSettings.autoLockMinutes]);

  /* Auto-Lock When Switching Browser Tabs / Hiding Window */
  useEffect(() => {
    if (!osWorkspaceMode || osPowerPhase !== 'active' || osLocked || !osAdvanceSettings.lockOnTabHide) {
      return;
    }
    const onVisibility = () => {
      if (document.visibilityState === 'hidden') {
        setOsLocked(true);
      }
    };
    document.addEventListener('visibilitychange', onVisibility);
    return () => document.removeEventListener('visibilitychange', onVisibility);
  }, [osWorkspaceMode, osPowerPhase, osLocked, osAdvanceSettings.lockOnTabHide]);

  /* Global OS Power Shortcuts: Alt+L / Ctrl+Shift+L (Lock), Alt+M (Desktop), Alt+V (Clipboard), Alt+N (Shift Notes) */
  useEffect(() => {
    if (!osWorkspaceMode || osPowerPhase !== 'active' || osLocked) return;
    const onKey = (ev: KeyboardEvent) => {
      const k = ev.key.toLowerCase();
      if ((ev.ctrlKey || ev.metaKey) && ev.shiftKey && !ev.altKey && k === 'l') {
        ev.preventDefault();
        setOsLocked(true);
        return;
      }
      if (!ev.altKey || ev.ctrlKey || ev.metaKey) return;
      if (k === 'l') {
        ev.preventDefault();
        setOsLocked(true);
      } else if (k === 'm') {
        ev.preventDefault();
        setOsDesktopMinimized((v) => !v);
      } else if (k === 'v') {
        ev.preventDefault();
        setOsClipboardOpen((v) => !v);
      } else if (k === 'n') {
        ev.preventDefault();
        setOsShiftNotesOpen((v) => !v);
      }
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [osWorkspaceMode, osPowerPhase, osLocked]);

  /* Real-time Cross-Tab Sync for OS Mode, Edition, Wallpaper, PIN, Settings, Notes & Clipboard */
  useEffect(() => {
    if (typeof window === 'undefined') return;
    const onStorage = (ev: StorageEvent) => {
      if (!ev.key) return;
      if (ev.key === 'gaadidispatch_v28_os_edition') {
        setOsEdition(loadOsEdition());
      } else if (ev.key === 'gaadidispatch_v27_os_wallpaper') {
        setOsWallpaperId(loadOsWallpaper());
      } else if (ev.key === 'gaadidispatch_v27_os_lock_pin') {
        setOsLockPin(loadOsLockPin());
      } else if (ev.key === 'gaadidispatch_v27_os_animations') {
        setOsMotionEnabled(loadOsMotionEnabled());
      } else if (ev.key === 'gaadidispatch_v28_os_advance_settings') {
        setOsAdvanceSettings(loadOsAdvanceSettings());
      } else if (ev.key === 'gaadidispatch_v28_os_shift_notes') {
        setOsShiftNotes(loadOsShiftNotes());
      } else if (ev.key === 'gaadidispatch_v28_os_clipboard') {
        try {
          const parsed = ev.newValue ? JSON.parse(ev.newValue) : [];
          if (Array.isArray(parsed)) setOsClipboardHistory(parsed.slice(0, 15));
        } catch {
          // ignore malformed clipboard JSON
        }
      } else if (ev.key === 'gaadidispatch_v27_os_workspace_mode') {
        const xlOn = localStorage.getItem('gaadidispatch_v23_excel_workspace_mode') === '1';
        const sapOn = localStorage.getItem('gaadidispatch_v26_sap_workspace_mode') === '1';
        setOsWorkspaceMode(!xlOn && !sapOn && ev.newValue === '1');
      }
    };
    window.addEventListener('storage', onStorage);
    return () => window.removeEventListener('storage', onStorage);
  }, []);

  /* Android APK Back Button -> Return to ColorOS 17 Mobile Home Screen before exiting */
  useEffect(() => {
    if (typeof window === 'undefined') return;
    window.__gdHandleOsAndroidBack = () => {
      if (!osWorkspaceMode || osPowerPhase !== 'active' || osLocked) return false;
      if (osStartMenuOpen) {
        setOsStartMenuOpen(false);
        return true;
      }
      if (!osDesktopMinimized) {
        setOsDesktopMinimized(true);
        return true;
      }
      return false;
    };
    return () => {
      if (window.__gdHandleOsAndroidBack) {
        delete window.__gdHandleOsAndroidBack;
      }
    };
  }, [osWorkspaceMode, osPowerPhase, osLocked, osStartMenuOpen, osDesktopMinimized]);

  /* Windows 11 Style Clipboard History Capture (document copy + navigator.clipboard.writeText) */
  useEffect(() => {
    if (!osWorkspaceMode || !osAdvanceSettings.winClipboardHistory) return;
    const onCopy = () => {
      const sel = window.getSelection()?.toString() || '';
      if (sel.trim()) pushOsClipboardEntry(sel);
    };
    document.addEventListener('copy', onCopy);

    const clipObj = typeof navigator !== 'undefined' ? navigator.clipboard : undefined;
    const originalWrite = clipObj && typeof clipObj.writeText === 'function'
      ? clipObj.writeText.bind(clipObj)
      : null;

    if (clipObj && originalWrite) {
      try {
        clipObj.writeText = (text: string) => {
          pushOsClipboardEntry(text);
          return originalWrite(text);
        };
      } catch {
        // ignore readonly clipboard object in restricted contexts
      }
    }

    return () => {
      document.removeEventListener('copy', onCopy);
      if (clipObj && originalWrite) {
        try {
          clipObj.writeText = originalWrite;
        } catch {
          // ignore
        }
      }
    };
  }, [osWorkspaceMode, osAdvanceSettings.winClipboardHistory, pushOsClipboardEntry]);
  const handleTriggerOsRestart = useCallback(() => {
    if (osPowerTimerRef.current !== null) window.clearTimeout(osPowerTimerRef.current);
    setOsPowerMenuOpen(false);
    setOsSettingsOpen(false);
    setOsStartMenuOpen(false);
    setOsLocked(false);
    setOsPowerPhase('restarting');
    osPowerTimerRef.current = window.setTimeout(() => {
      setOsPowerPhase('active');
      setOsDesktopMinimized(false);
    }, 1150);
  }, []);
  const handleTriggerOsPowerOff = useCallback(() => {
    if (osPowerTimerRef.current !== null) window.clearTimeout(osPowerTimerRef.current);
    setOsPowerMenuOpen(false);
    setOsSettingsOpen(false);
    setOsStartMenuOpen(false);
    setOsLocked(false);
    setOsPowerPhase('shutting_down');
    osPowerTimerRef.current = window.setTimeout(() => {
      setOsPowerPhase('powered_off');
    }, 950);
  }, []);
  const handleTriggerOsPowerOn = useCallback(() => {
    if (osPowerTimerRef.current !== null) window.clearTimeout(osPowerTimerRef.current);
    setOsPowerPhase('booting');
    osPowerTimerRef.current = window.setTimeout(() => {
      setOsPowerPhase('active');
    }, 1100);
  }, []);
  const toggleExcelWorkspaceMode = useCallback(() => {
    setExcelWorkspaceMode((prev) => {
      const next = !prev;
      try {
        localStorage.setItem('gaadidispatch_v23_excel_workspace_mode', next ? '1' : '0');
        if (next) {
          localStorage.setItem('gaadidispatch_v26_sap_workspace_mode', '0');
          localStorage.setItem('gaadidispatch_v27_os_workspace_mode', '0');
        }
      } catch {
        // ignore storage error
      }
      if (next) {
        setSapWorkspaceMode(false);
        setOsWorkspaceMode(false);
        setOsStartMenuOpen(false);
      }
      return next;
    });
  }, []);
  const toggleSapWorkspaceMode = useCallback(() => {
    setSapWorkspaceMode((prev) => {
      const next = !prev;
      try {
        localStorage.setItem('gaadidispatch_v26_sap_workspace_mode', next ? '1' : '0');
        if (next) {
          localStorage.setItem('gaadidispatch_v23_excel_workspace_mode', '0');
          localStorage.setItem('gaadidispatch_v27_os_workspace_mode', '0');
        }
      } catch {
        // ignore storage error
      }
      if (next) {
        setExcelWorkspaceMode(false);
        setOsWorkspaceMode(false);
        setOsStartMenuOpen(false);
      }
      return next;
    });
  }, []);
  const activateSapWorkspaceMode = useCallback(() => {
    setSapWorkspaceMode(true);
    setExcelWorkspaceMode(false);
    setOsWorkspaceMode(false);
    setOsStartMenuOpen(false);
    try {
      localStorage.setItem('gaadidispatch_v26_sap_workspace_mode', '1');
      localStorage.setItem('gaadidispatch_v23_excel_workspace_mode', '0');
      localStorage.setItem('gaadidispatch_v27_os_workspace_mode', '0');
    } catch {
      // ignore storage error
    }
  }, []);
  const toggleOsWorkspaceMode = useCallback(() => {
    setOsWorkspaceMode((prev) => {
      const next = !prev;
      try {
        localStorage.setItem('gaadidispatch_v27_os_workspace_mode', next ? '1' : '0');
        if (next) {
          localStorage.setItem('gaadidispatch_v23_excel_workspace_mode', '0');
          localStorage.setItem('gaadidispatch_v26_sap_workspace_mode', '0');
        }
      } catch {
        // ignore storage error
      }
      if (next) {
        setExcelWorkspaceMode(false);
        setSapWorkspaceMode(false);
        setOsDesktopMinimized(false);
      }
      setOsStartMenuOpen(false);
      return next;
    });
  }, []);
  const activateOsWorkspaceMode = useCallback(() => {
    setOsWorkspaceMode(true);
    setExcelWorkspaceMode(false);
    setSapWorkspaceMode(false);
    setOsDesktopMinimized(false);
    setOsStartMenuOpen(false);
    try {
      localStorage.setItem('gaadidispatch_v27_os_workspace_mode', '1');
      localStorage.setItem('gaadidispatch_v23_excel_workspace_mode', '0');
      localStorage.setItem('gaadidispatch_v26_sap_workspace_mode', '0');
    } catch {
      // ignore storage error
    }
  }, []);
  const activateOsEdition = useCallback((edition: OsEditionId) => {
    setOsEdition(edition);
    saveOsEdition(edition);
    const defaultWp = getOsEditionPreset(edition).defaultWallpaper;
    setOsWallpaperId(defaultWp);
    saveOsWallpaper(defaultWp);
    setOsWorkspaceMode(true);
    setExcelWorkspaceMode(false);
    setSapWorkspaceMode(false);
    setOsDesktopMinimized(false);
    setOsStartMenuOpen(false);
    try {
      localStorage.setItem('gaadidispatch_v27_os_workspace_mode', '1');
      localStorage.setItem('gaadidispatch_v23_excel_workspace_mode', '0');
      localStorage.setItem('gaadidispatch_v26_sap_workspace_mode', '0');
    } catch {
      // ignore storage error
    }
  }, []);
  const [pinnedTabs, setPinnedTabs] = useState<SheetTabId[]>(() => {
    const fallback: SheetTabId[] = [
      'quick_input',
      'route_planner',
      'fg_pipeline',
      'demand_view',
      'ops_radar',
      'vl06o_reco',
      'freight_ledger',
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
      if (clean.length === 0) return fallback;
      const migratedKey = 'gaadidispatch_v22_ops_radar_pin_added';
      if (!localStorage.getItem(migratedKey)) {
        localStorage.setItem(migratedKey, '1');
        if (!clean.includes('ops_radar')) {
          const insertAt = Math.min(4, clean.length);
          const withRadar = [...clean];
          withRadar.splice(insertAt, 0, 'ops_radar');
          return withRadar.slice(0, 12);
        }
      }
      return clean.slice(0, 12);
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

  const orderedNavItems = useMemo(() => {
    const byId = new Map(SHEET_NAV_ITEMS.map((item) => [item.id, item]));
    const seen = new Set<string>();
    const out: typeof SHEET_NAV_ITEMS = [];
    for (const rawId of displaySize.tabOrder || []) {
      const item = byId.get(rawId as SheetTabId);
      if (item && !seen.has(item.id)) {
        seen.add(item.id);
        out.push(item);
      }
    }
    for (const item of SHEET_NAV_ITEMS) {
      if (!seen.has(item.id)) {
        seen.add(item.id);
        out.push(item);
      }
    }
    return out;
  }, [displaySize.tabOrder]);

  const visibleOrderedNavItems = useMemo(() => {
    const hidden = new Set(displaySize.hiddenTabs || []);
    const roleAllowed = showAllDeskTabs ? null : ROLE_PRESET_TABS[userRolePreset];
    return orderedNavItems.filter((item) => {
      if (item.id === activeTab) return true;
      if (roleAllowed && !roleAllowed.includes(item.id)) return false;
      return item.id === 'quick_input' || !hidden.has(item.id);
    });
  }, [orderedNavItems, displaySize.hiddenTabs, activeTab, userRolePreset, showAllDeskTabs]);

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
    const effectiveTheme =
      excelWorkspaceMode && getThemeDefinition(appThemeId).isDark
        ? 'excel_office'
        : sapWorkspaceMode && getThemeDefinition(appThemeId).isDark
        ? 'sap_horizon'
        : appThemeId;
    const effectiveDensity = excelWorkspaceMode ? 'compact' : tableDensity;
    applyThemeToDocument(effectiveTheme, effectiveDensity, displaySize);
    if (typeof document !== 'undefined') {
      document.documentElement.setAttribute('data-excel-mode', excelWorkspaceMode ? '1' : '0');
      document.documentElement.setAttribute('data-sap-mode', sapWorkspaceMode ? '1' : '0');
      document.documentElement.setAttribute('data-os-mode', osWorkspaceMode ? '1' : '0');
      document.documentElement.setAttribute('data-os-edition', osEdition);
      document.documentElement.setAttribute('data-os-wallpaper', osWallpaperId);
      document.documentElement.setAttribute(
        'data-os-light',
        getOsWallpaperPreset(osWallpaperId).isLight ? '1' : '0'
      );
      const effectiveMotion =
        osMotionEnabled &&
        !(osEdition === 'color_os' && osAdvanceSettings.colorOsPerformanceMode === 'power_saver');
      document.documentElement.setAttribute('data-os-motion', effectiveMotion ? '1' : '0');
    }
  }, [
    appThemeId,
    tableDensity,
    displaySize,
    excelWorkspaceMode,
    sapWorkspaceMode,
    osWorkspaceMode,
    osEdition,
    osWallpaperId,
    osMotionEnabled,
    osAdvanceSettings.colorOsPerformanceMode,
  ]);

  useEffect(() => {
    if (
      !showSizePopover &&
      !showUndoPopover &&
      !showCustomizeTabsPopover &&
      !showMobileToolsPopover &&
      !showDesktopToolsPopover
    ) {
      return;
    }
    const onOutside = (ev: MouseEvent) => {
      if (showSizePopover && sizePopoverRef.current && !sizePopoverRef.current.contains(ev.target as Node)) {
        setShowSizePopover(false);
      }
      if (
        showCustomizeTabsPopover &&
        customizeTabsPopoverRef.current &&
        !customizeTabsPopoverRef.current.contains(ev.target as Node)
      ) {
        setShowCustomizeTabsPopover(false);
      }
      if (showUndoPopover && undoPopoverRef.current && !undoPopoverRef.current.contains(ev.target as Node)) {
        setShowUndoPopover(false);
      }
      if (
        showMobileToolsPopover &&
        mobileToolsPopoverRef.current &&
        !mobileToolsPopoverRef.current.contains(ev.target as Node)
      ) {
        setShowMobileToolsPopover(false);
      }
      if (
        showDesktopToolsPopover &&
        desktopToolsPopoverRef.current &&
        !desktopToolsPopoverRef.current.contains(ev.target as Node)
      ) {
        setShowDesktopToolsPopover(false);
      }
    };
    window.addEventListener('mousedown', onOutside);
    return () => window.removeEventListener('mousedown', onOutside);
  }, [
    showSizePopover,
    showUndoPopover,
    showCustomizeTabsPopover,
    showMobileToolsPopover,
    showDesktopToolsPopover,
  ]);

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
    let localCutoffIso = '';
    try {
      localCutoffIso = localStorage.getItem(FG_BASELINE_AT_KEY) || '';
    } catch {
      // ignore storage read errors
    }
    const storedMs = Date.parse(stored.fgBaselineAt || '') || 0;
    const localMs = Date.parse(localCutoffIso || '') || 0;
    const resolvedBaselineAt =
      localCutoffIso && localMs >= storedMs ? localCutoffIso : stored.fgBaselineAt || '';
    const resolvedOpeningAt =
      localCutoffIso && localMs >= (Date.parse(stored.openingFgSnapshotAt || '') || 0)
        ? localCutoffIso
        : stored.openingFgSnapshotAt || resolvedBaselineAt;
    return {
      ...createEmptyWorkspaceOpsConfig(),
      ...stored,
      fgBaselineAt: resolvedBaselineAt,
      openingFgSnapshotAt: resolvedOpeningAt,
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
  const [lastSapRecoSnapshot, setLastSapRecoSnapshot] =
    useState<PersistedSapBillingRecoSnapshot | null>(() =>
      readStorage<PersistedSapBillingRecoSnapshot | null>(STORAGE_KEYS.lastSapReco, null)
    );
  const lastSapRecoSnapshotRef = useRef<PersistedSapBillingRecoSnapshot | null>(lastSapRecoSnapshot);
  lastSapRecoSnapshotRef.current = lastSapRecoSnapshot;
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

  // Daily Dispatch Audit & Sanity Check issues (Zero Freight, Over-Rate, Pending POD, Kanta Variance, Negative FG, Vehicle Docs, Overdue 3+d)
  const dailyAuditIssues = useMemo(
    () =>
      buildDailyDispatchAudit({
        archive,
        cleanedData,
        fgStock,
        demandMeta,
        opsConfig,
        fgDeductionMode,
        defaultBagWeightKg,
      }),
    [archive, cleanedData, fgStock, demandMeta, opsConfig, fgDeductionMode, defaultBagWeightKg]
  );

  // IndexedDB large-blob hydration & automatic localStorage bloat offload on initial boot
  useEffect(() => {
    let active = true;
    void (async () => {
      try {
        const idbBackups = await idbGetJson<ArchiveBackupSnapshot[]>('backups_v1');
        if (
          active &&
          Array.isArray(idbBackups) &&
          idbBackups.length > backupsRef.current.length
        ) {
          setBackups(idbBackups);
        } else if (backupsRef.current.length > 0 && (!Array.isArray(idbBackups) || idbBackups.length === 0)) {
          await idbSetJson('backups_v1', backupsRef.current);
        }

        const idbReco = await idbGetJson<PersistedSapBillingRecoSnapshot | null>('last_sap_reco_v1');
        if (active && idbReco && !lastSapRecoSnapshotRef.current) {
          setLastSapRecoSnapshot(idbReco);
        } else if (lastSapRecoSnapshotRef.current && !idbReco) {
          await idbSetJson('last_sap_reco_v1', lastSapRecoSnapshotRef.current);
        }

        // If localStorage had overflowed earlier, recover cleanedData / archive from IndexedDB fallback
        const idbCleaned = await idbGetJson<CleanedOrderRow[]>('cleaned_v1');
        if (active && Array.isArray(idbCleaned) && idbCleaned.length > cleanedRef.current.length && cleanedRef.current.length === 0) {
          setCleanedData(assignSalesOrderLineItems(idbCleaned));
        }
        const idbArchive = await idbGetJson<ArchiveRecord[]>('archive_v1');
        if (active && Array.isArray(idbArchive) && idbArchive.length > archiveRef.current.length && archiveRef.current.length === 0) {
          setArchive(idbArchive);
        }

        // Hydrate FG Deduction Mode & FG Cutoff Baseline from IndexedDB so full localStorage never resets them on refresh
        try {
          const idbFgMode = await idbGetJson<{ mode?: FgDeductionMode; ts?: number }>(
            'fg_deduction_mode_pref_v1'
          );
          let lsFgModeRaw: string | null = null;
          let lsFgModeTs = 0;
          try {
            lsFgModeRaw = localStorage.getItem(STORAGE_KEYS.fgDeductionMode);
            lsFgModeTs = Number(localStorage.getItem(FG_DEDUCTION_MODE_TS_KEY) || '0') || 0;
          } catch {
            // ignore
          }
          const modeVal = idbFgMode?.mode;
          const idbModeTs = typeof idbFgMode?.ts === 'number' ? idbFgMode.ts : 0;
          if (
            active &&
            (modeVal === 'UNPUNCHED' || modeVal === 'ALL_ARCHIVE' || modeVal === 'NONE') &&
            (!lsFgModeRaw || idbModeTs > lsFgModeTs)
          ) {
            setFgDeductionMode(modeVal);
          }
        } catch {
          // ignore IDB fg mode read errors
        }

        try {
          const idbBaseline = await idbGetJson<{ fgBaselineAt?: string; ts?: number }>(
            'fg_baseline_pref_v1'
          );
          let lsBaseTs = 0;
          try {
            lsBaseTs = Number(localStorage.getItem(FG_BASELINE_TS_KEY) || '0') || 0;
          } catch {
            // ignore
          }
          const idbBaseIso = typeof idbBaseline?.fgBaselineAt === 'string' ? idbBaseline.fgBaselineAt : '';
          const idbBaseTs = typeof idbBaseline?.ts === 'number' ? idbBaseline.ts : 0;
          const currentBaseMs = Date.parse(opsConfigRef.current.fgBaselineAt || '') || 0;
          const idbBaseMs = Date.parse(idbBaseIso || '') || 0;
          if (
            active &&
            idbBaseIso &&
            (idbBaseTs > lsBaseTs || idbBaseMs > currentBaseMs)
          ) {
            setOpsConfig((prev) => {
              const prevMs = Date.parse(prev.fgBaselineAt || '') || 0;
              if (prevMs >= idbBaseMs && idbBaseTs <= lsBaseTs) return prev;
              return {
                ...prev,
                fgBaselineAt: idbBaseIso,
                openingFgSnapshotAt:
                  (Date.parse(prev.openingFgSnapshotAt || '') || 0) >= idbBaseMs
                    ? prev.openingFgSnapshotAt
                    : idbBaseIso,
              };
            });
          }
        } catch {
          // ignore IDB baseline read errors
        }

        try {
          const idbAfterCreate = await idbGetJson<{ mode?: 'open_demand' | 'stay_draft'; ts?: number }>(
            'main_qi_after_create_v1'
          );
          let lsAfterRaw: string | null = null;
          let lsAfterTs = 0;
          try {
            lsAfterRaw = localStorage.getItem('gd_main_qi_after_create_v1');
            lsAfterTs = Number(localStorage.getItem('gd_main_qi_after_create_ts_v1') || '0') || 0;
          } catch {
            // ignore
          }
          const savedMode = idbAfterCreate?.mode;
          const idbAfterTs = typeof idbAfterCreate?.ts === 'number' ? idbAfterCreate.ts : 0;
          if (
            active &&
            (savedMode === 'open_demand' || savedMode === 'stay_draft') &&
            idbAfterTs > mainQuickAfterCreateTsRef.current &&
            (!lsAfterRaw || idbAfterTs > lsAfterTs)
          ) {
            mainQuickAfterCreateActionRef.current = savedMode;
            mainQuickAfterCreateTsRef.current = idbAfterTs;
            setMainQuickAfterCreateAction(savedMode);
            setRapidNextTruckMode(savedMode === 'stay_draft');
          } else if (
            mainQuickAfterCreateTsRef.current > idbAfterTs &&
            (lsAfterRaw === 'open_demand' || lsAfterRaw === 'stay_draft')
          ) {
            await idbSetJson('main_qi_after_create_v1', {
              mode: lsAfterRaw,
              ts: lsAfterTs || Date.now(),
            });
          }
        } catch {
          // ignore IDB main_qi_after_create read errors
        }

        // Free bloated duplicate copies in localStorage once safely persisted in IndexedDB
        try {
          const rawBk = localStorage.getItem(STORAGE_KEYS.backups);
          if (rawBk && rawBk.length > 350000) {
            const ok = await idbSetJson('backups_v1', backupsRef.current.length > 0 ? backupsRef.current : JSON.parse(rawBk));
            if (ok) localStorage.removeItem(STORAGE_KEYS.backups);
          }
          const rawReco = localStorage.getItem(STORAGE_KEYS.lastSapReco);
          if (rawReco && rawReco.length > 300000) {
            const ok = await idbSetJson('last_sap_reco_v1', lastSapRecoSnapshotRef.current || JSON.parse(rawReco));
            if (ok) localStorage.removeItem(STORAGE_KEYS.lastSapReco);
          }
        } catch {
          // Ignore cleanup errors
        }
      } catch {
        // ignore IndexedDB fallback errors
      }
    })();
    return () => {
      active = false;
    };
  }, []);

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
  const lastPushedBotDigestRef = useRef('');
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
  const [tokenOrderDates, setTokenOrderDates] = useState<Record<string, string[]>>({});
  const [quickDemandDate, setQuickDemandDate] = useState<string>('');
  const [preDemandOverrides, setPreDemandOverrides] = useState<
    Record<string, PreDemandLineOverride>
  >({});
  const [defaultQuickFreightMode, setDefaultQuickFreightMode] = useState<
    '' | 'FIXED' | 'PER_BAG' | 'PER_MT'
  >(() => loadDefaultQuickFreightMode());
  const [quickFreightMode, setQuickFreightMode] = useState<'' | 'FIXED' | 'PER_BAG' | 'PER_MT'>(
    () => loadDefaultQuickFreightMode()
  );
  const [quickFreightRate, setQuickFreightRate] = useState('');
  const [quickDriverContact, setQuickDriverContact] = useState('');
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

  // Parallel Multi-Gaadi Draft Slots (up to 4 simultaneous truck drafts)
  type TruckDraftSlot = {
    id: string;
    label: string;
    vehicleNo: string;
    rawParties: string;
    routeFilter: string;
    planMode: QuickPlanMode;
    posCode: string;
    selectedOrderDates: string[];
    tokenOrderDates: Record<string, string[]>;
    quickDemandDate: string;
    preDemandOverrides: Record<string, PreDemandLineOverride>;
    quickFreightMode: '' | 'FIXED' | 'PER_BAG' | 'PER_MT';
    quickFreightRate: string;
    quickDriverContact?: string;
  };
  const DRAFT_SLOTS_STORAGE_KEY = 'gd_truck_draft_slots_v1';
  const makeEmptyDraftSlot = (idx: number, defaultFreight: '' | 'FIXED' | 'PER_BAG' | 'PER_MT'): TruckDraftSlot => ({
    id: `draft_${Date.now()}_${idx}_${Math.random().toString(36).slice(2, 6)}`,
    label: `Draft ${idx}`,
    vehicleNo: '',
    rawParties: '',
    routeFilter: '',
    planMode: 'ALL',
    posCode: '',
    selectedOrderDates: [],
    tokenOrderDates: {},
    quickDemandDate: '',
    preDemandOverrides: {},
    quickFreightMode: defaultFreight,
    quickFreightRate: '',
    quickDriverContact: '',
  });
  const [{ initialSlots, initialActiveSlotId }] = useState(() => {
    const defFreight = loadDefaultQuickFreightMode();
    try {
      const raw = localStorage.getItem(DRAFT_SLOTS_STORAGE_KEY);
      if (raw) {
        const parsed = JSON.parse(raw) as {
          slots?: TruckDraftSlot[];
          activeId?: string;
        };
        if (Array.isArray(parsed.slots) && parsed.slots.length > 0) {
          const validSlots = parsed.slots.slice(0, 4).map((s, idx) => ({
            id: s.id || `draft_init_${idx + 1}`,
            label: s.label || `Draft ${idx + 1}`,
            vehicleNo: s.vehicleNo || '',
            rawParties: s.rawParties || '',
            routeFilter: s.routeFilter || '',
            planMode: s.planMode || 'ALL',
            posCode: s.posCode || '',
            selectedOrderDates: Array.isArray(s.selectedOrderDates) ? s.selectedOrderDates : [],
            tokenOrderDates:
              s.tokenOrderDates && typeof s.tokenOrderDates === 'object' ? s.tokenOrderDates : {},
            quickDemandDate: typeof s.quickDemandDate === 'string' ? s.quickDemandDate : '',
            preDemandOverrides:
              s.preDemandOverrides && typeof s.preDemandOverrides === 'object'
                ? s.preDemandOverrides
                : {},
            quickFreightMode: s.quickFreightMode ?? defFreight,
            quickFreightRate: s.quickFreightRate || '',
            quickDriverContact: s.quickDriverContact || '',
          }));
          const activeExists = validSlots.some((s) => s.id === parsed.activeId);
          return {
            initialSlots: validSlots,
            initialActiveSlotId: activeExists ? parsed.activeId! : validSlots[0].id,
          };
        }
      }
    } catch {
      // ignore storage errors
    }
    const s1: TruckDraftSlot = { ...makeEmptyDraftSlot(1, defFreight), id: 'draft_slot_1', label: 'Draft 1' };
    const s2: TruckDraftSlot = { ...makeEmptyDraftSlot(2, defFreight), id: 'draft_slot_2', label: 'Draft 2' };
    return { initialSlots: [s1, s2], initialActiveSlotId: s1.id };
  });
  const [draftSlots, setDraftSlots] = useState<TruckDraftSlot[]>(initialSlots);
  const [activeDraftSlotId, setActiveDraftSlotId] = useState<string>(initialActiveSlotId);
  const draftSlotsRef = useRef<TruckDraftSlot[]>(draftSlots);
  draftSlotsRef.current = draftSlots;
  const activeDraftSlotIdRef = useRef<string>(activeDraftSlotId);
  activeDraftSlotIdRef.current = activeDraftSlotId;

  const applyDraftSlotToForm = useCallback((slot: TruckDraftSlot) => {
    setVehicleNo(slot.vehicleNo || '');
    setRawParties(slot.rawParties || '');
    setRouteFilter(slot.routeFilter || '');
    setPlanMode(slot.planMode || 'ALL');
    setQuickPosCode(slot.posCode || '');
    setSelectedOrderDates(Array.isArray(slot.selectedOrderDates) ? slot.selectedOrderDates : []);
    setTokenOrderDates(
      slot.tokenOrderDates && typeof slot.tokenOrderDates === 'object' ? slot.tokenOrderDates : {}
    );
    setQuickDemandDate(typeof slot.quickDemandDate === 'string' ? slot.quickDemandDate : '');
    setPreDemandOverrides(
      slot.preDemandOverrides && typeof slot.preDemandOverrides === 'object'
        ? slot.preDemandOverrides
        : {}
    );
    setQuickFreightMode(slot.quickFreightMode || loadDefaultQuickFreightMode());
    setQuickFreightRate(slot.quickFreightRate || '');
    setQuickDriverContact(slot.quickDriverContact || '');
    setLastUnmatchedTokens([]);
  }, []);

  const persistDraftSlotsNow = useCallback((nextSlots: TruckDraftSlot[], nextActiveId: string) => {
    try {
      localStorage.setItem(
        DRAFT_SLOTS_STORAGE_KEY,
        JSON.stringify({ slots: nextSlots, activeId: nextActiveId })
      );
    } catch {
      // ignore quota errors
    }
  }, []);

  const mergeActiveFormIntoSlots = useCallback(
    (slots: TruckDraftSlot[], activeId: string): TruckDraftSlot[] =>
      slots.map((s) =>
        s.id === activeId
          ? {
              ...s,
              vehicleNo,
              rawParties,
              routeFilter,
              planMode,
              posCode: quickPosCode,
              selectedOrderDates,
              tokenOrderDates,
              quickDemandDate,
              preDemandOverrides,
              quickFreightMode,
              quickFreightRate,
              quickDriverContact,
            }
          : s
      ),
    [
      vehicleNo,
      rawParties,
      routeFilter,
      planMode,
      quickPosCode,
      selectedOrderDates,
      tokenOrderDates,
      quickDemandDate,
      preDemandOverrides,
      quickFreightMode,
      quickFreightRate,
      quickDriverContact,
    ]
  );

  const handleSwitchDraftTab = useCallback(
    (targetId: string) => {
      if (targetId === activeDraftSlotIdRef.current) return;
      const updated = mergeActiveFormIntoSlots(draftSlotsRef.current, activeDraftSlotIdRef.current);
      const target = updated.find((s) => s.id === targetId);
      if (!target) return;
      setDraftSlots(updated);
      setActiveDraftSlotId(targetId);
      persistDraftSlotsNow(updated, targetId);
      applyDraftSlotToForm(target);
      requestAnimationFrame(() => {
        window.dispatchEvent(
          new CustomEvent('gd-quickinput-action', { detail: { action: 'focus-vehicle' } })
        );
      });
    },
    [mergeActiveFormIntoSlots, persistDraftSlotsNow, applyDraftSlotToForm]
  );

  const handleAddDraftTab = useCallback(() => {
    const updated = mergeActiveFormIntoSlots(draftSlotsRef.current, activeDraftSlotIdRef.current);
    if (updated.length >= 4) return;
    const nextNum = updated.length + 1;
    const newSlot = makeEmptyDraftSlot(nextNum, defaultQuickFreightMode);
    const nextSlots = [...updated, newSlot];
    setDraftSlots(nextSlots);
    setActiveDraftSlotId(newSlot.id);
    persistDraftSlotsNow(nextSlots, newSlot.id);
    applyDraftSlotToForm(newSlot);
    requestAnimationFrame(() => {
      window.dispatchEvent(
        new CustomEvent('gd-quickinput-action', { detail: { action: 'focus-vehicle' } })
      );
    });
  }, [
    mergeActiveFormIntoSlots,
    defaultQuickFreightMode,
    persistDraftSlotsNow,
    applyDraftSlotToForm,
  ]);

  const handleCloseDraftTab = useCallback(
    (targetId: string) => {
      const updated = mergeActiveFormIntoSlots(draftSlotsRef.current, activeDraftSlotIdRef.current);
      if (updated.length <= 1) return;
      const remaining = updated
        .filter((s) => s.id !== targetId)
        .map((s, idx) => ({ ...s, label: `Draft ${idx + 1}` }));
      let nextActiveId = activeDraftSlotIdRef.current;
      if (targetId === nextActiveId) {
        nextActiveId = remaining[0].id;
        applyDraftSlotToForm(remaining[0]);
      }
      setDraftSlots(remaining);
      setActiveDraftSlotId(nextActiveId);
      persistDraftSlotsNow(remaining, nextActiveId);
    },
    [mergeActiveFormIntoSlots, applyDraftSlotToForm, persistDraftSlotsNow]
  );

  // A. Auto-Draft & Active Slot restore on initial load
  useEffect(() => {
    if (autoDraftHydratedRef.current) return;
    autoDraftHydratedRef.current = true;
    const activeSlot = draftSlotsRef.current.find((s) => s.id === activeDraftSlotIdRef.current);
    if (
      activeSlot &&
      (activeSlot.vehicleNo ||
        activeSlot.rawParties ||
        activeSlot.posCode ||
        Object.keys(activeSlot.preDemandOverrides || {}).length > 0)
    ) {
      if (!vehicleNo && !rawParties && !quickPosCode && !quickFreightRate) {
        applyDraftSlotToForm(activeSlot);
      }
      return;
    }
    const draft = loadQuickInputAutoDraft();
    if (!draft) return;
    if (!vehicleNo && !rawParties && !quickPosCode && !quickFreightRate) {
      setVehicleNo(draft.vehicleNo || '');
      setRawParties(draft.rawParties || '');
      setRouteFilter(draft.routeFilter || '');
      setPlanMode(draft.planMode || 'ALL');
      setQuickPosCode(draft.posCode || '');
      setSelectedOrderDates(Array.isArray(draft.selectedOrderDates) ? draft.selectedOrderDates : []);
      setTokenOrderDates(
        draft.tokenOrderDates && typeof draft.tokenOrderDates === 'object'
          ? draft.tokenOrderDates
          : {}
      );
      setQuickDemandDate(typeof draft.quickDemandDate === 'string' ? draft.quickDemandDate : '');
      setQuickFreightMode(draft.quickFreightMode || loadDefaultQuickFreightMode());
      setQuickFreightRate(draft.quickFreightRate || '');
      setQuickDriverContact(draft.quickDriverContact || '');
      setRestoredAutoDraftAt(draft.savedAtIso);
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  // A. Debounced Quick Input Auto-Draft + Active Draft Slot save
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
        tokenOrderDates,
        quickDemandDate,
        quickFreightMode,
        quickFreightRate,
        quickDriverContact,
        savedAtIso: new Date().toISOString(),
      });
      const updated = mergeActiveFormIntoSlots(draftSlotsRef.current, activeDraftSlotIdRef.current);
      setDraftSlots(updated);
      persistDraftSlotsNow(updated, activeDraftSlotIdRef.current);
    }, 350);
    return () => window.clearTimeout(timer);
  }, [
    vehicleNo,
    rawParties,
    routeFilter,
    planMode,
    quickPosCode,
    selectedOrderDates,
    tokenOrderDates,
    quickDemandDate,
    preDemandOverrides,
    quickFreightMode,
    quickFreightRate,
    quickDriverContact,
    mergeActiveFormIntoSlots,
    persistDraftSlotsNow,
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
  const [demandBwPrint, setDemandBwPrint] = useState<boolean>(
    () => loadDemandPrintSettings().bwHighContrast
  );
  useEffect(() => {
    const syncHideClasses = () => {
      const nextSettings = loadDemandPrintSettings();
      setDemandHideClasses(buildDemandHideClassNames(nextSettings));
      setDemandBwPrint(nextSettings.bwHighContrast);
    };
    window.addEventListener(DEMAND_PRINT_SETTINGS_EVENT, syncHideClasses);
    return () => window.removeEventListener(DEMAND_PRINT_SETTINGS_EVENT, syncHideClasses);
  }, []);

  const handleToggleDemandPrintColour = () => {
    const cur = loadDemandPrintSettings();
    const updated = { ...cur, bwHighContrast: !cur.bwHighContrast };
    try {
      localStorage.setItem(DEMAND_PRINT_SETTINGS_STORAGE_KEY, JSON.stringify(updated));
    } catch {
      // ignore storage errors
    }
    setDemandHideClasses(buildDemandHideClassNames(updated));
    setDemandBwPrint(updated.bwHighContrast);
    window.dispatchEvent(new Event(DEMAND_PRINT_SETTINGS_EVENT));
  };
  const [hasUnsavedEdits, setHasUnsavedEdits] = useState(false);
  const hasUnsavedEditsRef = useRef<boolean>(hasUnsavedEdits);
  hasUnsavedEditsRef.current = hasUnsavedEdits;
  const [undoStack, setUndoStack] = useState<DemandMatrixData[]>([]);
  const [autoSaveEnabled, setAutoSaveEnabled] = useState<boolean>(() =>
    readStorage<boolean>(STORAGE_KEYS.autoSave, true)
  );
  const currentMatrixRef = useRef<DemandMatrixData | null>(currentMatrix);
  currentMatrixRef.current = currentMatrix;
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
  const [inspectBackupId, setInspectBackupId] = useState<string | null>(null);
  const [ephemeralPeekBackup, setEphemeralPeekBackup] = useState<ArchiveBackupSnapshot | null>(null);
  const [showExcelMacroModal, setShowExcelMacroModal] = useState(false);
  const [showManualExcelModal, setShowManualExcelModal] = useState(false);
  const [showPasteVa05Modal, setShowPasteVa05Modal] = useState(false);
  const [opsHubInitialSubTab, setOpsHubInitialSubTab] = useState<OpsHubSubTab>('fg_pipeline');
  const [showReverseLoadingModal, setShowReverseLoadingModal] = useState(false);
  const [showA5ChallanModal, setShowA5ChallanModal] = useState(false);
  const [showDeliverySlipsModal, setShowDeliverySlipsModal] = useState(false);
  const [showBatchChallanModal, setShowBatchChallanModal] = useState(false);
  const [showDowngradeModal, setShowDowngradeModal] = useState(false);
  const [showBorrowModal, setShowBorrowModal] = useState(false);
  const [showBulkObdModal, setShowBulkObdModal] = useState(false);
  const [showFioriBotGlobal, setShowFioriBotGlobal] = useState(false);
  const [fioriBotInitialMode, setFioriBotInitialMode] = useState<'vl01n' | 'billing' | 'delivery_print' | 'sap_sync'>('vl01n');
  const [inAppHudOpen, setInAppHudOpen] = useState<boolean>(() => {
    try {
      return localStorage.getItem('gd_inapp_bot_hud_open_v1') === '1';
    } catch {
      return false;
    }
  });
  const [inAppHudTab, setInAppHudTab] = useState<InAppHudTab>(() => {
    try {
      const v = localStorage.getItem('gd_inapp_bot_hud_tab_v1');
      return v === 'billing' || v === 'sync_notes' || v === 'audit' ? v : 'vl01n';
    } catch {
      return 'vl01n';
    }
  });
  const toggleInAppHud = useCallback((next?: boolean) => {
    setInAppHudOpen((prev) => {
      const val = typeof next === 'boolean' ? next : !prev;
      try {
        localStorage.setItem('gd_inapp_bot_hud_open_v1', val ? '1' : '0');
      } catch {
        // ignore
      }
      return val;
    });
  }, []);
  const handleChangeInAppHudTab = useCallback((tab: InAppHudTab) => {
    setInAppHudTab(tab);
    try {
      localStorage.setItem('gd_inapp_bot_hud_tab_v1', tab);
    } catch {
      // ignore
    }
  }, []);
  const [showVl01nDemoModal, setShowVl01nDemoModal] = useState(false);
  const [quickQueueCopied, setQuickQueueCopied] = useState(false);
  const isPhoneClient = useMemo(
    () =>
      isAndroidMobileRuntime() ||
      (typeof navigator !== 'undefined' && /iPhone|iPad|iPod|Mobile/i.test(navigator.userAgent || '')),
    []
  );
  const [showRemoteBotModal, setShowRemoteBotModal] = useState(false);
  const [remoteBotFocusDemandId, setRemoteBotFocusDemandId] = useState<string | null>(null);
  const [remoteRelayState, setRemoteRelayState] = useState<WorkspaceBotRelayState | null>(null);
  const [remoteRelayError, setRemoteRelayError] = useState<string | null>(null);
  const [remoteCmdSending, setRemoteCmdSending] = useState(false);
  const [pcReceiverEnabled, setPcReceiverEnabled] = useState<boolean>(() =>
    !isPhoneClient && loadPcRemoteReceiverEnabled()
  );
  const [vl01nBotStatus, setVl01nBotStatus] = useState<Vl01nBotLiveStatus | null>(() =>
    readCachedVl01nLiveStatus()
  );
  const [billBotStatus, setBillBotStatus] = useState<BillBotLiveStatus | null>(() =>
    readCachedBillLiveStatus()
  );
  const [sapSyncBotStatus, setSapSyncBotStatus] = useState<SapSyncBotLiveStatus | null>(() =>
    readCachedSapSyncLiveStatus()
  );
  const processedSapSyncBatchIdsRef = useRef<Set<string>>(
    (() => {
      try {
        const raw = sessionStorage.getItem('gd_sap_sync_ack_batches_v1');
        if (raw) {
          const arr = JSON.parse(raw);
          if (Array.isArray(arr)) {
            return new Set<string>(arr.map((x) => String(x || '')).filter(Boolean));
          }
        }
      } catch {
        // ignore storage errors
      }
      return new Set<string>();
    })()
  );
  const [liveBotSkuLedger, setLiveBotSkuLedger] = useState<Record<string, SkuLedgerEntry>>(() => {
    try {
      const raw = localStorage.getItem(SKU_LEDGER_MIRROR_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (parsed && typeof parsed === 'object') return parsed as Record<string, SkuLedgerEntry>;
      }
    } catch {
      // ignore storage errors
    }
    return {};
  });
  const [liveBotReObdDemands, setLiveBotReObdDemands] = useState<Record<string, DemandBotSignalEntry>>(() => {
    try {
      const raw = localStorage.getItem(REOBD_DEMANDS_MIRROR_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (parsed && typeof parsed === 'object') return parsed as Record<string, DemandBotSignalEntry>;
      }
    } catch {
      // ignore storage errors
    }
    return {};
  });
  const [liveBotNewOrderAlerts, setLiveBotNewOrderAlerts] = useState<Record<string, DemandBotSignalEntry>>(() => {
    try {
      const raw = localStorage.getItem(NEW_ORDER_ALERTS_MIRROR_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (parsed && typeof parsed === 'object') return parsed as Record<string, DemandBotSignalEntry>;
      }
    } catch {
      // ignore storage errors
    }
    return {};
  });
  const [liveDc10SeparateSkus, setLiveDc10SeparateSkus] = useState<string[]>(() =>
    loadDc10SeparateSkuPatterns()
  );

  const liveBotSkuLedgerRef = useRef<Record<string, SkuLedgerEntry>>(liveBotSkuLedger);
  liveBotSkuLedgerRef.current = liveBotSkuLedger;
  const liveBotReObdDemandsRef = useRef<Record<string, DemandBotSignalEntry>>(liveBotReObdDemands);
  liveBotReObdDemandsRef.current = liveBotReObdDemands;
  const liveBotNewOrderAlertsRef = useRef<Record<string, DemandBotSignalEntry>>(liveBotNewOrderAlerts);
  liveBotNewOrderAlertsRef.current = liveBotNewOrderAlerts;
  const liveDc10SeparateSkusRef = useRef<string[]>(liveDc10SeparateSkus);
  liveDc10SeparateSkusRef.current = liveDc10SeparateSkus;

  const buildBotSyncStateSnapshot = useCallback(
    (
      ledger: Record<string, SkuLedgerEntry>,
      reObd: Record<string, DemandBotSignalEntry>,
      alerts: Record<string, DemandBotSignalEntry>,
      dc10Skus: string[]
    ): BotCloudSyncState => {
      let maxTs = 0;
      for (const e of Object.values(ledger)) {
        if (e && typeof e.updatedAt === 'number' && e.updatedAt > maxTs) maxTs = e.updatedAt;
      }
      for (const e of Object.values(reObd)) {
        if (e && typeof e.ts === 'number' && e.ts > maxTs) maxTs = e.ts;
      }
      for (const e of Object.values(alerts)) {
        if (e && typeof e.ts === 'number' && e.ts > maxTs) maxTs = e.ts;
      }
      return {
        skuLedger: ledger as unknown as Record<string, Record<string, unknown>>,
        dc10SeparateSkus: dc10Skus,
        reObdDemands: reObd as unknown as Record<string, Record<string, unknown>>,
        newOrderAlerts: alerts as unknown as Record<string, Record<string, unknown>>,
        updatedAtMs: maxTs,
      };
    },
    []
  );

  const liveBotTodayStats = useMemo(
    () => computeLiveBotTodayStats(archive, currentMatrix, liveBotSkuLedger),
    [archive, currentMatrix, liveBotSkuLedger]
  );

  const handleStopVl01nBot = useCallback(() => {
    window.postMessage({ source: 'GD_APP_QUEUE', action: 'REMOTE_STOP_AUTORUN' }, '*');
    setVl01nBotStatus((prev) => {
      if (!prev) return prev;
      const next: Vl01nBotLiveStatus = {
        ...prev,
        running: false,
        phase: 'STOPPED',
        updatedAt: Date.now(),
      };
      try {
        localStorage.setItem(VL01N_BOT_LIVE_STATUS_KEY, JSON.stringify(next));
      } catch {
        // ignore
      }
      return next;
    });
  }, []);

  const handleRunVl01nBot = useCallback((focusTab?: boolean | unknown) => {
    const shouldFocus = typeof focusTab === 'boolean' ? focusTab : true;
    window.postMessage({ source: 'GD_APP_QUEUE', action: 'REMOTE_START_AUTORUN', focusTab: shouldFocus }, '*');
  }, []);

  const handleStopBillBot = useCallback(() => {
    window.postMessage({ source: 'GD_APP_CMD', action: 'REMOTE_STOP_BILL_BOT' }, '*');
    setBillBotStatus((prev) => {
      if (!prev) return prev;
      const next: BillBotLiveStatus = {
        ...prev,
        running: false,
        phase: 'STOPPED',
        updatedAt: Date.now(),
      };
      try {
        localStorage.setItem(BILL_BOT_LIVE_STATUS_KEY, JSON.stringify(next));
      } catch {
        // ignore
      }
      return next;
    });
  }, []);

  const lastAutoSyncedQueueSigRef = useRef<string>('');
  const lastAutoSyncedHadTrucksRef = useRef<boolean>(false);

  // Keep latest queue live-synced into Chrome extension so newly created, skipped, or pending demands appear automatically without manual Sync click
  useEffect(() => {
    const buildLatestQueue = () => {
      return buildUnifiedVl01nQueueState({
        scope: 'today_and_pending',
        focusDemandId:
          currentMatrix && !currentMatrix.isMultiDemand ? currentMatrix.demandId : undefined,
        ignoreDoneSku: true,
        currentMatrix,
        archive,
        cleanedData,
        materialSlocs: opsConfig.materialSlocs,
        demandMeta,
        skuLedger: liveBotSkuLedgerRef.current,
        dc10SeparateSkus: liveDc10SeparateSkusRef.current,
      }).effectivePayload;
    };

    const latest = buildLatestQueue();
    if (!isPhoneClient) {
      const queueSig = latest.trucks
        .map(
          (t) =>
            `${t.demandId}:${t.orders
              .map(
                (o) =>
                  `${o.jobId}=${o.lines.map((l) => `${l.materialNorm}:${l.qty}`).join(',')}`
              )
              .join(';')}`
        )
        .join('|');
      const isBotRunningNow = Boolean(vl01nBotStatusRef.current?.running);
      if (latest.trucks.length > 0) {
        if (!isBotRunningNow && queueSig !== lastAutoSyncedQueueSigRef.current) {
          lastAutoSyncedQueueSigRef.current = queueSig;
          lastAutoSyncedHadTrucksRef.current = true;
          syncLiveVl01nQueueToExtension(latest);
        } else {
          cacheVl01nQueueForPull(latest);
        }
      } else if (
        !isBotRunningNow &&
        lastAutoSyncedHadTrucksRef.current &&
        queueSig !== lastAutoSyncedQueueSigRef.current
      ) {
        lastAutoSyncedQueueSigRef.current = '';
        lastAutoSyncedHadTrucksRef.current = false;
        clearVl01nQueueInExtension();
      }
    }

    const ingestSapSyncPayloads = (rawPayloads: unknown) => {
      if (!Array.isArray(rawPayloads) || rawPayloads.length === 0) return;
      const incoming = (rawPayloads as SapSyncDatasetPayload[]).filter(
        (p) =>
          p &&
          typeof p === 'object' &&
          p.batchId &&
          Array.isArray(p.rows) &&
          p.rows.length > 0 &&
          !processedSapSyncBatchIdsRef.current.has(p.batchId)
      );
      const ackIds = (rawPayloads as SapSyncDatasetPayload[])
        .map((p) => (p && typeof p === 'object' && p.batchId ? String(p.batchId) : ''))
        .filter(Boolean);
      if (ackIds.length > 0) {
        window.postMessage({ source: 'GD_APP_CMD', action: 'ACK_SAP_SYNC_BATCH', batchIds: ackIds }, '*');
      }
      if (incoming.length === 0) return;

      incoming.forEach((p) => processedSapSyncBatchIdsRef.current.add(p.batchId));
      try {
        const recentIds = Array.from(processedSapSyncBatchIdsRef.current).slice(-80);
        sessionStorage.setItem('gd_sap_sync_ack_batches_v1', JSON.stringify(recentIds));
      } catch {
        // ignore storage errors
      }
      try {
        const rawStored = localStorage.getItem(SAP_SYNC_PAYLOAD_KEY);
        if (rawStored) {
          const parsedStored = JSON.parse(rawStored) as { payloads?: SapSyncDatasetPayload[]; ts?: number };
          const remaining = Array.isArray(parsedStored?.payloads)
            ? parsedStored.payloads.filter((p) => p?.batchId && !processedSapSyncBatchIdsRef.current.has(p.batchId))
            : [];
          if (remaining.length > 0) {
            localStorage.setItem(SAP_SYNC_PAYLOAD_KEY, JSON.stringify({ payloads: remaining, ts: parsedStored?.ts || Date.now() }));
          } else {
            localStorage.removeItem(SAP_SYNC_PAYLOAD_KEY);
          }
        }
      } catch {
        // ignore storage errors
      }

      const items = incoming.map((p) => ({
        file: buildCsvFileFromSapSyncPayload(p),
        type: p.reportType,
      }));
      void syncMultiSapFilesRef.current?.(items);
    };

    const consumeLocalStorageSapSyncPayloads = () => {
      try {
        const raw = localStorage.getItem(SAP_SYNC_PAYLOAD_KEY);
        if (!raw) return;
        const parsed = JSON.parse(raw) as { payloads?: unknown; ts?: number };
        const ts = Number(parsed?.ts || 0);
        if (ts > 0 && Date.now() - ts > 6 * 60 * 60 * 1000) {
          localStorage.removeItem(SAP_SYNC_PAYLOAD_KEY);
          return;
        }
        if (Array.isArray(parsed?.payloads) && parsed.payloads.length > 0) {
          ingestSapSyncPayloads(parsed.payloads);
        }
      } catch {
        // ignore malformed cache
      }
    };

    const requestBotLiveStatuses = () => {
      consumeLocalStorageSapSyncPayloads();
      window.postMessage({ source: 'GD_APP_QUEUE', action: 'REQUEST_LIVE_STATUS' }, '*');
      window.postMessage({ source: 'GD_APP_CMD', action: 'REQUEST_BILL_LIVE_STATUS' }, '*');
      window.postMessage({ source: 'GD_APP_CMD', action: 'REQUEST_SYNC_STATUS' }, '*');
    };

    const onBotMessage = (ev: MessageEvent) => {
      if (ev.source !== window || !ev.data) return;
      if (ev.data.source === 'GD_BOT_LIVE_STATUS' && ev.data.status && typeof ev.data.status === 'object') {
        const st = ev.data.status as Vl01nBotLiveStatus;
        setVl01nBotStatus(st);
        try {
          localStorage.setItem(VL01N_BOT_LIVE_STATUS_KEY, JSON.stringify(st));
        } catch {
          // ignore
        }
        return;
      }
      if (ev.data.source === 'GD_BILL_BOT_LIVE_STATUS' && ev.data.status && typeof ev.data.status === 'object') {
        const st = ev.data.status as BillBotLiveStatus;
        setBillBotStatus(st);
        try {
          localStorage.setItem(BILL_BOT_LIVE_STATUS_KEY, JSON.stringify(st));
        } catch {
          // ignore
        }
        return;
      }
      if (ev.data.source === 'GD_SYNC_BOT_LIVE_STATUS' && ev.data.status && typeof ev.data.status === 'object') {
        const st = ev.data.status as SapSyncBotLiveStatus;
        setSapSyncBotStatus(st);
        try {
          localStorage.setItem(SAP_SYNC_LIVE_STATUS_KEY, JSON.stringify(st));
        } catch {
          // ignore
        }
        return;
      }
      if (ev.data.source === 'GD_SYNC_BOT_PUSH_PAYLOAD' && Array.isArray(ev.data.payloads)) {
        ingestSapSyncPayloads(ev.data.payloads);
        return;
      }
      if (ev.data.source === 'GD_BOT_OPEN_VIEW') {
        const view = String(ev.data.view || 'fg_pipeline');
        if (view === 'sap_sync') {
          setFioriBotInitialMode('sap_sync');
          setShowFioriBotGlobal(true);
        } else if (view === 'vl01n') {
          setFioriBotInitialMode('vl01n');
          setShowFioriBotGlobal(true);
        } else {
          setOpsHubInitialSubTab('fg_pipeline');
          setActiveTab('fg_pipeline');
        }
        return;
      }
      if (ev.data.source === 'GD_BOT_SKU_LEDGER' && ev.data.ledger && typeof ev.data.ledger === 'object') {
        const incomingLedger = ev.data.ledger as Record<string, SkuLedgerEntry>;
        const isExplicitReplace = Boolean(ev.data.replace);
        const nextLedger = isExplicitReplace
          ? incomingLedger
          : mergeSkuLedgerByUpdatedAt(liveBotSkuLedgerRef.current, incomingLedger).merged;
        liveBotSkuLedgerRef.current = nextLedger;
        setLiveBotSkuLedger(nextLedger);
        try {
          localStorage.setItem(SKU_LEDGER_MIRROR_KEY, JSON.stringify(nextLedger));
        } catch {
          // ignore storage errors
        }
        return;
      }
      if (ev.data.source === 'GD_BOT_REOBD_DEMANDS') {
        const map = (ev.data.reObdDemands || ev.data.map) as Record<string, DemandBotSignalEntry> | undefined;
        if (map && typeof map === 'object') {
          setLiveBotReObdDemands(map);
          try {
            localStorage.setItem(REOBD_DEMANDS_MIRROR_KEY, JSON.stringify(map));
          } catch {
            // ignore
          }
        }
        return;
      }
      if (ev.data.source === 'GD_BOT_NEW_ORDER_ALERTS') {
        const map = (ev.data.newOrderAlerts || ev.data.map) as Record<string, DemandBotSignalEntry> | undefined;
        if (map && typeof map === 'object') {
          setLiveBotNewOrderAlerts(map);
          try {
            localStorage.setItem(NEW_ORDER_ALERTS_MIRROR_KEY, JSON.stringify(map));
          } catch {
            // ignore
          }
        }
        return;
      }
      if (ev.data.source === 'GD_BOT_REQUEST_QUEUE') {
        const fresh = buildLatestQueue();
        if (fresh.trucks.length > 0) {
          cacheVl01nQueueForPull(fresh);
        } else {
          clearVl01nQueueInExtension();
        }
        return;
      }
      if (ev.data.source === 'GD_BOT_CAPTURED_OBDS' && Array.isArray(ev.data.entries)) {
        const normSoKey = (raw: string | undefined) => {
          const up = String(raw || '').trim().toUpperCase();
          if (!up) return '';
          return /^\d+$/.test(up) ? up.replace(/^0+/, '') || '0' : up;
        };
        const soToDemand = new Map<string, string>();
        for (const rec of archiveRef.current) {
          const sk = normSoKey(rec.salesOrder);
          if (sk && rec.demandId) soToDemand.set(sk, rec.demandId);
        }
        const byDemand = new Map<
          string,
          { obds: Set<string>; lineMatches: SapBillingMatchedLineObd[] }
        >();
        for (const ent of ev.data.entries as Array<{
          demandId?: string;
          salesOrder?: string;
          drCode?: string;
          materials?: string[];
          obdNo?: string;
        }>) {
          const obd = String(ent?.obdNo || '').trim().toUpperCase();
          if (!obd) continue;
          const soRaw = String(ent?.salesOrder || '').trim().toUpperCase();
          const did =
            String(ent?.demandId || '').trim() ||
            soToDemand.get(normSoKey(soRaw)) ||
            '';
          if (!did) continue;
          let bucket = byDemand.get(did);
          if (!bucket) {
            bucket = { obds: new Set<string>(), lineMatches: [] };
            byDemand.set(did, bucket);
          }
          bucket.obds.add(obd);
          const mats = Array.isArray(ent?.materials)
            ? ent.materials.map((m) => String(m || '').trim().toUpperCase()).filter(Boolean)
            : [];
          if (mats.length > 0) {
            for (const mat of mats) {
              bucket.lineMatches.push({
                salesOrder: soRaw,
                drCode: String(ent?.drCode || '').trim().toUpperCase() || '',
                materialCode: mat,
                obdNo: obd,
              });
            }
          } else if (soRaw || ent?.drCode) {
            bucket.lineMatches.push({
              salesOrder: soRaw,
              drCode: String(ent?.drCode || '').trim().toUpperCase() || '',
              materialCode: '',
              obdNo: obd,
            });
          }
        }
        const pairs: Array<{
          demandId: string;
          obdNo: string;
          matchedLineObds?: SapBillingMatchedLineObd[];
        }> = [];
        for (const [did, bucket] of byDemand.entries()) {
          const matchingRecs = archiveRef.current.filter(
            (r) => r.demandId.trim().toUpperCase() === did.trim().toUpperCase()
          );
          if (matchingRecs.length === 0) continue;
          const needsUpdate = matchingRecs.some((r) => {
            const recToks = new Set(
              String(r.sapObdNo || '')
                .split(/[,;\s/]+/)
                .map((t) => t.trim().toUpperCase())
                .filter(Boolean)
            );
            if (bucket.lineMatches.length > 0) {
              const rSo = normSoKey(r.salesOrder);
              const rMat = normalizeSkuKey(r.materialCode);
              const hits = bucket.lineMatches.filter((ml) => {
                const mSo = normSoKey(ml.salesOrder);
                const mMat = normalizeSkuKey(ml.materialCode);
                if (mMat && rMat && mMat !== rMat) return false;
                if (mSo && rSo && mSo === rSo) return true;
                return !mSo;
              });
              return hits.some((h) => !recToks.has(h.obdNo));
            }
            return Array.from(bucket.obds).some((tok) => !recToks.has(tok));
          });
          if (!needsUpdate) continue;
          const merged = Array.from(bucket.obds).join(', ');
          pairs.push({
            demandId: did,
            obdNo: merged,
            matchedLineObds: bucket.lineMatches.length > 0 ? bucket.lineMatches : undefined,
          });
        }
        if (pairs.length > 0) {
          applyBulkObdRef.current?.(pairs, { silent: false });
        }
        return;
      }
      if (ev.data.source === 'GD_BILL_BOT_SYNC_BILLS' && Array.isArray(ev.data.entries)) {
        applyPrintedBillsRef.current?.(
          ev.data.entries as Array<{
            billNo: string;
            obdNo?: string;
            salesOrder?: string;
            demandId?: string;
            partyName?: string;
            at?: string;
          }>,
          { silent: !Boolean(ev.data.force) }
        );
      }
    };
    const onFocusOrVisible = () => {
      if (document.visibilityState !== 'hidden') {
        requestBotLiveStatuses();
      }
    };
    const onDc10RulesUpdated = () => {
      setLiveDc10SeparateSkus(loadDc10SeparateSkuPatterns());
      const fresh = buildLatestQueue();
      if (fresh.trucks.length > 0) {
        cacheVl01nQueueForPull(fresh);
      }
    };
    const onDemandBotSignal = (ev: Event) => {
      const detail = (ev as CustomEvent<DemandBotSignalEntry>).detail;
      if (!detail?.demandId) return;
      const dUp = detail.demandId.trim().toUpperCase();
      if (detail.type === 'REOBD_ACTIVE') {
        setLiveBotReObdDemands((prev) => ({ ...prev, [dUp]: detail }));
      } else if (detail.type === 'NEW_ORDER_ADDED') {
        setLiveBotNewOrderAlerts((prev) => ({ ...prev, [dUp]: detail }));
      }
    };
    requestBotLiveStatuses();
    window.addEventListener('message', onBotMessage);
    window.addEventListener('focus', onFocusOrVisible);
    window.addEventListener('gd-dc10-skus-updated', onDc10RulesUpdated);
    window.addEventListener('gd-vl01n-demand-signal', onDemandBotSignal);
    document.addEventListener('visibilitychange', onFocusOrVisible);
    return () => {
      window.removeEventListener('message', onBotMessage);
      window.removeEventListener('focus', onFocusOrVisible);
      window.removeEventListener('gd-dc10-skus-updated', onDc10RulesUpdated);
      window.removeEventListener('gd-vl01n-demand-signal', onDemandBotSignal);
      document.removeEventListener('visibilitychange', onFocusOrVisible);
    };
  }, [
    currentMatrix,
    archive,
    cleanedData,
    opsConfig.materialSlocs,
    demandMeta,
    liveBotSkuLedger,
    liveDc10SeparateSkus,
    isPhoneClient,
  ]);
  const [showWhatsAppParserModal, setShowWhatsAppParserModal] = useState(false);
  const [showHardCopyScannerModal, setShowHardCopyScannerModal] = useState(false);
  const [rapidNextTruckMode, setRapidNextTruckMode] = useState<boolean>(() => {
    try {
      const savedMode = localStorage.getItem('gd_main_qi_after_create_v1');
      if (savedMode === 'open_demand') return false;
      if (savedMode === 'stay_draft') return true;
      return localStorage.getItem('gd_rapid_next_truck_mode') === 'true';
    } catch {
      return false;
    }
  });
  const [mainQuickAfterCreateAction, setMainQuickAfterCreateAction] = useState<'open_demand' | 'stay_draft'>(() => {
    try {
      const saved = localStorage.getItem('gd_main_qi_after_create_v1');
      if (saved === 'open_demand' || saved === 'stay_draft') return saved;
      return localStorage.getItem('gd_rapid_next_truck_mode') === 'true' ? 'stay_draft' : 'open_demand';
    } catch {
      return 'open_demand';
    }
  });
  const mainQuickAfterCreateActionRef = useRef<'open_demand' | 'stay_draft'>(mainQuickAfterCreateAction);
  mainQuickAfterCreateActionRef.current = mainQuickAfterCreateAction;
  const mainQuickAfterCreateTsRef = useRef<number>((() => {
    try {
      return Number(localStorage.getItem('gd_main_qi_after_create_ts_v1') || '0') || 0;
    } catch {
      return 0;
    }
  })());
  const persistMainQuickAfterCreatePref = useCallback(
    (mode: 'open_demand' | 'stay_draft') => {
      const ts = Date.now();
      mainQuickAfterCreateActionRef.current = mode;
      mainQuickAfterCreateTsRef.current = ts;
      try {
        localStorage.setItem('gd_main_qi_after_create_v1', mode);
        localStorage.setItem('gd_main_qi_after_create_ts_v1', String(ts));
        localStorage.setItem('gd_rapid_next_truck_mode', String(mode === 'stay_draft'));
      } catch {
        // Ignore storage quota errors; IndexedDB write below still persists
      }
      void idbSetJson('main_qi_after_create_v1', { mode, ts });
    },
    []
  );
  const handleChangeMainQuickAfterCreateAction = useCallback(
    (mode: 'open_demand' | 'stay_draft') => {
      setMainQuickAfterCreateAction(mode);
      setRapidNextTruckMode(mode === 'stay_draft');
      persistMainQuickAfterCreatePref(mode);
    },
    [persistMainQuickAfterCreatePref]
  );
  const handleToggleRapidNextTruckMode = useCallback(() => {
    const nextMode: 'open_demand' | 'stay_draft' =
      mainQuickAfterCreateActionRef.current === 'stay_draft' ? 'open_demand' : 'stay_draft';
    setRapidNextTruckMode(nextMode === 'stay_draft');
    setMainQuickAfterCreateAction(nextMode);
    persistMainQuickAfterCreatePref(nextMode);
  }, [persistMainQuickAfterCreatePref]);
  const [lastRapidCreated, setLastRapidCreated] = useState<{
    demandId: string;
    vehicleNo: string;
    colorCode: string;
    bags: number;
    mt: number;
  } | null>(null);
  const [prefillBatchPadRequest, setPrefillBatchPadRequest] = useState<{
    nonce: number;
    text: string;
  } | null>(null);
  const [showSapBillingModal, setShowSapBillingModal] = useState(false);
  const [sapBillingInitialTab, setSapBillingInitialTab] = useState<
    'matches' | 'mismatches' | 'unmatched' | 'date_summary' | 'detailed_audit' | undefined
  >(undefined);
  const recoViewActive = activeTab === 'vl06o_reco' || showSapBillingModal;
  const historicalObdNos = useMemo(() => {
    if (!recoViewActive) return [];
    const obds = new Set<string>();
    for (const bkp of backups) {
      for (const r of bkp.records) {
        for (const tok of String(r.sapObdNo || '').split(/[,;\s]+/)) {
          const up = tok.trim().toUpperCase();
          if (up) obds.add(up);
        }
      }
    }
    return Array.from(obds);
  }, [recoViewActive, backups]);
  const getHistoricalObdNosFromBackups = useCallback((): string[] => {
    const obds = new Set<string>();
    for (const bkp of backupsRef.current) {
      for (const r of bkp.records) {
        for (const tok of String(r.sapObdNo || '').split(/[,;\s]+/)) {
          const up = tok.trim().toUpperCase();
          if (up) obds.add(up);
        }
      }
    }
    return Array.from(obds);
  }, []);
  const combinedRecoWithBackups = useMemo(
    () =>
      recoViewActive
        ? buildCombinedRecoArchiveWithBackups(archive, backups)
        : { combinedArchive: archive, backupDemandIds: EMPTY_STRING_SET },
    [recoViewActive, archive, backups]
  );
  const openSapBillingWithTab = useCallback(
    (subTab?: 'matches' | 'mismatches' | 'unmatched' | 'date_summary' | 'detailed_audit') => {
      setSapBillingInitialTab(subTab);
      setShowSapBillingModal(false);
      setActiveTab('vl06o_reco');
    },
    []
  );
  const [opsRadarInitialSubTab, setOpsRadarInitialSubTab] =
    useState<OpsRadarSubTab>('boss_scorecard');
  const openOpsRadarWithTab = useCallback((subTab: OpsRadarSubTab) => {
    setOpsRadarInitialSubTab(subTab);
    setShowSapBillingModal(false);
    setActiveTab('ops_radar');
  }, []);
  const [showSkippedOrdersModal, setShowSkippedOrdersModal] = useState(false);
  const [showEodWizard, setShowEodWizard] = useState(false);
  const [showPendingDiffModal, setShowPendingDiffModal] = useState(false);
  const [showShortcutsModal, setShowShortcutsModal] = useState(false);
  const [showUserGuideModal, setShowUserGuideModal] = useState(false);
  const [showSpotlight, setShowSpotlight] = useState(false);
  const [spotlightTCodeHint, setSpotlightTCodeHint] = useState(false);
  const [showQuickInputPopup, setShowQuickInputPopup] = useState(false);
  const [quickPopupWindowMode, setQuickPopupWindowMode] = useState<
    'normal' | 'minimized' | 'maximized'
  >('normal');
  const [quickPopupSessionActive, setQuickPopupSessionActive] = useState(false);
  const showQuickInputPopupRef = useRef(showQuickInputPopup);
  showQuickInputPopupRef.current = showQuickInputPopup;
  const quickPopupSessionActiveRef = useRef(quickPopupSessionActive);
  quickPopupSessionActiveRef.current = quickPopupSessionActive;
  const openQuickInputPopup = useCallback(
    (focusTarget: 'focus-vehicle' | 'focus-express' | 'focus-parties' = 'focus-vehicle') => {
      setQuickPopupSessionActive(true);
      setShowQuickInputPopup(true);
      setQuickPopupWindowMode((prev) => (prev === 'minimized' ? 'normal' : prev));
      if (typeof window !== 'undefined') {
        requestAnimationFrame(() => {
          window.dispatchEvent(
            new CustomEvent('gd-quickinput-action', { detail: { action: focusTarget } })
          );
        });
        window.setTimeout(() => {
          window.dispatchEvent(
            new CustomEvent('gd-quickinput-action', { detail: { action: focusTarget } })
          );
        }, 60);
      }
    },
    []
  );
  const [showTruckBalancer, setShowTruckBalancer] = useState(false);
  const [partyHistoryTarget, setPartyHistoryTarget] = useState<PartyHistoryTarget | null>(null);
  const [showCalcWidget, setShowCalcWidget] = useState(false);
  const [calcLoadRequest, setCalcLoadRequest] = useState<CalcLoadRequest | null>(null);
  const handleOpenCalculatorForDemand = useCallback(
    (demandId: string, vehicleNo: string) => {
      setShowCalcWidget(true);
      setCalcLoadRequest({
        nonce: Date.now(),
        mode: demandId ? 'demand' : 'vehicle',
        demandId,
        vehicleNo,
      });
    },
    []
  );
  const [showSapStrip, setShowSapStrip] = useState(false);
  const [showThermalModal, setShowThermalModal] = useState(false);
  const [showBrandStampModal, setShowBrandStampModal] = useState(false);
  const [showDeliveryBillingModal, setShowDeliveryBillingModal] = useState(false);
  const [showOfflinePortableModal, setShowOfflinePortableModal] = useState(false);
  const [offlineExportBusy, setOfflineExportBusy] = useState<
    'html' | 'portable' | 'exe' | 'android' | null
  >(null);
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
  const readonlyPeekFileInputRef = useRef<HTMLInputElement | null>(null);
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
      // Auto-reclaim bulky secondary/IndexedDB-backed keys from localStorage and retry once
      try {
        const reclaimableKeys = [
          STORAGE_KEYS.backups,
          STORAGE_KEYS.lastSapReco,
          STORAGE_KEYS.pendingDiff,
          STORAGE_KEYS.fgDiff,
          STORAGE_KEYS.pendingBaseline,
        ];
        for (const rk of reclaimableKeys) {
          if (rk !== key) {
            localStorage.removeItem(rk);
          }
        }
        localStorage.setItem(key, serialized);
        return true;
      } catch {
        // Still over quota even after reclaiming secondary caches
      }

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
          `Browser storage (~${usageLabel}) limit par pahunch gaya hai. Data IndexedDB me safe hai — lekin fast performance ke liye Export Backup (.xlsx ya JSON) download karke purana archive clean karein.`
        );
      }
      return false;
    }
  }, []);

  // Debounced localStorage persistence for large arrays (keeps typing & UI crisp) + IndexedDB overflow safety
  useEffect(() => {
    const timer = setTimeout(() => {
      const ok = writeStorageSafe(STORAGE_KEYS.cleaned, JSON.stringify(cleanedData));
      if (!ok) {
        void idbSetJson('cleaned_v1', cleanedData);
      }
    }, 380);
    return () => clearTimeout(timer);
  }, [cleanedData, writeStorageSafe]);

  useEffect(() => {
    const timer = setTimeout(() => {
      const ok = writeStorageSafe(STORAGE_KEYS.archive, JSON.stringify(archive));
      if (!ok) {
        void idbSetJson('archive_v1', archive);
      }
    }, 380);
    return () => clearTimeout(timer);
  }, [archive, writeStorageSafe]);

  useEffect(() => {
    writeStorageSafe(STORAGE_KEYS.colorCounter, JSON.stringify(colorCounter));
  }, [colorCounter, writeStorageSafe]);

  useEffect(() => {
    const timer = setTimeout(() => {
      void idbSetJson('backups_v1', backups);
      let totalBackupRecords = 0;
      for (const bkp of backups) {
        if (bkp && Array.isArray(bkp.records)) {
          totalBackupRecords += bkp.records.length;
          if (totalBackupRecords > 700) break;
        }
      }
      if (totalBackupRecords > 700) {
        try {
          localStorage.removeItem(STORAGE_KEYS.backups);
        } catch {
          // Ignore cleanup errors
        }
        return;
      }
      const serialized = JSON.stringify(backups);
      if (serialized.length <= 350000) {
        writeStorageSafe(STORAGE_KEYS.backups, serialized);
      } else {
        try {
          localStorage.removeItem(STORAGE_KEYS.backups);
        } catch {
          // Ignore cleanup errors
        }
      }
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

  const persistFgDeductionMode = useCallback(
    (nextMode: FgDeductionMode) => {
      const ts = Date.now();
      setFgDeductionMode(nextMode);
      writeStorageSafe(STORAGE_KEYS.fgDeductionMode, JSON.stringify(nextMode));
      writeStorageSafe(FG_DEDUCTION_MODE_TS_KEY, String(ts));
      void idbSetJson('fg_deduction_mode_pref_v1', { mode: nextMode, ts });
    },
    [writeStorageSafe]
  );

  const persistFgBaselineAt = useCallback(
    (baselineIso: string) => {
      const ts = Date.now();
      writeStorageSafe(FG_BASELINE_AT_KEY, baselineIso);
      writeStorageSafe(FG_BASELINE_TS_KEY, String(ts));
      void idbSetJson('fg_baseline_pref_v1', { fgBaselineAt: baselineIso, ts });
    },
    [writeStorageSafe]
  );

  useEffect(() => {
    writeStorageSafe(STORAGE_KEYS.fgDeductionMode, JSON.stringify(fgDeductionMode));
  }, [fgDeductionMode, writeStorageSafe]);

  useEffect(() => {
    const timer = setTimeout(() => {
      const ok = writeStorageSafe(STORAGE_KEYS.opsConfig, JSON.stringify(opsConfig));
      if (!ok && opsConfig.fgBaselineAt) {
        void idbSetJson('fg_baseline_pref_v1', {
          fgBaselineAt: opsConfig.fgBaselineAt,
          ts: Date.now(),
        });
      }
    }, 350);
    return () => clearTimeout(timer);
  }, [opsConfig, writeStorageSafe]);

  useEffect(() => {
    writeStorageSafe(STORAGE_KEYS.pendingBatches, JSON.stringify(pendingBatches));
  }, [pendingBatches, writeStorageSafe]);

  const writeSapRecoStorage = useCallback(
    (snap: PersistedSapBillingRecoSnapshot | null) => {
      try {
        if (!snap) {
          localStorage.removeItem(STORAGE_KEYS.lastSapReco);
          void idbDeleteKey('last_sap_reco_v1');
          return;
        }
        void idbSetJson('last_sap_reco_v1', snap);
        const serialized = JSON.stringify(snap);
        if (serialized.length <= 300000) {
          writeStorageSafe(STORAGE_KEYS.lastSapReco, serialized);
        } else {
          // Keep full snapshot in IndexedDB only so localStorage stays lean and warning-free
          localStorage.removeItem(STORAGE_KEYS.lastSapReco);
        }
      } catch {
        // Ignore storage errors
      }
    },
    [writeStorageSafe]
  );

  useEffect(() => {
    writeSapRecoStorage(lastSapRecoSnapshot);
  }, [lastSapRecoSnapshot, writeSapRecoStorage]);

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
      const cleanedOk = writeStorageSafe(STORAGE_KEYS.cleaned, JSON.stringify(cleanedRef.current));
      if (!cleanedOk) void idbSetJson('cleaned_v1', cleanedRef.current);
      const archiveOk = writeStorageSafe(STORAGE_KEYS.archive, JSON.stringify(archiveRef.current));
      if (!archiveOk) void idbSetJson('archive_v1', archiveRef.current);
      void idbSetJson('backups_v1', backupsRef.current);
      const bkSer = JSON.stringify(backupsRef.current);
      if (bkSer.length <= 350000) {
        writeStorageSafe(STORAGE_KEYS.backups, bkSer);
      } else {
        try {
          localStorage.removeItem(STORAGE_KEYS.backups);
        } catch {
          // Ignore cleanup errors
        }
      }
      writeStorageSafe(STORAGE_KEYS.demandMeta, JSON.stringify(demandMetaRef.current));
      writeStorageSafe(STORAGE_KEYS.fgStock, JSON.stringify(fgStockRef.current));
      writeStorageSafe(STORAGE_KEYS.opsConfig, JSON.stringify(opsConfigRef.current));
      writeStorageSafe(STORAGE_KEYS.pendingBatches, JSON.stringify(pendingBatchesRef.current));
      writeSapRecoStorage(lastSapRecoSnapshotRef.current);
    };
    window.addEventListener('beforeunload', flushStorage);
    window.addEventListener('pagehide', flushStorage);
    return () => {
      window.removeEventListener('beforeunload', flushStorage);
      window.removeEventListener('pagehide', flushStorage);
    };
  }, [writeStorageSafe, writeSapRecoStorage]);

  // Unified browser print auto-fit for All Individual, All Merged, and Row-Wise Demand sheets
  useEffect(() => {
    const onBeforePrint = () => {
      fitAllPrintableSheetsInDocument({ includeActiveDemand: false });
    };
    const onAfterPrint = () => {
      resetAllPrintableSheetsInDocument();
    };
    window.addEventListener('beforeprint', onBeforePrint);
    window.addEventListener('afterprint', onAfterPrint);
    return () => {
      window.removeEventListener('beforeprint', onBeforePrint);
      window.removeEventListener('afterprint', onAfterPrint);
    };
  }, []);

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

  const handleDownloadAndroidApkBuilderKit = useCallback(
    async (includeCurrentData: boolean) => {
      setOfflineExportBusy('android');
      try {
        const res = await exportAndroidApkBuilderKit({ includeCurrentData });
        const sizeMb = (res.sizeBytes / (1024 * 1024)).toFixed(2);
        pushToast(
          'success',
          'Android APK Builder Kit Downloaded',
          `${res.filename} (${sizeMb} MB) — BUILD_ANDROID_APK.cmd ya included GitHub Cloud Builder se .apk banayein.`
        );
      } catch (err) {
        pushToast(
          'error',
          'Android APK Kit Failed',
          err instanceof Error ? err.message : 'Unable to build Android APK Builder kit.'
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
      upsertAutoBackupSnapshot(archiveRef.current);
      const enrichedRestoredCleaned = assignSalesOrderLineItems(parsed.cleanedData);
      setCleanedData(enrichedRestoredCleaned);
      setArchive(parsed.archive);
      archiveRef.current = parsed.archive;
      setColorCounter(parsed.colorCounter);
      setDefaultBagWeightKg(parsed.defaultBagWeightKg);
      persistFgDeductionMode(parsed.fgDeductionMode);
      if (parsed.opsConfig?.fgBaselineAt) {
        persistFgBaselineAt(parsed.opsConfig.fgBaselineAt);
      }
      setFgStock(parsed.fgStock);
      setDemandMeta((prev) => ({ ...prev, ...parsed.demandMeta }));
      if (parsed.opsConfig.branding) {
        saveBrandingLocalMirror(resolveBrandingConfig(null, parsed.opsConfig.branding));
      }
      setOpsConfig({ ...createEmptyWorkspaceOpsConfig(), ...parsed.opsConfig });
      const summaries = getDistinctDemandSummaries(parsed.archive);
      const todayIso = localDateIso();
      const restoredPrimaryDate = resolvePrimaryArchiveDateIso(parsed.archive);
      setQuickDemandDate(restoredPrimaryDate && restoredPrimaryDate !== todayIso ? restoredPrimaryDate : '');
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
        'Full Workspace Restored (Today Saved)',
        `Loaded ${parsed.cleanedData.length} pending rows & ${parsed.archive.length} archive rows. Upar 'Wapas Today' se kabhi bhi wapas ja sakte hain.`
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
      opsCfg: WorkspaceOpsConfig,
      botState?: {
        skuLedger?: Record<string, SkuLedgerEntry>;
        reObdDemands?: Record<string, DemandBotSignalEntry>;
        newOrderAlerts?: Record<string, DemandBotSignalEntry>;
        dc10SeparateSkus?: string[];
      }
    ) => {
      const opsStable = {
        ...opsCfg,
        activityLog: [],
      };
      const botStable = botState
        ? {
            sl: Object.entries(botState.skuLedger || {})
              .sort(([a], [b]) => a.localeCompare(b))
              .map(
                ([k, v]) =>
                  `${k}:${v?.lastStatus || ''}:${v?.punchedQty || 0}:${v?.remainingQty || 0}:${(v?.obds || []).join(',')}`
              ),
            ro: Object.keys(botState.reObdDemands || {}).sort(),
            na: Object.keys(botState.newOrderAlerts || {}).sort(),
            dc: botState.dc10SeparateSkus || [],
          }
        : undefined;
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
        ...(botStable ? { b: botStable } : {}),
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
        botSyncState: buildBotSyncStateSnapshot(
          liveBotSkuLedgerRef.current,
          liveBotReObdDemandsRef.current,
          liveBotNewOrderAlertsRef.current,
          liveDc10SeparateSkusRef.current
        ),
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
              opsConfigRef.current,
              {
                skuLedger: liveBotSkuLedgerRef.current,
                reObdDemands: liveBotReObdDemandsRef.current,
                newOrderAlerts: liveBotNewOrderAlertsRef.current,
                dc10SeparateSkus: liveDc10SeparateSkusRef.current,
              }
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

  const applyCloudWorkspaceInfo = useCallback(
    (
      info: CloudWorkspaceInfo,
      meta: {
        colorCounter: number;
        defaultBagWeightKg: number;
        pendingShardCount: number;
        archiveShardCount: number;
      }
    ) => {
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
    [computeSyncDigest, markApplyingRemote]
  );

  const applyCloudWorkspaceData = useCallback(
    (data: {
      cleanedData?: CleanedOrderRow[];
      archive?: ArchiveRecord[];
      demandMeta?: Record<string, DemandLogisticsMeta>;
      fgStock?: FgStockItem[];
      opsConfig?: WorkspaceOpsConfig;
      botSyncState?: BotCloudSyncState;
      initialHydrationComplete?: boolean;
    }) => {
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
      const incomingBot =
        !blockRemoteHardMeta && data.botSyncState !== undefined ? data.botSyncState : undefined;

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

        let persistedLocalCutoff = '';
        try {
          persistedLocalCutoff = localStorage.getItem(FG_BASELINE_AT_KEY) || '';
        } catch {
          // ignore
        }
        const localCutoffCandidate =
          (Date.parse(prevOps.fgBaselineAt || '') || 0) >=
          (Date.parse(persistedLocalCutoff || '') || 0)
            ? prevOps.fgBaselineAt || ''
            : persistedLocalCutoff;
        const localCutoffMs = Date.parse(localCutoffCandidate || '') || 0;
        const remoteCutoffMs = Date.parse(incomingOps.fgBaselineAt || '') || 0;
        const mergedFgBaselineAt =
          localCutoffMs > remoteCutoffMs
            ? localCutoffCandidate
            : incomingOps.fgBaselineAt || localCutoffCandidate || '';
        const mergedOpeningSnapshotAt =
          (Date.parse(incomingOps.openingFgSnapshotAt || '') || 0) >=
          (Date.parse(mergedFgBaselineAt || '') || 0)
            ? incomingOps.openingFgSnapshotAt
            : mergedFgBaselineAt || prevOps.openingFgSnapshotAt || '';

        nextOps = {
          ...createEmptyWorkspaceOpsConfig(),
          ...incomingOps,
          fgBaselineAt: mergedFgBaselineAt,
          openingFgSnapshotAt: mergedOpeningSnapshotAt,
          ...(mergedBranding ? { branding: mergedBranding } : {}),
          billingSkuRates: mergedRates,
          partyBillingDetails: mergedParties,
          customBuilder: normalizeCustomBuilderConfig(
            incomingOps.customBuilder ?? prevOps.customBuilder
          ),
        };
        if (mergedFgBaselineAt) {
          persistFgBaselineAt(mergedFgBaselineAt);
        }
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

      let nextSkuLedger = liveBotSkuLedgerRef.current;
      let nextReObd = liveBotReObdDemandsRef.current;
      let nextAlerts = liveBotNewOrderAlertsRef.current;
      let nextDc10Skus = liveDc10SeparateSkusRef.current;
      let localHasNewerBotLedger = false;
      if (incomingBot !== undefined) {
        if (incomingBot.skuLedger && typeof incomingBot.skuLedger === 'object') {
          const cloudLedger = incomingBot.skuLedger as unknown as Record<string, SkuLedgerEntry>;
          const { merged: mergedLedger, changed: cloudAddedNewer } = mergeSkuLedgerByUpdatedAt(
            liveBotSkuLedgerRef.current,
            cloudLedger
          );
          localHasNewerBotLedger = mergeSkuLedgerByUpdatedAt(
            cloudLedger,
            liveBotSkuLedgerRef.current
          ).changed;
          nextSkuLedger = mergedLedger;
          liveBotSkuLedgerRef.current = nextSkuLedger;
          setLiveBotSkuLedger(nextSkuLedger);
          try {
            localStorage.setItem(SKU_LEDGER_MIRROR_KEY, JSON.stringify(nextSkuLedger));
          } catch {
            // ignore
          }
          if (cloudAddedNewer && !isPhoneClient) {
            syncSkuLedgerToExtension(nextSkuLedger);
          }
        }
        if (incomingBot.reObdDemands && typeof incomingBot.reObdDemands === 'object') {
          nextReObd = incomingBot.reObdDemands as unknown as Record<string, DemandBotSignalEntry>;
          liveBotReObdDemandsRef.current = nextReObd;
          setLiveBotReObdDemands(nextReObd);
          try {
            localStorage.setItem(REOBD_DEMANDS_MIRROR_KEY, JSON.stringify(nextReObd));
          } catch {
            // ignore
          }
        }
        if (incomingBot.newOrderAlerts && typeof incomingBot.newOrderAlerts === 'object') {
          nextAlerts = incomingBot.newOrderAlerts as unknown as Record<string, DemandBotSignalEntry>;
          liveBotNewOrderAlertsRef.current = nextAlerts;
          setLiveBotNewOrderAlerts(nextAlerts);
          try {
            localStorage.setItem(NEW_ORDER_ALERTS_MIRROR_KEY, JSON.stringify(nextAlerts));
          } catch {
            // ignore
          }
        }
        if (Array.isArray(incomingBot.dc10SeparateSkus) && incomingBot.dc10SeparateSkus.length > 0) {
          nextDc10Skus = saveDc10SeparateSkuPatterns(incomingBot.dc10SeparateSkus);
          liveDc10SeparateSkusRef.current = nextDc10Skus;
          setLiveDc10SeparateSkus(nextDc10Skus);
        }
      }

      const wasHydrated = cloudReadyRef.current;
      if (data.initialHydrationComplete) {
        cloudReadyRef.current = true;
        const botOnlyDigest = JSON.stringify({
          l: Object.keys(nextSkuLedger).length,
          t: Object.values(nextSkuLedger).reduce((mx, e) => Math.max(mx, Number(e?.updatedAt || 0)), 0),
          r: Object.keys(nextReObd).sort(),
          a: Object.keys(nextAlerts).sort(),
          d: nextDc10Skus,
        });
        if (!localHasNewerBotLedger) {
          lastCloudDigestRef.current = computeSyncDigest(
            nextCleaned,
            nextArchive,
            colorCounterRef.current,
            bagWeightRef.current,
            nextMeta,
            nextFg,
            nextOps,
            {
              skuLedger: nextSkuLedger,
              reObdDemands: nextReObd,
              newOrderAlerts: nextAlerts,
              dc10SeparateSkus: nextDc10Skus,
            }
          );
          lastPushedBotDigestRef.current = botOnlyDigest;
        } else {
          lastPushedBotDigestRef.current = '';
        }
        lastPushedPendingDigestRef.current = computePendingOrdersDigest(nextCleaned);
      }

      if (
        wasHydrated &&
        (incomingCleaned !== undefined ||
          incomingArchive !== undefined ||
          incomingMeta !== undefined ||
          incomingFg !== undefined ||
          incomingOps !== undefined ||
          incomingBot !== undefined)
      ) {
        playSoundFx('cloud_sync');
      }
    },
    [computeSyncDigest, isPhoneClient, markApplyingRemote, persistFgBaselineAt]
  );

  const handlePullCloudNow = useCallback(
    async (opts?: { silent?: boolean }) => {
      if (!firebaseUser || !cloudWorkspace?.workspaceId) {
        if (!opts?.silent) {
          pushToast(
            'info',
            'Cloud Sync Connect Nahi Hai',
            'Pehle Cloud Sync me Email/Password se Sign In karke PC ka Join Code enter karein.'
          );
        }
        return;
      }
      if (!opts?.silent) setSyncBusy(true);
      try {
        await resumeFirestoreNetwork(true);
        const pulled = await pullWorkspaceStateFromCloud(cloudWorkspace.workspaceId);
        applyCloudWorkspaceInfo(pulled.workspace, pulled.meta);
        applyCloudWorkspaceData(pulled.data);
        if (!opts?.silent) {
          const fgSkus = pulled.data.fgStock.filter((f) => (Number(f.stockQty) || 0) > 0).length;
          playSoundFx('cloud_sync');
          pushToast(
            'success',
            'PC Cloud Synced to Phone',
            `${pulled.data.cleanedData.length} Pending · ${fgSkus} FG SKUs · ${pulled.data.archive.length} Archive rows live load ho gaye.`
          );
        }
      } catch (err) {
        if (!opts?.silent) {
          pushToast(
            'error',
            'Cloud Pull Failed',
            err instanceof Error ? err.message : 'Unable to pull latest cloud workspace.'
          );
        }
      } finally {
        if (!opts?.silent) setSyncBusy(false);
      }
    },
    [
      firebaseUser,
      cloudWorkspace?.workspaceId,
      applyCloudWorkspaceInfo,
      applyCloudWorkspaceData,
      pushToast,
    ]
  );

  const lastHiddenAtMsRef = useRef<number>(0);
  useEffect(() => {
    if (typeof window === 'undefined' || !isAndroidMobileRuntime()) return;
    if (!firebaseUser || !cloudWorkspace?.workspaceId) return;

    const onVisibilityChange = () => {
      if (document.visibilityState === 'hidden') {
        lastHiddenAtMsRef.current = Date.now();
      } else if (document.visibilityState === 'visible') {
        const hiddenMs =
          lastHiddenAtMsRef.current > 0 ? Date.now() - lastHiddenAtMsRef.current : 0;
        if (hiddenMs >= 30_000) {
          void handlePullCloudNow({ silent: true });
        }
      }
    };
    const onOnline = () => {
      void handlePullCloudNow({ silent: true });
    };

    document.addEventListener('visibilitychange', onVisibilityChange);
    window.addEventListener('online', onOnline);
    return () => {
      document.removeEventListener('visibilitychange', onVisibilityChange);
      window.removeEventListener('online', onOnline);
    };
  }, [firebaseUser, cloudWorkspace?.workspaceId, handlePullCloudNow]);

  const handleRunSapSyncBot = useCallback(() => {
    if (isAndroidMobileRuntime()) {
      if (firebaseUser && cloudWorkspace?.workspaceId) {
        void handlePullCloudNow({ silent: false });
      } else {
        setShowWatchFolderModal(true);
        pushToast(
          'info',
          'Android SAP Sync Center',
          'Phone par 1-tap PC Cloud Pull ya Phone Excel (VA05/MB52/VL06O) select karke sync karein.'
        );
      }
      return;
    }
    window.postMessage({ source: 'GD_APP_CMD', action: 'REMOTE_RUN_SYNC_CYCLE' }, '*');
  }, [firebaseUser, cloudWorkspace?.workspaceId, handlePullCloudNow, pushToast]);

  // Live Firestore real-time subscription whenever connected to a workspace
  useEffect(() => {
    if (!firebaseUser || !cloudWorkspace?.workspaceId) return;
    const unsub = subscribeToCloudWorkspace(cloudWorkspace.workspaceId, {
      onWorkspaceInfo: applyCloudWorkspaceInfo,
      onDataLoaded: applyCloudWorkspaceData,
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
        if (isFirestoreInternalAssertionError(err)) {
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
  }, [firebaseUser, cloudWorkspace?.workspaceId, pushToast, applyCloudWorkspaceInfo, applyCloudWorkspaceData]);

  // Mobile <-> PC Remote SAP Bot Relay (Firestore event-driven command + live telemetry mirror)
  const remoteRelayStateRef = useRef<WorkspaceBotRelayState | null>(remoteRelayState);
  remoteRelayStateRef.current = remoteRelayState;
  const vl01nBotStatusRef = useRef<Vl01nBotLiveStatus | null>(vl01nBotStatus);
  vl01nBotStatusRef.current = vl01nBotStatus;
  const initialRelaySeqCapturedRef = useRef<boolean>(false);
  const lastHandledRemoteSeqRef = useRef<number>(0);
  const lastPushedRelaySigRef = useRef<string>('');
  const relayStatusTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);

  const parseBotTargetArg = useCallback((rawArg?: string) => {
    const trimmed = String(rawArg || '').trim();
    if (!trimmed || trimmed === 'background') return undefined;
    const parts = trimmed
      .split('|')
      .map((p) => p.trim())
      .filter(Boolean);
    let did = '';
    let so = '';
    let scope: Vl01nQueueScope | undefined;
    let targetDateIso: string | undefined;
    let ignoreDoneSku: boolean | undefined;

    for (const part of parts) {
      if (part.startsWith('DM:')) did = part.slice(3).trim();
      else if (part.startsWith('SO:')) so = part.slice(3).trim();
      else if (part.startsWith('SC:')) {
        const scVal = part.slice(3).trim();
        if (
          scVal === 'current' ||
          scVal === 'today_and_pending' ||
          scVal === 'today' ||
          scVal === 'date' ||
          scVal === 'pending_all'
        ) {
          scope = scVal;
        }
      } else if (part.startsWith('DT:')) {
        const dtVal = part.slice(3).trim();
        if (dtVal) targetDateIso = dtVal;
      } else if (part.startsWith('IG:')) {
        ignoreDoneSku = part.slice(3).trim() !== '0';
      }
    }

    if (!did && !scope && ignoreDoneSku === undefined && !targetDateIso) return undefined;

    const label = did
      ? so
        ? `${did} · SO ${so}`
        : did
      : scope === 'date' && targetDateIso
      ? `Date ${targetDateIso}`
      : scope === 'current'
      ? 'Active Demand'
      : scope === 'today'
      ? 'Today'
      : scope === 'pending_all'
      ? 'All Pending'
      : 'Today + Pending';

    return {
      scope,
      targetDateIso,
      ignoreDoneSku,
      selectedDemandIds: did ? [did] : undefined,
      focusDemandId: did || undefined,
      onlySalesOrder: so || undefined,
      label,
    };
  }, []);

  const pushFreshQueueToVl01nExtension = useCallback(
    (
      announce: boolean,
      targetOpts?: {
        scope?: Vl01nQueueScope;
        targetDateIso?: string;
        ignoreDoneSku?: boolean;
        selectedDemandIds?: string[];
        focusDemandId?: string;
        onlySalesOrder?: string;
      }
    ): number => {
      let ledger: Record<string, SkuLedgerEntry> = liveBotSkuLedgerRef.current || {};
      try {
        const raw = localStorage.getItem(SKU_LEDGER_MIRROR_KEY);
        if (raw) {
          const parsed = JSON.parse(raw);
          if (parsed && typeof parsed === 'object') {
            ledger = { ...ledger, ...(parsed as Record<string, SkuLedgerEntry>) };
          }
        }
      } catch {
        // ignore storage errors
      }
      const activeMat = currentMatrixRef.current;
      const focusId =
        targetOpts?.focusDemandId ||
        (activeMat && !activeMat.isMultiDemand ? activeMat.demandId : undefined);
      const unified = buildUnifiedVl01nQueueState({
        scope: targetOpts?.scope || 'today_and_pending',
        targetDateIso: targetOpts?.targetDateIso,
        selectedDemandIds: targetOpts?.selectedDemandIds,
        focusDemandId: focusId,
        onlySalesOrder: targetOpts?.onlySalesOrder,
        ignoreDoneSku: targetOpts?.ignoreDoneSku !== false,
        currentMatrix: activeMat,
        archive: archiveRef.current,
        cleanedData: cleanedRef.current,
        materialSlocs: opsConfigRef.current.materialSlocs,
        demandMeta: demandMetaRef.current,
        skuLedger: ledger,
        dc10SeparateSkus: liveDc10SeparateSkusRef.current,
      });

      if (unified.effectivePayload.trucks.length > 0) {
        publishVl01nQueueToExtension(unified.effectivePayload, announce, {
          replaceAll: true,
          preserveCursor: false,
        });
      } else {
        clearVl01nQueueInExtension();
      }
      return unified.effectivePayload.trucks.length;
    },
    []
  );

  const handleResetBotDemandMemory = useCallback(
    (demandId: string) => {
      const cleanDid = String(demandId || '').trim();
      if (!cleanDid) return;
      if (!isPhoneClient) {
        clearVl01nDemandMemoryInExtension(cleanDid);
      }
      const dUp = cleanDid.toUpperCase();
      setLiveBotReObdDemands((prev) => {
        const next: Record<string, DemandBotSignalEntry> = {
          ...prev,
          [dUp]: {
            demandId: cleanDid,
            type: 'REOBD_ACTIVE',
            reason: 'Manual Re-OBD Reset',
            ts: Date.now(),
          },
        };
        try {
          localStorage.setItem(REOBD_DEMANDS_MIRROR_KEY, JSON.stringify(next));
        } catch {
          // ignore
        }
        return next;
      });
    },
    [isPhoneClient]
  );

  const handleSetBotOrderSkip = useCallback(
    (targetDid: string, targetSo: string, skip: boolean, reason?: string) => {
      const cleanDid = String(targetDid || '').trim();
      const cleanSo = String(targetSo || '').trim().toUpperCase();
      if (!cleanDid || !cleanSo) return;
      const prev = demandMetaRef.current || {};
      const matchedKey =
        Object.keys(prev).find((k) => k.trim().toUpperCase() === cleanDid.toUpperCase()) ||
        cleanDid;
      const cur = prev[matchedKey] || {
        driverName: '',
        driverMobile: '',
        transporterName: '',
        lrChallanNo: '',
        truckCapacityMt: 0,
      };
      const nextSkips = { ...(cur.botSkippedSos || {}) };
      let nextMeta: Record<string, DemandLogisticsMeta> | null = null;
      if (skip) {
        nextSkips[cleanSo] = {
          reason: String(reason || 'Skipped by User').trim().slice(0, 100),
          at: new Date().toISOString(),
        };
        nextMeta = { ...prev, [matchedKey]: { ...cur, botSkippedSos: nextSkips } };
      } else {
        let removed = false;
        for (const k of Object.keys(nextSkips)) {
          if (k.trim().toUpperCase() === cleanSo) {
            delete nextSkips[k];
            removed = true;
          }
        }
        if (removed) {
          nextMeta = {
            ...prev,
            [matchedKey]: {
              ...cur,
              botSkippedSos: Object.keys(nextSkips).length > 0 ? nextSkips : undefined,
            },
          };
        }
      }
      if (!nextMeta) return;
      demandMetaRef.current = nextMeta;
      setDemandMeta(nextMeta);
    },
    []
  );

  const handleMarkBotTrucksDone = useCallback(
    (trucks: FioriVl01nTruckQueue[]) => {
      if (!Array.isArray(trucks) || trucks.length === 0) return;
      const nowTs = Date.now();
      const added: Record<string, SkuLedgerEntry> = {};
      const doneDidSet = new Set<string>();
      for (const tr of trucks) {
        if (!tr || !tr.demandId) continue;
        doneDidSet.add(tr.demandId.trim().toUpperCase());
        Object.assign(
          added,
          buildManualDoneEntriesForTruck(tr, liveBotSkuLedgerRef.current, nowTs)
        );
      }
      if (Object.keys(added).length === 0) return;
      const nextLedger: Record<string, SkuLedgerEntry> = {
        ...liveBotSkuLedgerRef.current,
        ...added,
      };
      liveBotSkuLedgerRef.current = nextLedger;
      setLiveBotSkuLedger(nextLedger);
      try {
        localStorage.setItem(SKU_LEDGER_MIRROR_KEY, JSON.stringify(nextLedger));
      } catch {
        // ignore
      }
      // Clear Re-OBD & New Order alerts for demands marked complete
      setLiveBotReObdDemands((prev) => {
        let changed = false;
        const next = { ...prev };
        for (const dUp of doneDidSet) {
          if (next[dUp]) {
            delete next[dUp];
            changed = true;
          }
        }
        if (changed) {
          try {
            localStorage.setItem(REOBD_DEMANDS_MIRROR_KEY, JSON.stringify(next));
          } catch {
            // ignore
          }
          return next;
        }
        return prev;
      });
      setLiveBotNewOrderAlerts((prev) => {
        let changed = false;
        const next = { ...prev };
        for (const dUp of doneDidSet) {
          if (next[dUp]) {
            delete next[dUp];
            changed = true;
          }
        }
        if (changed) {
          try {
            localStorage.setItem(NEW_ORDER_ALERTS_MIRROR_KEY, JSON.stringify(next));
          } catch {
            // ignore
          }
          return next;
        }
        return prev;
      });
      // Clear skipped SO flags for demands marked complete
      const curMeta = demandMetaRef.current || {};
      let metaChanged = false;
      const nextMeta = { ...curMeta };
      for (const mk of Object.keys(nextMeta)) {
        if (!doneDidSet.has(mk.trim().toUpperCase())) continue;
        if (nextMeta[mk]?.botSkippedSos) {
          nextMeta[mk] = { ...nextMeta[mk], botSkippedSos: undefined };
          metaChanged = true;
        }
      }
      if (metaChanged) {
        demandMetaRef.current = nextMeta;
        setDemandMeta(nextMeta);
      }
      if (!isPhoneClient) {
        syncSkuLedgerToExtension(nextLedger);
      }
      pushToast(
        'success',
        trucks.length === 1
          ? `✓ ${trucks[0].vehicleNo || trucks[0].demandId} Done`
          : `✓ ${trucks.length} Gaadi Done`,
        'Bot queue, Cloud aur Mobile me sync ho raha hai (Archive safe).'
      );
    },
    [isPhoneClient, pushToast]
  );

  const handleMarkBotOrderDone = useCallback(
    (truck: FioriVl01nTruckQueue, order: FioriVl01nSalesOrderJob) => {
      if (!truck?.demandId || !order?.salesOrder) return;
      const nowTs = Date.now();
      const added = buildManualDoneEntriesForOrder(
        truck,
        order,
        liveBotSkuLedgerRef.current,
        nowTs
      );
      if (Object.keys(added).length === 0) return;
      const nextLedger: Record<string, SkuLedgerEntry> = {
        ...liveBotSkuLedgerRef.current,
        ...added,
      };
      liveBotSkuLedgerRef.current = nextLedger;
      setLiveBotSkuLedger(nextLedger);
      try {
        localStorage.setItem(SKU_LEDGER_MIRROR_KEY, JSON.stringify(nextLedger));
      } catch {
        // ignore
      }
      handleSetBotOrderSkip(truck.demandId, order.salesOrder, false);
      if (!isPhoneClient) {
        syncSkuLedgerToExtension(nextLedger);
      }
      pushToast(
        'success',
        `✓ SO ${order.salesOrder} Done`,
        `${truck.vehicleNo || truck.demandId} · Cloud & Mobile me sync ho raha hai.`
      );
    },
    [handleSetBotOrderSkip, isPhoneClient, pushToast]
  );

  const pushFreshQueueRef = useRef(pushFreshQueueToVl01nExtension);
  pushFreshQueueRef.current = pushFreshQueueToVl01nExtension;
  const handleRunVl01nBotRef = useRef(handleRunVl01nBot);
  handleRunVl01nBotRef.current = handleRunVl01nBot;
  const handleStopVl01nBotRef = useRef(handleStopVl01nBot);
  handleStopVl01nBotRef.current = handleStopVl01nBot;
  const relayPushToastRef = useRef(pushToast);
  relayPushToastRef.current = pushToast;

  const handleRefreshRelay = useCallback(async () => {
    const wsId = cloudWorkspace?.workspaceId;
    if (!firebaseUser || !wsId) return;
    try {
      const latest = await fetchBotRemoteRelayOnce(wsId);
      setRemoteRelayState(latest);
      setRemoteRelayError(null);
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Unable to reach Cloud Relay.';
      setRemoteRelayError(msg);
    }
  }, [firebaseUser, cloudWorkspace?.workspaceId]);

  const handleTogglePcReceiver = useCallback(
    (next: boolean) => {
      if (isPhoneClient) return;
      savePcRemoteReceiverEnabled(next);
      setPcReceiverEnabled(next);
      if (next && firebaseUser && cloudWorkspace?.workspaceId) {
        window.postMessage({ source: 'GD_APP_QUEUE', action: 'REQUEST_LIVE_STATUS' }, '*');
        void publishPcBotRelayStatus({
          workspaceId: cloudWorkspace.workspaceId,
          uid: firebaseUser.uid,
          vl01nStatus: vl01nBotStatusRef.current,
          currentRelay: remoteRelayStateRef.current,
          ackNote: 'PC Receiver Ready',
        });
      }
    },
    [isPhoneClient, firebaseUser, cloudWorkspace?.workspaceId]
  );

  const handleSendRemoteCommand = useCallback(
    async (action: Exclude<BotRemoteAction, ''>, arg = '') => {
      if (!firebaseUser || !cloudWorkspace?.workspaceId) {
        pushToast('warning', 'Cloud Connect Karein', 'Remote control ke liye Cloud Workspace link karein.');
        return;
      }
      const wsId = cloudWorkspace.workspaceId;
      const pingStartMs = Date.now();
      setRemoteCmdSending(true);
      try {
        // Flush unpushed phone changes before telling PC to sync/run VL01N
        if (
          (action === 'SYNC_QUEUE' || action === 'RUN_AUTO') &&
          cloudReadyRef.current &&
          !isCloudWritePaused()
        ) {
          const digest = computeSyncDigest(
            cleanedRef.current,
            archiveRef.current,
            colorCounterRef.current,
            bagWeightRef.current,
            demandMetaRef.current,
            fgStockRef.current,
            opsConfigRef.current,
            {
              skuLedger: liveBotSkuLedgerRef.current,
              reObdDemands: liveBotReObdDemandsRef.current,
              newOrderAlerts: liveBotNewOrderAlertsRef.current,
              dc10SeparateSkus: liveDc10SeparateSkusRef.current,
            }
          );
          if (digest !== lastCloudDigestRef.current) {
            try {
              const counts = await pushWorkspaceStateToCloud(
                firebaseUser,
                wsId,
                {
                  cleanedData: cleanedRef.current,
                  archive: archiveRef.current,
                  demandMeta: demandMetaRef.current,
                  fgStock: fgStockRef.current,
                  opsConfig: opsConfigRef.current,
                  botSyncState: buildBotSyncStateSnapshot(
                    liveBotSkuLedgerRef.current,
                    liveBotReObdDemandsRef.current,
                    liveBotNewOrderAlertsRef.current,
                    liveDc10SeparateSkusRef.current
                  ),
                  colorCounter: colorCounterRef.current,
                  defaultBagWeightKg: bagWeightRef.current,
                },
                shardCountsRef.current.pending,
                shardCountsRef.current.archive,
                { includePendingShards: true, includeActivityLog: false }
              );
              shardCountsRef.current = {
                pending: counts.pendingShardCount,
                archive: counts.archiveShardCount,
              };
              if (!counts.skippedDueToQuota) {
                lastCloudDigestRef.current = digest;
                lastPushedPendingDigestRef.current = computePendingOrdersDigest(cleanedRef.current);
                lastPendingSyncPushAtRef.current = Date.now();
              }
            } catch {
              // Proceed with remote command even if pending flush hits quota/offline
            }
          }
        }

        const sentSeq = await sendRemoteBotCommand({
          workspaceId: wsId,
          uid: firebaseUser.uid,
          userName: firebaseUser.displayName || firebaseUser.email || 'Mobile',
          action,
          arg,
          currentRelay: remoteRelayStateRef.current,
        });
        setRemoteRelayError(null);

        if (action === 'PING_PC') {
          let ackedState: WorkspaceBotRelayState | null = null;
          for (const waitMs of [1200, 1400, 1700]) {
            await new Promise((r) => window.setTimeout(r, waitMs));
            try {
              const fresh = await fetchBotRemoteRelayOnce(wsId);
              if (fresh) {
                setRemoteRelayState(fresh);
                if (
                  fresh.ackCommandSeq >= sentSeq ||
                  (fresh.pcOnlineAtMs > 0 && fresh.pcOnlineAtMs >= pingStartMs - 2000)
                ) {
                  ackedState = fresh;
                  break;
                }
              }
            } catch {
              // Retry on next poll
            }
          }
          if (ackedState) {
            pushToast(
              'success',
              'Office PC Connected!',
              `${ackedState.pcDeviceLabel || 'Office PC'} active · ${ackedState.ackNote || 'Ready'}`
            );
          } else {
            pushToast(
              'warning',
              'PC Response Nahi Aaya',
              `Check karein Office PC par same Email (${firebaseUser.email || ''}) + Join Code (${cloudWorkspace.joinCode}) open ho aur PC Receiver ON ho.`
            );
          }
        } else {
          pushToast('info', 'Remote Command Sent', `Office PC ko "${action}" bhej diya gaya hai.`);
        }
      } catch (err) {
        const msg = err instanceof Error ? err.message : 'Cloud command bhej nahi paye.';
        setRemoteRelayError(msg);
        pushToast('error', 'Remote Command Failed', msg);
      } finally {
        setRemoteCmdSending(false);
      }
    },
    [firebaseUser, cloudWorkspace?.workspaceId, cloudWorkspace?.joinCode, computeSyncDigest, pushToast]
  );

  useEffect(() => {
    const wsId = cloudWorkspace?.workspaceId;
    const uid = firebaseUser?.uid;
    if (!uid || !wsId) {
      setRemoteRelayState(null);
      setRemoteRelayError(null);
      initialRelaySeqCapturedRef.current = false;
      lastHandledRemoteSeqRef.current = 0;
      lastPushedRelaySigRef.current = '';
      return;
    }
    initialRelaySeqCapturedRef.current = false;
    lastHandledRemoteSeqRef.current = 0;
    lastPushedRelaySigRef.current = '';
    setRemoteRelayError(null);

    let cancelled = false;
    void fetchBotRemoteRelayOnce(wsId)
      .then((initialSnap) => {
        if (!cancelled && initialSnap) {
          setRemoteRelayState(initialSnap);
          setRemoteRelayError(null);
        }
      })
      .catch(() => {});

    const executeIncomingRemoteCommand = (st: WorkspaceBotRelayState) => {
      const cmdSeq = st.commandSeq;
      const cmdAction = st.commandAction;
      const cmdArg = st.commandArg || '';
      const sender = st.commandByName || 'Remote';
      let ackNote = `${cmdAction} executed`;

      if (cmdAction === 'PING_PC') {
        window.postMessage({ source: 'GD_APP_QUEUE', action: 'REQUEST_LIVE_STATUS' }, '*');
        ackNote = 'PC Online & SAP Extension Ready';
      } else if (cmdAction === 'SYNC_QUEUE') {
        const target = parseBotTargetArg(cmdArg);
        const trucks = pushFreshQueueRef.current(true, target);
        ackNote =
          trucks > 0
            ? target
              ? `Synced ${target.label} (${trucks} truck)`
              : `Queue synced (${trucks} truck)`
            : 'No pending truck in queue';
        relayPushToastRef.current('info', `Remote Sync (${sender})`, ackNote);
      } else if (cmdAction === 'RUN_AUTO') {
        const target = parseBotTargetArg(cmdArg);
        const trucks = pushFreshQueueRef.current(true, target);
        if (trucks > 0) {
          window.setTimeout(() => {
            handleRunVl01nBotRef.current(cmdArg !== 'background');
          }, 220);
          ackNote = target
            ? `VL01N Auto-Run started: ${target.label}`
            : `VL01N Auto-Run started (${trucks} truck)`;
          relayPushToastRef.current('success', `Phone Triggered Bot (${sender})`, ackNote);
        } else {
          handleRunVl01nBotRef.current(cmdArg !== 'background');
          ackNote = 'Auto-Run signal sent to SAP tab';
        }
      } else if (cmdAction === 'STOP_AUTO') {
        handleStopVl01nBotRef.current();
        ackNote = 'VL01N Bot Stopped by remote';
        relayPushToastRef.current('warning', `Remote Stop (${sender})`, ackNote);
      } else if (cmdAction === 'STEP_PREV') {
        window.postMessage({ source: 'GD_APP_QUEUE', action: 'REMOTE_STEP_ORDER', delta: -1 }, '*');
        ackNote = 'Stepped to previous order';
      } else if (cmdAction === 'STEP_NEXT') {
        window.postMessage({ source: 'GD_APP_QUEUE', action: 'REMOTE_STEP_ORDER', delta: 1 }, '*');
        ackNote = 'Stepped to next order';
      } else if (cmdAction === 'STEP_ACTION') {
        window.postMessage(
          { source: 'GD_APP_QUEUE', action: 'REMOTE_STEP_ACTION', stepAction: cmdArg || 'go' },
          '*'
        );
        if (cmdArg === 'SKIP_CURRENT') {
          const curDid = String(
            vl01nBotStatusRef.current?.demandId || remoteRelayStateRef.current?.demandId || ''
          ).trim();
          const curSo = String(
            vl01nBotStatusRef.current?.salesOrder || remoteRelayStateRef.current?.salesOrder || ''
          ).trim();
          if (curDid && curSo) {
            setDemandMeta((prev) => {
              const key =
                Object.keys(prev).find((k) => k.trim().toUpperCase() === curDid.toUpperCase()) ||
                curDid;
              const existing = prev[key] || {
                driverName: '',
                driverMobile: '',
                transporterName: '',
                lrChallanNo: '',
                truckCapacityMt: 0,
              };
              const nextSkips = { ...(existing.botSkippedSos || {}) };
              nextSkips[curSo.toUpperCase()] = {
                reason: 'Skipped from Remote',
                at: new Date().toISOString(),
              };
              return { ...prev, [key]: { ...existing, botSkippedSos: nextSkips } };
            });
          }
        }
        ackNote = `SAP step: ${cmdArg || 'go'}`;
      } else if (cmdAction === 'SET_SPEED') {
        window.postMessage(
          { source: 'GD_APP_QUEUE', action: 'REMOTE_SET_SPEED', profile: cmdArg || 'normal' },
          '*'
        );
        ackNote = `Bot speed: ${cmdArg || 'normal'}`;
      } else if (cmdAction === 'OPEN_SAP_APP') {
        window.postMessage(
          { source: 'GD_APP_QUEUE', action: 'REMOTE_OPEN_SAP_APP', target: cmdArg || 'vl01n' },
          '*'
        );
        ackNote = `Opening SAP ${cmdArg || 'vl01n'}`;
      }

      window.setTimeout(() => {
        void publishPcBotRelayStatus({
          workspaceId: wsId,
          uid,
          vl01nStatus: vl01nBotStatusRef.current,
          currentRelay: remoteRelayStateRef.current,
          ackCommandSeq: cmdSeq,
          ackNote,
        });
      }, 280);
    };

    const handleIncomingRelayDoc = (st: WorkspaceBotRelayState | null) => {
      setRemoteRelayState(st);
      setRemoteRelayError(null);
      if (!initialRelaySeqCapturedRef.current) {
        initialRelaySeqCapturedRef.current = true;
        if (!st) {
          lastHandledRemoteSeqRef.current = 0;
          return;
        }
        const isUnackedFreshCommand =
          pcReceiverEnabled &&
          !isPhoneClient &&
          st.commandAction &&
          st.commandSeq > st.ackCommandSeq &&
          st.commandAtMs > 0 &&
          Date.now() - st.commandAtMs <= 90_000;
        lastHandledRemoteSeqRef.current = st.commandSeq;
        if (isUnackedFreshCommand) {
          executeIncomingRemoteCommand(st);
        }
        return;
      }
      if (!st || !pcReceiverEnabled || isPhoneClient) return;
      if (st.commandSeq <= lastHandledRemoteSeqRef.current || !st.commandAction) return;
      lastHandledRemoteSeqRef.current = st.commandSeq;
      if (st.commandAtMs > 0 && Date.now() - st.commandAtMs > 180_000) {
        return;
      }
      executeIncomingRemoteCommand(st);
    };

    // On Phone/APK: avoid onSnapshot on botRelay so Android WebView never triggers Firestore 13.4.0 Watch ca9/b815 crashes.
    // Desktop PC keeps onSnapshot for <300ms command reaction + periodic REST backup poll.
    const unsub = !isPhoneClient
      ? subscribeToBotRemoteRelay(
          wsId,
          handleIncomingRelayDoc,
          (err) => {
            if (isFirestoreInternalAssertionError(err)) return;
            const msg = err instanceof Error ? err.message : 'Cloud Relay listener offline';
            setRemoteRelayError(msg);
          }
        )
      : () => {};

    let heartbeatId: number | null = null;
    let pcRestBackupId: number | null = null;
    const onPcVisibility = () => {
      if (
        document.visibilityState === 'visible' &&
        pcReceiverEnabled &&
        !isPhoneClient &&
        !isCloudWritePaused()
      ) {
        void fetchBotRemoteRelayOnce(wsId)
          .then((fresh) => {
            if (!cancelled && fresh) handleIncomingRelayDoc(fresh);
          })
          .catch(() => {});
        const lastOnline = remoteRelayStateRef.current?.pcOnlineAtMs || 0;
        if (Date.now() - lastOnline > 90_000) {
          window.postMessage({ source: 'GD_APP_QUEUE', action: 'REQUEST_LIVE_STATUS' }, '*');
          void publishPcBotRelayStatus({
            workspaceId: wsId,
            uid,
            vl01nStatus: vl01nBotStatusRef.current,
            currentRelay: remoteRelayStateRef.current,
            ackNote: 'PC Connected & Ready',
          });
        }
      }
    };

    if (pcReceiverEnabled && !isPhoneClient) {
      window.postMessage({ source: 'GD_APP_QUEUE', action: 'REQUEST_LIVE_STATUS' }, '*');
      window.setTimeout(() => {
        if (cancelled) return;
        if (!remoteRelayStateRef.current || Date.now() - (remoteRelayStateRef.current.pcOnlineAtMs || 0) > 60_000) {
          void publishPcBotRelayStatus({
            workspaceId: wsId,
            uid,
            vl01nStatus: vl01nBotStatusRef.current,
            currentRelay: remoteRelayStateRef.current,
            ackNote: 'PC Connected & Ready',
          });
        }
      }, 900);

      pcRestBackupId = window.setInterval(() => {
        if (document.visibilityState === 'visible') {
          void fetchBotRemoteRelayOnce(wsId)
            .then((fresh) => {
              if (!cancelled && fresh) handleIncomingRelayDoc(fresh);
            })
            .catch(() => {});
        }
      }, 45_000);

      heartbeatId = window.setInterval(() => {
        if (
          document.visibilityState === 'visible' &&
          !isCloudWritePaused()
        ) {
          const lastOnline = remoteRelayStateRef.current?.pcOnlineAtMs || 0;
          if (Date.now() - lastOnline >= 170_000) {
            void publishPcBotRelayStatus({
              workspaceId: wsId,
              uid,
              vl01nStatus: vl01nBotStatusRef.current,
              currentRelay: remoteRelayStateRef.current,
            });
          }
        }
      }, 180_000);
      document.addEventListener('visibilitychange', onPcVisibility);
    }

    return () => {
      cancelled = true;
      unsub();
      if (pcRestBackupId !== null) window.clearInterval(pcRestBackupId);
      if (heartbeatId !== null) window.clearInterval(heartbeatId);
      document.removeEventListener('visibilitychange', onPcVisibility);
    };
  }, [firebaseUser?.uid, cloudWorkspace?.workspaceId, pcReceiverEnabled, isPhoneClient]);

  // Live REST polling ONLY while Remote Bot Control modal is open on Phone/APK (zero WebView Watch bugs)
  useEffect(() => {
    const wsId = cloudWorkspace?.workspaceId;
    if (!showRemoteBotModal || !isPhoneClient || !firebaseUser?.uid || !wsId) return;
    let cancelled = false;
    const pollNow = () => {
      void fetchBotRemoteRelayOnce(wsId)
        .then((fresh) => {
          if (!cancelled) {
            setRemoteRelayState(fresh);
            setRemoteRelayError(null);
          }
        })
        .catch(() => {});
    };
    const id = window.setInterval(pollNow, 4000);
    return () => {
      cancelled = true;
      window.clearInterval(id);
    };
  }, [showRemoteBotModal, isPhoneClient, firebaseUser?.uid, cloudWorkspace?.workspaceId]);

  useEffect(() => {
    const wsId = cloudWorkspace?.workspaceId;
    if (!firebaseUser || !wsId || !pcReceiverEnabled || isPhoneClient) return;
    if (!vl01nBotStatus) return;

    const formatted = formatVl01nStatusForRelay(vl01nBotStatus);
    const sig = JSON.stringify(formatted);
    if (sig === lastPushedRelaySigRef.current) return;

    if (relayStatusTimerRef.current) clearTimeout(relayStatusTimerRef.current);
    const delayMs = formatted.botRunning ? 1400 : 450;
    relayStatusTimerRef.current = setTimeout(() => {
      relayStatusTimerRef.current = null;
      lastPushedRelaySigRef.current = sig;
      void publishPcBotRelayStatus({
        workspaceId: wsId,
        uid: firebaseUser.uid,
        vl01nStatus: vl01nBotStatusRef.current,
        currentRelay: remoteRelayStateRef.current,
      });
    }, delayMs);

    return () => {
      if (relayStatusTimerRef.current) {
        clearTimeout(relayStatusTimerRef.current);
        relayStatusTimerRef.current = null;
      }
    };
  }, [firebaseUser, cloudWorkspace?.workspaceId, pcReceiverEnabled, isPhoneClient, vl01nBotStatus]);

  // Sync PC VL01N extension skippedOrders into demandMeta.botSkippedSos so Phone/Web sees skipped SOs live
  useEffect(() => {
    if (isPhoneClient) return;
    const extSkips = vl01nBotStatus?.skippedOrders || [];
    if (extSkips.length === 0) return;

    setDemandMeta((prev) => {
      let changed = false;
      const next = { ...prev };
      for (const sk of extSkips) {
        const did = String(sk.demandId || '').trim();
        const so = String(sk.salesOrder || '').trim().toUpperCase();
        if (!did || !so) continue;
        // Do not mark skipped if already punched in archive
        const alreadyPunched = archive.some(
          (r) =>
            String(r.demandId || '').trim().toUpperCase() === did.toUpperCase() &&
            String(r.salesOrder || '').trim().toUpperCase() === so &&
            (Boolean(String(r.sapObdNo || '').trim()) || /SAP\s*PUNCHED|BILLED/i.test(r.status || ''))
        );
        if (alreadyPunched) continue;

        const key =
          Object.keys(next).find((k) => k.trim().toUpperCase() === did.toUpperCase()) || did;
        const curMeta = next[key] || {
          driverName: '',
          driverMobile: '',
          transporterName: '',
          lrChallanNo: '',
          truckCapacityMt: 0,
        };
        const curSkips = curMeta.botSkippedSos || {};
        const reason = String(sk.reason || 'Skipped by SAP Bot').trim().slice(0, 100);
        if (curSkips[so]?.reason === reason) continue;
        changed = true;
        next[key] = {
          ...curMeta,
          botSkippedSos: {
            ...curSkips,
            [so]: {
              reason,
              at: sk.at ? new Date(sk.at).toISOString() : new Date().toISOString(),
            },
          },
        };
      }
      return changed ? next : prev;
    });
  }, [isPhoneClient, vl01nBotStatus?.skippedOrders, archive]);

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
      opsConfig,
      {
        skuLedger: liveBotSkuLedger,
        reObdDemands: liveBotReObdDemands,
        newOrderAlerts: liveBotNewOrderAlerts,
        dc10SeparateSkus: liveDc10SeparateSkus,
      }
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
      opsConfig,
      {
        skuLedger: liveBotSkuLedger,
        reObdDemands: liveBotReObdDemands,
        newOrderAlerts: liveBotNewOrderAlerts,
        dc10SeparateSkus: liveDc10SeparateSkus,
      }
    );
    const botDigest = JSON.stringify({
      l: Object.keys(liveBotSkuLedger).length,
      t: Object.values(liveBotSkuLedger).reduce((mx, e) => Math.max(mx, Number(e?.updatedAt || 0)), 0),
      r: Object.keys(liveBotReObdDemands).sort(),
      a: Object.keys(liveBotNewOrderAlerts).sort(),
      d: liveDc10SeparateSkus,
    });
    const botChanged = botDigest !== lastPushedBotDigestRef.current;
    const coreChanged = coreDigest !== lastPushedCoreDigestRef.current;
    const pendingChanged = pendingDigest !== lastPushedPendingDigestRef.current;
    const pendingInCooldown =
      !isFullLiveMode &&
      !coreChanged &&
      !botChanged &&
      pendingChanged &&
      cleanedData.length > 0 &&
      lastPendingSyncPushAtRef.current > 0 &&
      Date.now() - lastPendingSyncPushAtRef.current < 90_000;
    const debounceMs = botChanged
      ? 2_500
      : isFullLiveMode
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
          botSyncState: buildBotSyncStateSnapshot(
            liveBotSkuLedger,
            liveBotReObdDemands,
            liveBotNewOrderAlerts,
            liveDc10SeparateSkus
          ),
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
            lastPushedBotDigestRef.current = botDigest;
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
    liveBotSkuLedger,
    liveBotReObdDemands,
    liveBotNewOrderAlerts,
    liveDc10SeparateSkus,
    colorCounter,
    defaultBagWeightKg,
    computeSyncDigest,
    buildBotSyncStateSnapshot,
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
          botSyncState: buildBotSyncStateSnapshot(
            liveBotSkuLedger,
            liveBotReObdDemands,
            liveBotNewOrderAlerts,
            liveDc10SeparateSkus
          ),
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
      await resumeFirestoreNetwork(true);
      const joined = await joinWorkspaceByCode(firebaseUser, code);
      cloudReadyRef.current = false;
      lastCloudDigestRef.current = '';
      shardCountsRef.current = { pending: 0, archive: 0 };
      setUserProfile((prev) =>
        prev ? { ...prev, activeWorkspaceId: joined.workspaceId } : prev
      );
      setCloudWorkspace(joined);

      // Immediately pull workspace data & bot relay state so re-joining or switching code on Phone APK hydrates cleanly
      try {
        const [pulled, relaySnap] = await Promise.all([
          pullWorkspaceStateFromCloud(joined.workspaceId),
          fetchBotRemoteRelayOnce(joined.workspaceId).catch(() => null),
        ]);
        applyCloudWorkspaceInfo(pulled.workspace, pulled.meta);
        applyCloudWorkspaceData(pulled.data);
        setRemoteRelayState(relaySnap);
        setRemoteRelayError(null);
      } catch {
        // Live subscription will retry hydration in background
      }

      pushToast(
        'success',
        'Joined Team Workspace',
        `Connected to "${joined.name}" (${joined.joinCode}). Live dispatch data is synced now.`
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
      if (!canonicalKey) return;

      // Capture permanent identity of any variant that was SHORT (minus) at creation time,
      // so even after OBD clears the active minus balance, the demand retains which variants were short.
      const effectiveFgNow = buildEffectiveFgStock(
        fgStockRef.current,
        opsConfigRef.current.productionReceipts
      );
      const createdShortVariants =
        seededRecords && seededRecords.length > 0 && effectiveFgNow.length > 0
          ? computeCreatedShortVariantsSnapshot({
              records: seededRecords,
              fgStock: effectiveFgNow,
              archive: archiveRef.current,
              excludeDemandId: demandId,
              fgDeductionMode,
              fgBaselineAt: opsConfigRef.current.fgBaselineAt,
            })
          : [];

      const hit = cleanVehNoSpace
        ? opsConfigRef.current.vehicleDirectory.find(
            (v) => v.vehicleNo.trim().toUpperCase().replace(/\s+/g, '') === cleanVehNoSpace
          )
        : undefined;

      if (!hit && createdShortVariants.length === 0) return;

      let computedMt = hit?.defaultCapacityMt || 0;
      let totalBags = 0;
      if (seededRecords && seededRecords.length > 0) {
        let kg = 0;
        for (const r of seededRecords) {
          const q = Math.max(0, Number(r.qty) || 0);
          totalBags += q;
          kg += q * parseUnitWeightKg(r.productDescription, defaultBagWeightKg || 50).kg;
        }
        if (kg > 0) computedMt = kg / 1000;
      }

      const freightAmount =
        hit && hit.freightRate > 0
          ? hit.freightMode === 'PER_MT'
            ? Math.round(hit.freightRate * computedMt)
            : hit.freightMode === 'PER_BAG'
            ? Math.round(hit.freightRate * (totalBags > 0 ? totalBags : 20 * computedMt))
            : hit.freightRate
          : 0;

      setDemandMeta((prev) => {
        const existing = getDemandMetaEntry(prev, canonicalKey);
        if (existing) {
          if (
            createdShortVariants.length === 0 ||
            (existing.createdShortVariants && existing.createdShortVariants.length > 0)
          ) {
            return prev;
          }
          const next = {
            ...prev,
            [canonicalKey]: {
              ...existing,
              createdShortVariants,
            },
          };
          demandMetaRef.current = next;
          return next;
        }
        const next: Record<string, DemandLogisticsMeta> = {
          ...prev,
          [canonicalKey]: {
            driverName: hit?.driverName || '',
            driverMobile: hit?.driverMobile || '',
            transporterName: hit?.transporterName || '',
            lrChallanNo: '',
            truckCapacityMt: hit?.defaultCapacityMt || 0,
            maxBags: hit?.maxBags || 0,
            ...(hit
              ? {
                  freightMode: hit.freightMode || 'FIXED',
                  freightRate: hit.freightRate || 0,
                  freightAmount,
                }
              : {}),
            ...(createdShortVariants.length > 0 ? { createdShortVariants } : {}),
          },
        };
        demandMetaRef.current = next;
        return next;
      });
    },
    [defaultBagWeightKg, fgDeductionMode]
  );

  // Preserve creation-time shortage identity right before OBD is punched for any demand
  // that didn't already have createdShortVariants saved (e.g., older demands or edited shortages).
  const captureShortageIdentityBeforeObd = useCallback(
    (demandIds: string[], archiveBeforeObd: ArchiveRecord[]) => {
      const idSet = new Set(demandIds.map((id) => id.trim().toUpperCase()).filter(Boolean));
      if (idSet.size === 0) return;
      const effectiveFgNow = buildEffectiveFgStock(
        fgStockRef.current,
        opsConfigRef.current.productionReceipts
      );
      if (effectiveFgNow.length === 0) return;

      const captured = new Map<string, ReturnType<typeof computeCreatedShortVariantsSnapshot>>();
      idSet.forEach((idUp) => {
        const existing = getDemandMetaEntry(demandMetaRef.current, idUp);
        if (existing?.createdShortVariants && existing.createdShortVariants.length > 0) return;
        const lines = archiveBeforeObd.filter(
          (r) => r.demandId.trim().toUpperCase() === idUp
        );
        if (lines.length === 0) return;
        const alreadyPunched = lines.some(
          (r) =>
            Boolean((r.sapObdNo || '').trim()) ||
            (r.status || '').trim().toUpperCase().includes('PUNCHED')
        );
        if (alreadyPunched) return;
        const snaps = computeCreatedShortVariantsSnapshot({
          records: lines,
          fgStock: effectiveFgNow,
          archive: archiveBeforeObd,
          excludeDemandId: idUp,
          fgDeductionMode,
          fgBaselineAt: opsConfigRef.current.fgBaselineAt,
        });
        if (snaps.length > 0) {
          captured.set(idUp, snaps);
        }
      });

      if (captured.size === 0) return;
      setDemandMeta((prev) => {
        const next = { ...prev };
        let changed = false;
        captured.forEach((snaps, idUp) => {
          const canonicalKey = normalizeDemandMetaKey(idUp) || idUp;
          const existing = getDemandMetaEntry(next, canonicalKey);
          if (existing?.createdShortVariants && existing.createdShortVariants.length > 0) return;
          next[canonicalKey] = {
            driverName: existing?.driverName || '',
            driverMobile: existing?.driverMobile || '',
            transporterName: existing?.transporterName || '',
            lrChallanNo: existing?.lrChallanNo || '',
            truckCapacityMt: existing?.truckCapacityMt || 0,
            ...(existing || {}),
            createdShortVariants: snaps,
          };
          changed = true;
        });
        if (!changed) return prev;
        demandMetaRef.current = next;
        return next;
      });
    },
    [fgDeductionMode]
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

  // Carry-Forward Queue list for Quick Input Priority Banner (O(A) single-pass lookup)
  const yesterdayCarryForwardItems = useMemo(() => {
    const todayIso = localDateIso();
    const summaries = getDistinctDemandSummaries(archive);
    const recordsByDemand = new Map<string, ArchiveRecord[]>();
    for (const r of archive) {
      const arr = recordsByDemand.get(r.demandId);
      if (arr) arr.push(r);
      else recordsByDemand.set(r.demandId, [r]);
    }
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
      const lines = recordsByDemand.get(s.demandId) || [];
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
  const handleCopyOsShiftBrief = useCallback(() => {
    const timeStr = new Date().toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' });
    const lines = [
      `*${appBrandTitle || 'Gaadi Dispatch'} — Shift Brief (${timeStr})*`,
      `• Demands: ${distinctDemandCount} | Pending SAP: ${cleanedData.length} | Dispatched Archive: ${archive.length}`,
      `• Audit Alerts: ${dailyAuditIssues.length} | Desk: ${deskMode.toUpperCase()}`,
    ];
    if (osShiftNotes.length > 0) {
      lines.push(`• Latest Note [${osShiftNotes[0].tag}]: ${osShiftNotes[0].text}`);
    }
    const brief = lines.join('\n');
    pushOsClipboardEntry(brief);
    if (typeof navigator !== 'undefined' && navigator.clipboard?.writeText) {
      void navigator.clipboard.writeText(brief).catch(() => {});
    }
  }, [
    appBrandTitle,
    distinctDemandCount,
    cleanedData.length,
    archive.length,
    dailyAuditIssues.length,
    deskMode,
    osShiftNotes,
    pushOsClipboardEntry,
  ]);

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
    setPreDemandOverrides({});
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
        const emptyDigest = computeSyncDigest([], [], 0, 50, {}, [], emptyOps, {
          skuLedger: {},
          reObdDemands: {},
          newOrderAlerts: {},
          dc10SeparateSkus: liveDc10SeparateSkusRef.current,
        });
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
          localStorage.removeItem(STORAGE_KEYS.lastSapReco);
          localStorage.removeItem(SKU_LEDGER_MIRROR_KEY);
          localStorage.removeItem(REOBD_DEMANDS_MIRROR_KEY);
          localStorage.removeItem(NEW_ORDER_ALERTS_MIRROR_KEY);
        } catch {
          // Ignore storage removal errors
        }
        void idbDeleteKey('backups_v1');
        void idbDeleteKey('last_sap_reco_v1');
        void idbDeleteKey('cleaned_v1');
        void idbDeleteKey('archive_v1');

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
        persistFgDeductionMode('UNPUNCHED');
        persistFgBaselineAt('');
        opsConfigRef.current = emptyOps;
        setOpsConfig(emptyOps);
        liveBotSkuLedgerRef.current = {};
        setLiveBotSkuLedger({});
        liveBotReObdDemandsRef.current = {};
        setLiveBotReObdDemands({});
        liveBotNewOrderAlertsRef.current = {};
        setLiveBotNewOrderAlerts({});
        setPendingDiff(null);
        setFgDiff(null);
        setLastSapRecoSnapshot(null);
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
        setPreDemandOverrides({});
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

  // SAFE DATE / BACKUP WORKSPACE HELPERS (Preserve Today & Historical Backdates)
  const resolvePrimaryArchiveDateIso = useCallback((records: ArchiveRecord[]): string => {
    const counts = new Map<string, number>();
    for (const r of records) {
      const iso = normalizeDateIso(r.dateTime);
      if (!iso) continue;
      counts.set(iso, (counts.get(iso) || 0) + 1);
    }
    let bestIso = '';
    let bestCount = -1;
    counts.forEach((cnt, iso) => {
      if (cnt > bestCount || (cnt === bestCount && iso > bestIso)) {
        bestIso = iso;
        bestCount = cnt;
      }
    });
    return bestIso;
  }, []);

  const upsertAutoBackupSnapshot = useCallback(
    (recordsToSave: ArchiveRecord[], explicitDateIso?: string): ArchiveBackupSnapshot | null => {
      if (!Array.isArray(recordsToSave) || recordsToSave.length === 0) return null;
      const dateIso =
        normalizeDateIso(explicitDateIso) || resolvePrimaryArchiveDateIso(recordsToSave) || localDateIso();
      const snapId = `autosafe_${dateIso}`;
      const snap: ArchiveBackupSnapshot = {
        id: snapId,
        name: `AutoSafe_${dateIso}`,
        createdAt: new Date().toISOString(),
        recordCount: recordsToSave.length,
        demandCount: getDistinctDemandSummaries(recordsToSave).length,
        records: recordsToSave,
      };
      const prevList = backupsRef.current;
      const nextList = [snap, ...prevList.filter((b) => b.id !== snapId)].slice(0, 30);
      backupsRef.current = nextList;
      setBackups(nextList);
      return snap;
    },
    [resolvePrimaryArchiveDateIso]
  );

  const ensureArchiveContainsBackupDemands = useCallback(
    (workingArchive: ArchiveRecord[], targetDemandIds: string[]): ArchiveRecord[] => {
      const wantSet = new Set(
        targetDemandIds.map((id) => id.trim().toUpperCase()).filter(Boolean)
      );
      if (wantSet.size === 0) return workingArchive;
      const presentSet = new Set(
        workingArchive.map((r) => (r.demandId || '').trim().toUpperCase()).filter(Boolean)
      );
      const missingIds = Array.from(wantSet).filter((id) => !presentSet.has(id));
      if (missingIds.length === 0) return workingArchive;

      const missingSet = new Set(missingIds);
      const pulledRows: ArchiveRecord[] = [];
      const foundIds = new Set<string>();
      for (const bkp of backupsRef.current) {
        if (!bkp || !Array.isArray(bkp.records)) continue;
        const perDemand = new Map<string, ArchiveRecord[]>();
        for (const rec of bkp.records) {
          const didUp = (rec.demandId || '').trim().toUpperCase();
          if (!didUp || !missingSet.has(didUp) || foundIds.has(didUp)) continue;
          const arr = perDemand.get(didUp);
          if (arr) arr.push(rec);
          else perDemand.set(didUp, [rec]);
        }
        perDemand.forEach((recs, didUp) => {
          foundIds.add(didUp);
          pulledRows.push(...recs);
        });
        if (foundIds.size === missingSet.size) break;
      }
      if (pulledRows.length === 0) return workingArchive;
      return [...workingArchive, ...pulledRows];
    },
    []
  );

  const syncUpdatedDemandsIntoBackups = useCallback(
    (nextArchiveSource: ArchiveRecord[], touchedDemandIds: string[]): boolean => {
      const touchedSet = new Set(
        touchedDemandIds.map((id) => id.trim().toUpperCase()).filter(Boolean)
      );
      if (touchedSet.size === 0 || backupsRef.current.length === 0) return false;
      const latestByDemandId = new Map<string, ArchiveRecord[]>();
      for (const rec of nextArchiveSource) {
        const didUp = (rec.demandId || '').trim().toUpperCase();
        if (!didUp || !touchedSet.has(didUp)) continue;
        const arr = latestByDemandId.get(didUp);
        if (arr) arr.push(rec);
        else latestByDemandId.set(didUp, [rec]);
      }
      let anySnapshotChanged = false;
      const nextBackups = backupsRef.current.map((bkp) => {
        const hasAnyTouched = bkp.records.some((r) =>
          touchedSet.has((r.demandId || '').trim().toUpperCase())
        );
        if (!hasAnyTouched) return bkp;
        anySnapshotChanged = true;
        const replaced: ArchiveRecord[] = [];
        const insertedDemands = new Set<string>();
        for (const rec of bkp.records) {
          const didUp = (rec.demandId || '').trim().toUpperCase();
          if (!touchedSet.has(didUp)) {
            replaced.push(rec);
            continue;
          }
          if (!insertedDemands.has(didUp)) {
            insertedDemands.add(didUp);
            const updatedRecs = latestByDemandId.get(didUp);
            if (updatedRecs && updatedRecs.length > 0) {
              replaced.push(...updatedRecs);
            }
          }
        }
        return {
          ...bkp,
          recordCount: replaced.length,
          demandCount: getDistinctDemandSummaries(replaced).length,
          records: replaced,
        };
      });
      if (anySnapshotChanged) {
        backupsRef.current = nextBackups;
        setBackups(nextBackups);
      }
      return anySnapshotChanged;
    },
    []
  );

  const handleActivateWorkspaceDate = useCallback(
    (
      targetDateIso: string,
      recordsToLoad: ArchiveRecord[],
      opts?: { label?: string; nextTab?: SheetTabId }
    ) => {
      const todayIso = localDateIso();
      const curRecords = archiveRef.current;
      if (curRecords.length > 0) {
        upsertAutoBackupSnapshot(curRecords);
      }
      const normRes = normalizeArchiveRecords(recordsToLoad, colorCounterRef.current);
      const nextArch = normRes.normalized;
      archiveRef.current = nextArch;
      setArchive(nextArch);
      if (normRes.nextColorCounter > colorCounterRef.current) {
        colorCounterRef.current = normRes.nextColorCounter;
        setColorCounter(normRes.nextColorCounter);
      }
      const cleanIso = normalizeDateIso(targetDateIso) || resolvePrimaryArchiveDateIso(nextArch) || todayIso;
      setQuickDemandDate(cleanIso === todayIso ? '' : cleanIso);
      const summaries = getDistinctDemandSummaries(nextArch);
      if (summaries.length > 0) {
        const rawMat = buildDemandMatrixFromArchiveIds(nextArch, [
          summaries[summaries.length - 1].demandId,
        ]);
        const enriched = rawMat
          ? enrichMatrixOrderMetadata(rawMat, cleanedRef.current, nextArch)
          : null;
        setCurrentMatrix(enriched);
        setBaselineMatrix(enriched);
      } else {
        setCurrentMatrix(null);
        setBaselineMatrix(null);
      }
      setInspectBackupId(null);
      setEphemeralPeekBackup(null);
      setUndoStack([]);
      setHasUnsavedEdits(false);
      if (opts?.nextTab) setActiveTab(opts.nextTab);
      pushToast(
        'success',
        `${cleanIso === todayIso ? 'Today' : formatDisplayDate(cleanIso)} Workspace Loaded`,
        `${summaries.length} demand(s) edit & plan mode me ready hain${
          curRecords.length > 0 ? ' — pichla workspace Auto-Safe save hai (Wapas Today button upar hai).' : '.'
        }`
      );
    },
    [upsertAutoBackupSnapshot, resolvePrimaryArchiveDateIso, pushToast]
  );

  const handleLoadDateIntoWorkspace = useCallback(
    (targetDateIso: string, overrideRecords?: ArchiveRecord[], label?: string) => {
      const cleanIso = normalizeDateIso(targetDateIso) || localDateIso();
      if (overrideRecords && overrideRecords.length > 0) {
        const filtered = overrideRecords.filter(
          (r) => (normalizeDateIso(r.dateTime) || cleanIso) === cleanIso
        );
        handleActivateWorkspaceDate(cleanIso, filtered.length > 0 ? filtered : overrideRecords, {
          label,
        });
        return;
      }
      const seenDemands = new Set<string>();
      const collected: ArchiveRecord[] = [];
      const addFromList = (list: ArchiveRecord[]) => {
        const perDem = new Map<string, ArchiveRecord[]>();
        for (const r of list) {
          if (normalizeDateIso(r.dateTime) !== cleanIso) continue;
          const did = (r.demandId || '').trim().toUpperCase();
          if (!did || seenDemands.has(did)) continue;
          const arr = perDem.get(did);
          if (arr) arr.push(r);
          else perDem.set(did, [r]);
        }
        perDem.forEach((recs, did) => {
          seenDemands.add(did);
          collected.push(...recs);
        });
      };
      addFromList(archiveRef.current);
      for (const bkp of backupsRef.current) {
        addFromList(bkp.records);
      }
      handleActivateWorkspaceDate(cleanIso, collected, { label });
    },
    [handleActivateWorkspaceDate]
  );

  const handleSwitchBackToToday = useCallback(() => {
    const todayIso = localDateIso();
    const curRecords = archiveRef.current;
    if (curRecords.length > 0) {
      upsertAutoBackupSnapshot(curRecords);
    }
    const todayAuto = backupsRef.current.find((b) => b.id === `autosafe_${todayIso}`);
    let todayRecords: ArchiveRecord[] = [];
    if (todayAuto && todayAuto.records.length > 0) {
      todayRecords = todayAuto.records;
    } else {
      const seen = new Set<string>();
      const collectToday = (list: ArchiveRecord[]) => {
        const perDem = new Map<string, ArchiveRecord[]>();
        for (const r of list) {
          const rIso = normalizeDateIso(r.dateTime);
          if (rIso && rIso !== todayIso) continue;
          const did = (r.demandId || '').trim().toUpperCase();
          if (!did || seen.has(did)) continue;
          const arr = perDem.get(did);
          if (arr) arr.push(r);
          else perDem.set(did, [r]);
        }
        perDem.forEach((recs, did) => {
          seen.add(did);
          todayRecords.push(...recs);
        });
      };
      collectToday(archiveRef.current);
      for (const bkp of backupsRef.current) {
        collectToday(bkp.records);
      }
    }
    archiveRef.current = todayRecords;
    setArchive(todayRecords);
    setQuickDemandDate('');
    const summaries = getDistinctDemandSummaries(todayRecords);
    if (summaries.length > 0) {
      const rawMat = buildDemandMatrixFromArchiveIds(todayRecords, [
        summaries[summaries.length - 1].demandId,
      ]);
      const enriched = rawMat
        ? enrichMatrixOrderMetadata(rawMat, cleanedRef.current, todayRecords)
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
      'Wapas Today Live Planning Par',
      `Today ke ${summaries.length} demand(s) wapas load ho gaye — backdate changes bhi Auto-Safe hain.`
    );
  }, [upsertAutoBackupSnapshot, pushToast]);

  const handleMergeTodayAndLoadedBackup = useCallback(() => {
    const todayIso = localDateIso();
    const todayAuto = backupsRef.current.find((b) => b.id === `autosafe_${todayIso}`);
    if (!todayAuto || todayAuto.records.length === 0) {
      setQuickDemandDate('');
      return;
    }
    const curRecords = archiveRef.current;
    if (curRecords.length > 0) {
      upsertAutoBackupSnapshot(curRecords);
    }
    const seenIds = new Set<string>(todayAuto.records.map((r) => r.demandId.trim().toUpperCase()));
    const extraFromLoaded: ArchiveRecord[] = [];
    for (const r of curRecords) {
      const did = (r.demandId || '').trim().toUpperCase();
      if (!did || seenIds.has(did)) continue;
      extraFromLoaded.push(r);
    }
    const combined = [...todayAuto.records, ...extraFromLoaded];
    archiveRef.current = combined;
    setArchive(combined);
    setQuickDemandDate('');
    const summaries = getDistinctDemandSummaries(combined);
    pushToast(
      'success',
      'Today + Loaded Date Merged Safely',
      `Combined Archive mein ab kul ${summaries.length} demands (Today + Backdate) ek saath active hain.`
    );
  }, [upsertAutoBackupSnapshot, pushToast]);

  // 1. GENERATE DEMAND IN EXACT TYPED SEQUENCE
  const handleGenerateDemand = (overrideParams?: {
    vehicleNo?: string;
    rawParties?: string;
    routeFilter?: string;
    planMode?: QuickPlanMode;
    posCode?: string;
    preDemandOverrides?: Record<string, PreDemandLineOverride>;
    quickFreightMode?: '' | 'FIXED' | 'PER_BAG' | 'PER_MT';
    quickFreightRate?: string;
    quickDriverContact?: string;
    afterCreateAction?: 'open_demand' | 'stay_draft';
  }) => {
    const activeVeh = overrideParams?.vehicleNo ?? vehicleNo;
    const activeRawParties = overrideParams?.rawParties ?? rawParties;
    const activeRouteFilter = overrideParams?.routeFilter ?? routeFilter;
    const activePlanMode = overrideParams?.planMode ?? planMode;
    const activePosCode = overrideParams?.posCode ?? quickPosCode;
    const activeOverrides = overrideParams?.preDemandOverrides ?? preDemandOverrides;
    const activeFreightModeInput = overrideParams?.quickFreightMode ?? quickFreightMode;
    const activeFreightRateInput = overrideParams?.quickFreightRate ?? quickFreightRate;
    const activeDriverContactInput = overrideParams?.quickDriverContact ?? quickDriverContact;

    const cleanVeh = activeVeh.trim().toUpperCase();
    const effectiveInput = activeRawParties.trim() || activePosCode.trim();
    if (!cleanVeh || !effectiveInput) {
      pushToast(
        'warning',
        'Missing Input',
        'Please enter Gaadi Number and Parties (Agency No, DR Code, Sales Order, or POS Code).'
      );
      return;
    }

    const enteredQuickRate = Math.max(0, Number(activeFreightRateInput) || 0);
    if (enteredQuickRate > 0 && !activeFreightModeInput) {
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

    const expandedRawParties = expandAliasTokensInInput(activeRawParties, shortNameAliases);
    const effectiveExpandedInput = expandedRawParties.trim() || activePosCode.trim();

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

    const hasExplicitDraft = Boolean(
      overrideParams && typeof overrideParams === 'object' && 'rawParties' in overrideParams
    );
    const result = generateDemandInTypedSequence({
      vehicleNo: cleanVeh,
      rawParties: expandedRawParties,
      routeFilter: activeRouteFilter,
      cleanedData,
      archive,
      colorCounter,
      planMode: activePlanMode,
      posCodeInput: activePosCode,
      orderDateFilter: hasExplicitDraft ? [] : selectedOrderDates,
      tokenOrderDates: hasExplicitDraft ? {} : tokenOrderDates,
      demandDateIso: quickDemandDate || undefined,
      preDemandOverrides: activeOverrides,
    });

    if (!result) {
      const tokens = tokenizeInSequence(effectiveInput);
      const unmatched = tokens.filter((tok) => {
        const kRaw = parseInlinePartyTokenSpec(tok).baseToken.trim().toUpperCase();
        const kClean = kRaw.replace(/[\s-]+/g, '');
        const kDigits = extractDigits(kRaw);
        return !cleanedData.some(
          (row) =>
            (Number(row.openQuantity) || 0) > 0 &&
            routeMatches(row.route, activeRouteFilter) &&
            matchesPartyTokenForPlanMode(row, kRaw, kClean, kDigits, activePlanMode)
        );
      });
      const hasAnyOverrides = Object.keys(activeOverrides).length > 0;
      const basePreviewWithoutOverrides =
        hasAnyOverrides && unmatched.length === 0
          ? previewQuickInputDemand({
              rawParties: expandedRawParties,
              routeFilter: activeRouteFilter,
              cleanedData,
              archive,
              fgStock: effectiveFgStock,
              fgDeductionMode,
              fgBaselineAt: opsConfig.fgBaselineAt,
              planMode: activePlanMode,
              posCodeInput: activePosCode,
              orderDateFilter: hasExplicitDraft ? [] : selectedOrderDates,
              tokenOrderDates: hasExplicitDraft ? {} : tokenOrderDates,
              defaultBagWeightKg,
            })
          : null;
      if (basePreviewWithoutOverrides && basePreviewWithoutOverrides.totalQty > 0) {
        pushToast(
          'warning',
          'No Active SKUs Selected',
          'Side SKU table me sabhi SKUs delete/uncheck ya 0 qty hain — demand banane ke liye kam se kam 1 SKU restore ya select karein.'
        );
        return;
      }
      setLastUnmatchedTokens(unmatched.length > 0 ? unmatched : tokens);
      pushToast(
        'info',
        unmatched.length > 0 ? 'Order Not Found in Pending List' : 'No Pending Qty Left',
        unmatched.length > 0
          ? `${unmatched.join(', ')} not found in Pending Orders — agar nayi file mein Column AA (DR/POS) hai to dobara Import karein ya "Manual / Missing Order Entry" se add karein.`
          : `No unplanned pending quantity remains for vehicle ${cleanVeh}${
              activeRouteFilter ? ` on Route ${activeRouteFilter}` : ''
            }${selectedOrderDates.length > 0 ? ' for selected Order Date(s)' : ''}. Matching orders may already be planned in Archive.`
      );
      return;
    }

    recordActionUndoSnapshot(
      `Create ${result.matrix.vehicleNo} (${result.matrix.colorCode})`,
      `${result.matrix.demandId} · ${result.matrix.rows.length} stops`
    );

    const taggedRecords = tagArchiveRecordsWithBatch(result.archiveRecords);
    const enteredRate = Math.max(0, Number(activeFreightRateInput) || 0);
    const activeFreightMode = activeFreightModeInput || '';
    setLastUnmatchedTokens(result.unmatchedTokens);
    setArchive((prev) => [...prev, ...taggedRecords]);
    setColorCounter(result.nextColorCounter);
    seedDemandMetaFromVehicle(result.matrix.demandId, result.matrix.vehicleNo, taggedRecords);
    const cleanDriverMob = String(activeDriverContactInput || '').trim();
    const createdCanonicalKey =
      normalizeDemandMetaKey(result.matrix.demandId) || result.matrix.demandId.trim();
    const createdCleanVehNoSpace = result.matrix.vehicleNo.trim().toUpperCase().replace(/\s+/g, '');
    const createdDirHit = opsConfigRef.current.vehicleDirectory.find(
      (v) => v.vehicleNo.trim().toUpperCase().replace(/\s+/g, '') === createdCleanVehNoSpace
    );
    if (enteredRate > 0 && activeFreightMode) {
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
      setDemandMeta((prev) => {
        const existing = getDemandMetaEntry(prev, createdCanonicalKey);
        const next = {
          ...prev,
          [createdCanonicalKey]: {
            driverName: existing?.driverName || createdDirHit?.driverName || '',
            driverMobile: existing?.driverMobile || createdDirHit?.driverMobile || '',
            transporterName: existing?.transporterName || createdDirHit?.transporterName || '',
            lrChallanNo: existing?.lrChallanNo || '',
            truckCapacityMt: existing?.truckCapacityMt || createdDirHit?.defaultCapacityMt || 0,
            maxBags: existing?.maxBags || createdDirHit?.maxBags || 0,
            ...(existing || {}),
            ...(cleanDriverMob ? { driverMobile: cleanDriverMob } : {}),
            freightMode: activeFreightMode,
            freightRate: enteredRate,
            freightAmount: computedFreightAmount,
          },
        };
        demandMetaRef.current = next;
        return next;
      });
      setRecentQuickFreightPresets((prev) =>
        saveRecentQuickFreightPreset(prev, activeFreightMode, enteredRate)
      );
    } else if (cleanDriverMob) {
      setDemandMeta((prev) => {
        const existing = getDemandMetaEntry(prev, createdCanonicalKey);
        const next = {
          ...prev,
          [createdCanonicalKey]: {
            driverName: existing?.driverName || createdDirHit?.driverName || '',
            transporterName: existing?.transporterName || createdDirHit?.transporterName || '',
            lrChallanNo: existing?.lrChallanNo || '',
            truckCapacityMt: existing?.truckCapacityMt || createdDirHit?.defaultCapacityMt || 0,
            maxBags: existing?.maxBags || createdDirHit?.maxBags || 0,
            ...(existing || {}),
            driverMobile: cleanDriverMob,
          },
        };
        demandMetaRef.current = next;
        return next;
      });
    }
    if (isHoldPlaceholderVehicle(result.matrix.vehicleNo)) {
      const canonicalKey = createdCanonicalKey;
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
    setPreDemandOverrides({});
    setCurrentMatrix(result.matrix);
    setBaselineMatrix(result.matrix);
    setUndoStack([]);
    setHasUnsavedEdits(false);
    try {
      const queueDemandMeta =
        cleanDriverMob && createdCanonicalKey
          ? {
              ...demandMetaRef.current,
              [createdCanonicalKey]: {
                ...(getDemandMetaEntry(demandMetaRef.current, createdCanonicalKey) || {}),
                driverMobile: cleanDriverMob,
              },
            }
          : demandMetaRef.current;
      const autoPayload = buildFioriVl01nQueuePayload({
        scope: 'today_and_pending',
        focusDemandId: result.matrix.demandId,
        currentMatrix: result.matrix,
        archive: [...archive, ...taggedRecords],
        cleanedData,
        materialSlocs: opsConfig.materialSlocs,
        demandMeta: queueDemandMeta,
      });
      publishVl01nQueueToExtension(autoPayload, true);
    } catch {
      // non-blocking auto-queue publish
    }

    let nextReadyDraftLabel: string | null = null;
    if (!hasExplicitDraft) {
      const clearedSlots = draftSlotsRef.current.map((s, idx) =>
        s.id === activeDraftSlotIdRef.current
          ? {
              ...makeEmptyDraftSlot(idx + 1, defaultQuickFreightMode),
              id: s.id,
              label: s.label,
            }
          : s
      );
      const nextReadySlot = clearedSlots.find(
        (s) =>
          s.id !== activeDraftSlotIdRef.current &&
          Boolean(s.vehicleNo.trim() || s.rawParties.trim() || s.posCode.trim())
      );
      const nextActiveId = nextReadySlot ? nextReadySlot.id : activeDraftSlotIdRef.current;
      const targetSlot = nextReadySlot || clearedSlots.find((s) => s.id === nextActiveId) || clearedSlots[0];
      if (nextReadySlot) {
        nextReadyDraftLabel = nextReadySlot.vehicleNo.trim()
          ? `${nextReadySlot.label} (${nextReadySlot.vehicleNo.trim().toUpperCase()})`
          : nextReadySlot.label;
      }
      setDraftSlots(clearedSlots);
      setActiveDraftSlotId(targetSlot.id);
      persistDraftSlotsNow(clearedSlots, targetSlot.id);
      applyDraftSlotToForm(targetSlot);
      if (nextReadySlot && typeof window !== 'undefined') {
        const focusTarget = nextReadySlot.vehicleNo.trim() ? 'focus-parties' : 'focus-vehicle';
        requestAnimationFrame(() => {
          window.dispatchEvent(
            new CustomEvent('gd-quickinput-action', { detail: { action: focusTarget } })
          );
        });
      }
    }

    const createdTotalBags = taggedRecords.reduce((s, r) => s + (Number(r.qty) || 0), 0);
    const createdTotalKg = taggedRecords.reduce(
      (s, r) =>
        s +
        (Number(r.qty) || 0) * parseUnitWeightKg(r.productDescription, defaultBagWeightKg || 50).kg,
      0
    );

    const wasQuickInputPopupOpen = showQuickInputPopupRef.current;
    if (wasQuickInputPopupOpen) {
      setShowQuickInputPopup(false);
      setQuickPopupSessionActive(true);
    }

    const effectiveAfterAction =
      overrideParams?.afterCreateAction ||
      (wasQuickInputPopupOpen ? 'open_demand' : mainQuickAfterCreateActionRef.current);
    const shouldStayOnQuickDraft =
      effectiveAfterAction === 'stay_draft' && !hasExplicitDraft && !wasQuickInputPopupOpen;

    if (shouldStayOnQuickDraft) {
      setLastUnmatchedTokens(result.unmatchedTokens);
      setLastRapidCreated({
        demandId: result.matrix.demandId,
        vehicleNo: result.matrix.vehicleNo,
        colorCode: result.matrix.colorCode,
        bags: createdTotalBags,
        mt: Math.round((createdTotalKg / 1000) * 100) / 100,
      });
      setActiveTab('quick_input');
      if (!nextReadyDraftLabel && typeof window !== 'undefined') {
        requestAnimationFrame(() => {
          window.dispatchEvent(
            new CustomEvent('gd-quickinput-action', { detail: { action: 'focus-vehicle' } })
          );
        });
        window.setTimeout(() => {
          window.dispatchEvent(
            new CustomEvent('gd-quickinput-action', { detail: { action: 'focus-vehicle' } })
          );
        }, 50);
      }
    } else {
      setActiveTab('demand_view');
    }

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
      `Saved ${result.matrix.demandId} for ${cleanVeh} (${createdTotalBags}b).${
        wasQuickInputPopupOpen
          ? ' Popup close ho gaya — Clear (Alt+Shift+Backspace) dabane par naya popup phir khulega.'
          : nextReadyDraftLabel
          ? ` Draft cleared & auto-switched to ready ${nextReadyDraftLabel}!`
          : rapidNextTruckMode && !hasExplicitDraft
          ? ' Draft cleared — ready for next Gaadi!'
          : ' Merged & Individual sheets synced.'
      }${extraNotes ? ` ${extraNotes}.` : ''}`
    );
  };

  const handleMovePartyToDraft = useCallback(
    (params: {
      token: string;
      seqIdx: number;
      targetDraftId: string;
      lineIds: string[];
      drCode?: string;
      agNo?: string;
      posCode?: string;
    }) => {
      const updated = mergeActiveFormIntoSlots(
        draftSlotsRef.current,
        activeDraftSlotIdRef.current
      );
      const sourceIdx = updated.findIndex((s) => s.id === activeDraftSlotIdRef.current);
      const targetIdx = updated.findIndex((s) => s.id === params.targetDraftId);
      if (sourceIdx < 0 || targetIdx < 0 || sourceIdx === targetIdx) return;

      const sourceSlot = updated[sourceIdx];
      const targetSlot = updated[targetIdx];
      const rawTokens = tokenizeInSequence(sourceSlot.rawParties);

      let removeIdx = -1;
      let movedToken = params.token.trim();

      const matchesTok = (rawTok: string) => {
        const exp = expandAliasTokensInInput(rawTok, shortNameAliases).trim().toUpperCase();
        const candRaw = rawTok.trim().toUpperCase();
        const targetUp = params.token.trim().toUpperCase();
        const drUp = (params.drCode || '').trim().toUpperCase();
        const agUp = (params.agNo || '').trim().toUpperCase();
        return (
          candRaw === targetUp ||
          exp === targetUp ||
          (drUp && (candRaw === drUp || exp === drUp)) ||
          (agUp && (candRaw === agUp || exp === agUp))
        );
      };

      if (
        params.seqIdx >= 1 &&
        params.seqIdx <= rawTokens.length &&
        matchesTok(rawTokens[params.seqIdx - 1])
      ) {
        removeIdx = params.seqIdx - 1;
      } else {
        removeIdx = rawTokens.findIndex(matchesTok);
      }

      let nextSourcePosCode = sourceSlot.posCode;
      let nextTargetPosCode = targetSlot.posCode;
      let nextSourceRawParties = sourceSlot.rawParties;
      let nextTargetRawParties = targetSlot.rawParties;

      if (removeIdx >= 0) {
        movedToken = rawTokens[removeIdx];
        const remainingRawTokens = rawTokens.filter((_, idx) => idx !== removeIdx);
        nextSourceRawParties = remainingRawTokens.join(' ');
        const existingTargetTokens = tokenizeInSequence(targetSlot.rawParties);
        const alreadyInTarget = existingTargetTokens.some(
          (t) => t.trim().toUpperCase() === movedToken.trim().toUpperCase()
        );
        nextTargetRawParties = alreadyInTarget
          ? targetSlot.rawParties
          : [...existingTargetTokens, movedToken].join(' ');
      } else if (
        params.posCode &&
        sourceSlot.posCode.trim().toUpperCase() === params.posCode.trim().toUpperCase()
      ) {
        movedToken = sourceSlot.posCode.trim();
        nextSourcePosCode = '';
        if (!targetSlot.posCode.trim()) {
          nextTargetPosCode = movedToken;
        } else {
          const existingTargetTokens = tokenizeInSequence(targetSlot.rawParties);
          if (!existingTargetTokens.some((t) => t.trim().toUpperCase() === movedToken.toUpperCase())) {
            nextTargetRawParties = [...existingTargetTokens, movedToken].join(' ');
          }
        }
      } else {
        return;
      }

      const nextSourceOverrides = { ...(sourceSlot.preDemandOverrides || {}) };
      const nextTargetOverrides = { ...(targetSlot.preDemandOverrides || {}) };
      for (const lid of params.lineIds) {
        if (nextSourceOverrides[lid]) {
          nextTargetOverrides[lid] = nextSourceOverrides[lid];
          delete nextSourceOverrides[lid];
        }
      }

      const nextSourceTokenDates = { ...(sourceSlot.tokenOrderDates || {}) };
      const nextTargetTokenDates = { ...(targetSlot.tokenOrderDates || {}) };
      const matchDateKeys = new Set(
        [params.token, movedToken, params.drCode, params.agNo, params.posCode]
          .filter(Boolean)
          .map((x) => String(x).trim().toUpperCase())
      );
      for (const k of Object.keys(nextSourceTokenDates)) {
        if (matchDateKeys.has(k.trim().toUpperCase())) {
          nextTargetTokenDates[k] = nextSourceTokenDates[k];
          delete nextSourceTokenDates[k];
        }
      }

      const nextSlots = updated.map((s, idx) => {
        if (idx === sourceIdx) {
          return {
            ...s,
            rawParties: nextSourceRawParties,
            posCode: nextSourcePosCode,
            preDemandOverrides: nextSourceOverrides,
            tokenOrderDates: nextSourceTokenDates,
          };
        }
        if (idx === targetIdx) {
          return {
            ...s,
            rawParties: nextTargetRawParties,
            posCode: nextTargetPosCode,
            preDemandOverrides: nextTargetOverrides,
            tokenOrderDates: nextTargetTokenDates,
          };
        }
        return s;
      });

      setDraftSlots(nextSlots);
      persistDraftSlotsNow(nextSlots, activeDraftSlotIdRef.current);
      setRawParties(nextSourceRawParties);
      setQuickPosCode(nextSourcePosCode);
      setPreDemandOverrides(nextSourceOverrides);
      setTokenOrderDates(nextSourceTokenDates);

      pushToast(
        'info',
        `Moved → ${targetSlot.vehicleNo.trim() || targetSlot.label}`,
        `${movedToken} ko ${sourceSlot.label} se ${targetSlot.vehicleNo.trim() || targetSlot.label} me shift kar diya gaya.`
      );
    },
    [mergeActiveFormIntoSlots, shortNameAliases, persistDraftSlotsNow, pushToast]
  );

  const handleGenerateAllDrafts = () => {
    if (cleanedRef.current.length === 0) {
      pushToast(
        'warning',
        'No Pending Orders',
        'Pending Orders (Cleaned Data) empty hai — pehle pending order import karein.'
      );
      return;
    }

    const syncedSlots = mergeActiveFormIntoSlots(
      draftSlotsRef.current,
      activeDraftSlotIdRef.current
    );
    const candidateSlots = syncedSlots.filter(
      (s) => Boolean(s.vehicleNo.trim()) && Boolean(s.rawParties.trim() || s.posCode.trim())
    );
    if (candidateSlots.length === 0) {
      pushToast(
        'warning',
        'No Ready Drafts',
        'Kam se kam 1 Draft me Gaadi No aur Parties/POS darj karein.'
      );
      return;
    }

    let runningArchive = [...archiveRef.current];
    let runningColorCounter = colorCounterRef.current;
    let lastMatrix: DemandMatrixData | null = null;
    const dispatchedIds = new Set<string>();
    const createdItems: Array<{
      slotLabel: string;
      matrix: DemandMatrixData;
      taggedRecords: ArchiveRecord[];
      freightMode: '' | 'FIXED' | 'PER_BAG' | 'PER_MT';
      freightRate: number;
      driverMobile?: string;
    }> = [];
    const failedLabels: string[] = [];

    for (const slot of candidateSlots) {
      const cleanVeh = slot.vehicleNo.trim().toUpperCase();
      const expandedRaw = expandAliasTokensInInput(slot.rawParties, shortNameAliases);
      const res = generateDemandInTypedSequence({
        vehicleNo: cleanVeh,
        rawParties: expandedRaw,
        routeFilter: slot.routeFilter,
        cleanedData: cleanedRef.current,
        archive: runningArchive,
        colorCounter: runningColorCounter,
        planMode: slot.planMode,
        posCodeInput: slot.posCode,
        orderDateFilter: slot.selectedOrderDates || [],
        tokenOrderDates: slot.tokenOrderDates || {},
        demandDateIso: slot.quickDemandDate || undefined,
        preDemandOverrides: slot.preDemandOverrides || {},
      });
      if (!res) {
        failedLabels.push(`${slot.label} (${cleanVeh})`);
        continue;
      }
      const tagged = tagArchiveRecordsWithBatch(res.archiveRecords);
      runningArchive = [...runningArchive, ...tagged];
      runningColorCounter = res.nextColorCounter;
      lastMatrix = res.matrix;
      dispatchedIds.add(slot.id);
      createdItems.push({
        slotLabel: slot.label,
        matrix: res.matrix,
        taggedRecords: tagged,
        freightMode: slot.quickFreightMode || '',
        freightRate: Math.max(0, Number(slot.quickFreightRate) || 0),
        driverMobile: (slot.quickDriverContact || '').trim(),
      });
    }

    if (createdItems.length === 0 || !lastMatrix) {
      pushToast(
        'warning',
        'No Drafts Dispatched',
        'Selected drafts ke liye koi unplanned pending stock/order nahi mila.'
      );
      return;
    }

    recordActionUndoSnapshot(
      `Generate All Drafts (${createdItems.length})`,
      createdItems.map((c) => `${c.matrix.vehicleNo} (${c.matrix.colorCode})`).join(', ')
    );

    archiveRef.current = runningArchive;
    colorCounterRef.current = runningColorCounter;
    setArchive(runningArchive);
    setColorCounter(runningColorCounter);

    for (const item of createdItems) {
      seedDemandMetaFromVehicle(item.matrix.demandId, item.matrix.vehicleNo, item.taggedRecords);
      if (item.freightRate > 0 && item.freightMode) {
        const canonicalKey = normalizeDemandMetaKey(item.matrix.demandId) || item.matrix.demandId.trim();
        const totalKg = item.taggedRecords.reduce(
          (sum, r) =>
            sum +
            (Number(r.qty) || 0) *
              parseUnitWeightKg(r.productDescription, defaultBagWeightKg || 50).kg,
          0
        );
        const totalMt = totalKg / 1000;
        const computedFreightAmount =
          item.freightMode === 'PER_MT'
            ? Math.round(item.freightRate * totalMt)
            : item.freightMode === 'PER_BAG'
            ? Math.round(item.freightRate * 20 * totalMt)
            : Math.round(item.freightRate);
        const cleanVehNoSpace = item.matrix.vehicleNo.trim().toUpperCase().replace(/\s+/g, '');
        const dirHit = opsConfigRef.current.vehicleDirectory.find(
          (v) => v.vehicleNo.trim().toUpperCase().replace(/\s+/g, '') === cleanVehNoSpace
        );
        setDemandMeta((prev) => {
          const existing = getDemandMetaEntry(prev, canonicalKey);
          const next = {
            ...prev,
            [canonicalKey]: {
              driverName: existing?.driverName || dirHit?.driverName || '',
              driverMobile: existing?.driverMobile || dirHit?.driverMobile || '',
              transporterName: existing?.transporterName || dirHit?.transporterName || '',
              lrChallanNo: existing?.lrChallanNo || '',
              truckCapacityMt: existing?.truckCapacityMt || dirHit?.defaultCapacityMt || 0,
              maxBags: existing?.maxBags || dirHit?.maxBags || 0,
              ...(existing || {}),
              ...(item.driverMobile ? { driverMobile: item.driverMobile } : {}),
              freightMode: item.freightMode as 'FIXED' | 'PER_BAG' | 'PER_MT',
              freightRate: item.freightRate,
              freightAmount: computedFreightAmount,
            },
          };
          demandMetaRef.current = next;
          return next;
        });
      } else if (item.driverMobile) {
        const itemDriverMob = item.driverMobile;
        const canonicalKey = normalizeDemandMetaKey(item.matrix.demandId) || item.matrix.demandId.trim();
        const cleanVehNoSpace = item.matrix.vehicleNo.trim().toUpperCase().replace(/\s+/g, '');
        const dirHit = opsConfigRef.current.vehicleDirectory.find(
          (v) => v.vehicleNo.trim().toUpperCase().replace(/\s+/g, '') === cleanVehNoSpace
        );
        setDemandMeta((prev) => {
          const existing = getDemandMetaEntry(prev, canonicalKey);
          const next = {
            ...prev,
            [canonicalKey]: {
              driverName: existing?.driverName || dirHit?.driverName || '',
              transporterName: existing?.transporterName || dirHit?.transporterName || '',
              lrChallanNo: existing?.lrChallanNo || '',
              truckCapacityMt: existing?.truckCapacityMt || dirHit?.defaultCapacityMt || 0,
              maxBags: existing?.maxBags || dirHit?.maxBags || 0,
              ...(existing || {}),
              driverMobile: itemDriverMob,
            },
          };
          demandMetaRef.current = next;
          return next;
        });
      }
      if (!isHoldPlaceholderVehicle(item.matrix.vehicleNo)) {
        recordVehicleNoInDirectory(
          item.matrix.vehicleNo,
          item.matrix.route,
          item.freightRate > 0 && item.freightMode
            ? {
                freightMode: item.freightMode as 'FIXED' | 'PER_BAG' | 'PER_MT',
                freightRate: item.freightRate,
              }
            : undefined
        );
      }
    }

    const nextSlots = syncedSlots.map((s, idx) =>
      dispatchedIds.has(s.id)
        ? {
            ...makeEmptyDraftSlot(idx + 1, defaultQuickFreightMode),
            id: s.id,
            label: s.label,
          }
        : s
    );
    const remainingFilled = nextSlots.find((s) =>
      Boolean(s.vehicleNo.trim() || s.rawParties.trim() || s.posCode.trim())
    );
    const nextActiveSlot = remainingFilled || nextSlots[0];
    setDraftSlots(nextSlots);
    setActiveDraftSlotId(nextActiveSlot.id);
    persistDraftSlotsNow(nextSlots, nextActiveSlot.id);
    applyDraftSlotToForm(nextActiveSlot);
    clearQuickInputAutoDraft();
    setRestoredAutoDraftAt(null);
    setCurrentMatrix(lastMatrix);
    setBaselineMatrix(lastMatrix);
    setUndoStack([]);
    setHasUnsavedEdits(false);
    try {
      const autoPayload = buildFioriVl01nQueuePayload({
        scope: 'today_and_pending',
        focusDemandId: lastMatrix.demandId,
        currentMatrix: lastMatrix,
        archive: [...archive, ...createdItems.flatMap((c) => c.taggedRecords)],
        cleanedData,
        materialSlocs: opsConfig.materialSlocs,
        demandMeta: demandMetaRef.current,
      });
      publishVl01nQueueToExtension(autoPayload, true);
    } catch {
      // non-blocking auto-queue publish
    }

    if (!remainingFilled && !showQuickInputPopupRef.current) {
      setActiveTab(createdItems.length > 1 ? 'demand_archive' : 'demand_view');
    }

    const totalBagsAll = createdItems.reduce(
      (s, it) => s + it.taggedRecords.reduce((a, r) => a + (Number(r.qty) || 0), 0),
      0
    );
    appendActivityLog(
      'BATCH_MULTI_TRUCK',
      `Generated ${createdItems.length} Draft Demands`,
      createdItems.map((c) => `${c.matrix.vehicleNo} (${c.matrix.colorCode})`).join(', ')
    );
    pushToast(
      'success',
      `${createdItems.length} Draft Demand(s) Ready`,
      `Created ${createdItems.map((c) => c.matrix.vehicleNo).join(', ')} (${totalBagsAll.toLocaleString()}b total).${
        failedLabels.length > 0 ? ` Skipped: ${failedLabels.join(', ')}` : ''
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
      try {
        const targetIdUp = currentMatrix.demandId.trim().toUpperCase();
        const hadArchivePunch = archiveRef.current.some(
          (r) =>
            r.demandId.trim().toUpperCase() === targetIdUp &&
            (Boolean(r.sapObdNo?.trim()) || /SAP\s*PUNCHED|BILLED/i.test(r.status || ''))
        );
        const hadLedgerPunch = (() => {
          try {
            const raw = localStorage.getItem(SKU_LEDGER_MIRROR_KEY);
            if (!raw) return false;
            const parsed = JSON.parse(raw) as Record<string, SkuLedgerEntry>;
            return Object.values(parsed || {}).some(
              (e) => e && String(e.demandId || '').trim().toUpperCase() === targetIdUp
            );
          } catch {
            return false;
          }
        })();
        if (hadArchivePunch || hadLedgerPunch) {
          publishVl01nDemandSignal({
            type: 'NEW_ORDER_ADDED',
            demandId: currentMatrix.demandId,
            vehicleNo: currentMatrix.vehicleNo,
            reason: `New order added (${payload.partyName.trim() || payload.salesOrder.trim() || payload.drCode.trim() || 'Manual'})`,
            newSalesOrders: payload.salesOrder.trim() ? [payload.salesOrder.trim()] : undefined,
          });
        }
      } catch {
        // non-blocking signal
      }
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
      demandDateIso: quickDemandDate || undefined,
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
    try {
      const autoPayload = buildFioriVl01nQueuePayload({
        scope: 'today_and_pending',
        focusDemandId: created.matrix.demandId,
        currentMatrix: created.matrix,
        archive: nextArchiveWithCreated,
        cleanedData,
        materialSlocs: opsConfig.materialSlocs,
        demandMeta: demandMetaRef.current,
      });
      publishVl01nQueueToExtension(autoPayload, true);
    } catch {
      // non-blocking auto-queue publish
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
      try {
        const targetIdUp = currentMatrix.demandId.trim().toUpperCase();
        const hadArchivePunch = archiveRef.current.some(
          (r) =>
            r.demandId.trim().toUpperCase() === targetIdUp &&
            (Boolean(r.sapObdNo?.trim()) || /SAP\s*PUNCHED|BILLED/i.test(r.status || ''))
        );
        const hadLedgerPunch = (() => {
          try {
            const raw = localStorage.getItem(SKU_LEDGER_MIRROR_KEY);
            if (!raw) return false;
            const parsed = JSON.parse(raw) as Record<string, SkuLedgerEntry>;
            return Object.values(parsed || {}).some(
              (e) => e && String(e.demandId || '').trim().toUpperCase() === targetIdUp
            );
          } catch {
            return false;
          }
        })();
        if (hadArchivePunch || hadLedgerPunch) {
          const addedSos = Array.from(
            new Set(
              payload.rows
                .map((r) => String(r.salesOrder || '').trim())
                .filter(Boolean)
            )
          );
          publishVl01nDemandSignal({
            type: 'NEW_ORDER_ADDED',
            demandId: currentMatrix.demandId,
            vehicleNo: currentMatrix.vehicleNo,
            reason: `Excel rows added to ${currentMatrix.vehicleNo}`,
            newSalesOrders: addedSos.length > 0 ? addedSos : undefined,
          });
        }
      } catch {
        // non-blocking signal
      }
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
      demandDateIso: quickDemandDate || undefined,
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
    try {
      const autoPayload = buildFioriVl01nQueuePayload({
        scope: 'today_and_pending',
        focusDemandId: created.matrix.demandId,
        currentMatrix: created.matrix,
        archive: [...archive, ...taggedManualExcelRecords],
        cleanedData,
        materialSlocs: opsConfig.materialSlocs,
        demandMeta: demandMetaRef.current,
      });
      publishVl01nQueueToExtension(autoPayload, true);
    } catch {
      // non-blocking auto-queue publish
    }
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
            obdPunchedAt: nextObd
              ? firstOld.obdPunchedAt || new Date().toISOString()
              : firstOld.obdPunchedAt,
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

    const hadObdBefore = matchedOld.some((r) => (r.sapObdNo || '').trim().length > 0);
    const salesOrderChanged =
      firstOld.salesOrder.trim().toUpperCase() !== payload.salesOrder.trim().toUpperCase();
    if ((hadObdBefore && !nextObd) || salesOrderChanged || nextQty > prevQtySum) {
      clearVl01nDemandMemoryInExtension(
        firstOld.demandId,
        salesOrderChanged ? undefined : firstOld.salesOrder,
        salesOrderChanged ? undefined : firstOld.materialCode
      );
      publishVl01nDemandSignal({
        type: 'REOBD_ACTIVE',
        demandId: firstOld.demandId,
        vehicleNo: firstOld.vehicleNo,
        reason:
          hadObdBefore && !nextObd
            ? `OBD cleared for ${firstOld.salesOrder || firstOld.materialCode} — Re-OBD Ready`
            : salesOrderChanged
            ? `Sales Order updated (${firstOld.salesOrder} → ${payload.salesOrder}) — Re-OBD Ready`
            : `Qty updated (${prevQtySum} → ${nextQty}) — Re-OBD Ready`,
      });
    }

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
      const preservedColor = existingLines.find((r) => r.colorCode)?.colorCode || spec.colorCode;
      const prevDeducted = existingLines.some(isArchiveDeducted);
      const reasonByDrMat = new Map<string, string>();
      const obdRecByKey = new Map<string, ArchiveRecord>();
      const obdRecByDrSoMat = new Map<string, ArchiveRecord>();
      for (const r of [...existingLines, ...reasonLookupSource]) {
        if (r.shortageReason) {
          const k = `${(r.drCode || '').trim().toUpperCase()}||${(r.materialCode || '').trim().toUpperCase()}`;
          if (!reasonByDrMat.has(k)) reasonByDrMat.set(k, r.shortageReason);
        }
        const fullKey = buildOrderPlanKey(
          r.drCode,
          r.salesOrder,
          r.materialCode,
          r.agNo,
          r.posCode || '',
          r.partyName
        );
        if (fullKey && !obdRecByKey.has(fullKey)) obdRecByKey.set(fullKey, r);
        const drSoMat = `${(r.drCode || '').trim().toUpperCase()}||${normalizeSalesOrderKey(r.salesOrder)}||${normalizeSkuKey(r.materialCode)}`;
        if (!obdRecByDrSoMat.has(drSoMat)) obdRecByDrSoMat.set(drSoMat, r);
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
            const fullKey = buildOrderPlanKey(
              row.drCode,
              row.salesOrder,
              prod.materialCode,
              row.agNo,
              row.posCode || '',
              row.partyName
            );
            const drSoMat = `${(row.drCode || '').trim().toUpperCase()}||${normalizeSalesOrderKey(row.salesOrder)}||${normalizeSkuKey(prod.materialCode)}`;
            const lineMatch = (fullKey ? obdRecByKey.get(fullKey) : undefined) || obdRecByDrSoMat.get(drSoMat);
            const lineObd = lineMatch?.sapObdNo?.trim() ? lineMatch.sapObdNo : '';
            const lineDeducted = lineMatch ? isArchiveDeducted(lineMatch) || prevDeducted : prevDeducted;
            const lineStatus = lineObd
              ? lineDeducted
                ? ('SAP Punched (Deducted)' as const)
                : ('SAP Punched' as const)
              : lineMatch && /SAP\s*PUNCHED|BILLED/i.test(lineMatch.status || '')
              ? lineMatch.status
              : lineDeducted
              ? ('DEDUCTED' as const)
              : ('Planned' as const);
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
              status: lineStatus,
              sapObdNo: lineObd,
              obdDateIso: lineMatch?.obdDateIso,
              obdPunchedAt: lineMatch?.obdPunchedAt,
              colorCode: preservedColor,
              deducted: lineDeducted,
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
              salesman: row.salesman || existingLines[0]?.salesman,
              salesManager: row.salesManager || existingLines[0]?.salesManager,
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

    try {
      const movedSoKey = normalizeSalesOrderKey(movedRow.salesOrder);
      const movedHasObd = oldSrcLines.some(
        (r) =>
          (movedSoKey ? normalizeSalesOrderKey(r.salesOrder) === movedSoKey : r.drCode === movedRow.drCode) &&
          (Boolean(r.sapObdNo?.trim()) || /SAP\s*PUNCHED|BILLED/i.test(r.status || ''))
      );
      const tgtHasPunched = oldTgtLines.some(
        (r) => Boolean(r.sapObdNo?.trim()) || /SAP\s*PUNCHED|BILLED/i.test(r.status || '')
      );
      if (tgtHasPunched && !movedHasObd) {
        publishVl01nDemandSignal({
          type: 'NEW_ORDER_ADDED',
          demandId: tgtMatrix.demandId,
          vehicleNo: tgtMatrix.vehicleNo,
          reason: `Party ${movedRow.partyName || movedRow.salesOrder || movedRow.drCode} shifted into demand`,
          newSalesOrders: movedRow.salesOrder ? [movedRow.salesOrder] : undefined,
        });
      }
    } catch {
      // non-blocking signal
    }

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

  const buildRenamedDemandId = (
    oldDemandId: string,
    newVehicleNo: string,
    existingIdsUpper: Set<string>
  ): string => {
    const cleanVeh = newVehicleNo.trim().toUpperCase().replace(/\s+/g, '');
    const oldTrim = (oldDemandId || '').trim();
    if (!cleanVeh || !oldTrim) return oldTrim;
    const stampMatch = oldTrim.match(/(_\d{8}_\d{6}(?:_\d+)?)$/);
    const underscoreIdx = oldTrim.indexOf('_');
    const suffix = stampMatch
      ? stampMatch[1]
      : underscoreIdx > 0
      ? oldTrim.slice(underscoreIdx)
      : (() => {
          const now = new Date();
          const pad = (n: number) => String(n).padStart(2, '0');
          return `_${now.getFullYear()}${pad(now.getMonth() + 1)}${pad(now.getDate())}_${pad(
            now.getHours()
          )}${pad(now.getMinutes())}${pad(now.getSeconds())}`;
        })();
    const baseId = `${cleanVeh}${suffix}`;
    const oldUp = oldTrim.toUpperCase();
    if (baseId.toUpperCase() === oldUp) return oldTrim;
    if (!existingIdsUpper.has(baseId.toUpperCase())) return baseId;
    let seq = 2;
    while (existingIdsUpper.has(`${baseId}_${seq}`.toUpperCase())) {
      seq += 1;
    }
    return `${baseId}_${seq}`;
  };

  const applyDemandVehicleReplacements = (
    replacements: Array<{
      demandId: string;
      newVehicleNo: string;
      oldVehicleNo?: string;
      routeHint?: string;
    }>,
    opts?: {
      undoTitle?: string;
      toastTitle?: string;
      toastDetailSuffix?: string;
      keepUnsavedEdits?: boolean;
      useDayCloseLockOnly?: boolean;
    }
  ): Array<{ oldDemandId: string; newDemandId: string; oldVehicleNo: string; newVehicleNo: string }> => {
    if (!replacements || replacements.length === 0) return [];

    const reservedIdsUpper = new Set<string>(
      archiveRef.current.map((r) => r.demandId.trim().toUpperCase()).filter(Boolean)
    );
    if (currentMatrix && !currentMatrix.isMultiDemand && currentMatrix.demandId) {
      reservedIdsUpper.add(currentMatrix.demandId.trim().toUpperCase());
    }

    const validFixes: Array<{
      oldDemandId: string;
      oldIdUp: string;
      newDemandId: string;
      oldVehicleNo: string;
      cleanVeh: string;
      routeHint?: string;
    }> = [];
    const lockedIds: string[] = [];
    const seenIds = new Set<string>();

    for (const f of replacements) {
      const oldTrim = (f.demandId || '').trim();
      const oldIdUp = oldTrim.toUpperCase();
      const cleanVeh = (f.newVehicleNo || '').trim().toUpperCase().replace(/\s+/g, '');
      if (!oldIdUp || !cleanVeh || seenIds.has(oldIdUp)) continue;
      seenIds.add(oldIdUp);

      const isLocked = opts?.useDayCloseLockOnly
        ? Boolean(getDemandDayCloseLock(oldTrim))
        : isDemandIdLocked(oldTrim);
      if (isLocked) {
        lockedIds.push(oldTrim);
        continue;
      }

      // Free the old ID slot before allocating the new renamed ID
      reservedIdsUpper.delete(oldIdUp);
      const newDemandId = buildRenamedDemandId(oldTrim, cleanVeh, reservedIdsUpper);
      reservedIdsUpper.add(newDemandId.toUpperCase());

      const existingRec = archiveRef.current.find(
        (r) => r.demandId.trim().toUpperCase() === oldIdUp
      );
      const resolvedOldVeh = (
        f.oldVehicleNo ||
        existingRec?.vehicleNo ||
        (currentMatrix && !currentMatrix.isMultiDemand && currentMatrix.demandId.trim().toUpperCase() === oldIdUp
          ? currentMatrix.vehicleNo
          : '')
      )
        .trim()
        .toUpperCase();

      validFixes.push({
        oldDemandId: oldTrim,
        oldIdUp,
        newDemandId,
        oldVehicleNo: resolvedOldVeh,
        cleanVeh,
        routeHint: f.routeHint || existingRec?.route,
      });
    }

    if (validFixes.length === 0) {
      if (lockedIds.length > 0) {
        checkLockedDemandGuard(lockedIds[0]);
      }
      return [];
    }

    const fixMap = new Map(validFixes.map((f) => [f.oldIdUp, f]));
    recordActionUndoSnapshot(
      opts?.undoTitle || `Replace Gaadi & Demand ID (${validFixes.length})`,
      validFixes
        .map((f) => `${f.oldDemandId} -> ${f.newDemandId}`)
        .join(', ')
    );

    const nextArchive = archiveRef.current.map((rec) => {
      const hit = fixMap.get(rec.demandId.trim().toUpperCase());
      return hit ? { ...rec, demandId: hit.newDemandId, vehicleNo: hit.cleanVeh } : rec;
    });
    archiveRef.current = nextArchive;
    setArchive(nextArchive);

    const applyToMatrix = (prev: DemandMatrixData | null): DemandMatrixData | null => {
      if (!prev) return prev;
      if (!prev.isMultiDemand) {
        const hit = fixMap.get(prev.demandId.trim().toUpperCase());
        if (!hit) return prev;
        return {
          ...prev,
          demandId: hit.newDemandId,
          vehicleNo: hit.cleanVeh,
          rows: prev.rows.map((r) => ({
            ...r,
            demandId: hit.newDemandId,
            vehicleNo: hit.cleanVeh,
          })),
        };
      }
      const hasAnyRowHit = prev.rows.some(
        (r) => r.demandId && fixMap.has(r.demandId.trim().toUpperCase())
      );
      if (!hasAnyRowHit) return prev;
      return {
        ...prev,
        rows: prev.rows.map((r) => {
          const hit = r.demandId ? fixMap.get(r.demandId.trim().toUpperCase()) : undefined;
          return hit ? { ...r, demandId: hit.newDemandId, vehicleNo: hit.cleanVeh } : r;
        }),
      };
    };

    if (currentMatrix) {
      setCurrentMatrix((prev) => applyToMatrix(prev));
      setBaselineMatrix((prev) => applyToMatrix(prev));
      if (!opts?.keepUnsavedEdits) {
        setHasUnsavedEdits(false);
      }
    }

    // Migrate Demand Logistics Meta from oldDemandId key -> newDemandId key without losing any fields
    setDemandMeta((prev) => {
      const next = { ...prev };
      for (const f of validFixes) {
        const cleanVehNoSpace = f.cleanVeh.replace(/\s+/g, '');
        const dirHit = opsConfigRef.current.vehicleDirectory.find(
          (v) => v.vehicleNo.trim().toUpperCase().replace(/\s+/g, '') === cleanVehNoSpace
        );
        const oldCanon = normalizeDemandMetaKey(f.oldDemandId) || f.oldDemandId;
        const newCanon = normalizeDemandMetaKey(f.newDemandId) || f.newDemandId;
        const existing = getDemandMetaEntry(next, oldCanon);

        // Remove old key(s) matching oldCanon if renamed
        if (oldCanon !== newCanon) {
          for (const k of Object.keys(next)) {
            if (normalizeDemandMetaKey(k) === oldCanon) {
              delete next[k];
            }
          }
        }

        next[newCanon] = {
          driverName: existing?.driverName || dirHit?.driverName || '',
          driverMobile: existing?.driverMobile || dirHit?.driverMobile || '',
          transporterName: existing?.transporterName || dirHit?.transporterName || '',
          lrChallanNo: existing?.lrChallanNo || '',
          truckCapacityMt: existing?.truckCapacityMt || dirHit?.defaultCapacityMt || 0,
          maxBags: existing?.maxBags || dirHit?.maxBags || 0,
          ...(existing || {}),
          ...(!isHoldPlaceholderVehicle(f.cleanVeh) && existing?.carryForwardStatus === 'POSTPONED_HOLD'
            ? { carryForwardStatus: 'ACTIVE' as const }
            : {}),
        };
      }
      return next;
    });

    for (const f of validFixes) {
      if (!isHoldPlaceholderVehicle(f.cleanVeh)) {
        recordVehicleNoInDirectory(f.cleanVeh, f.routeHint);
      }
    }

    const summary = validFixes
      .map((f) => `${f.oldDemandId} → ${f.newDemandId}`)
      .join(', ');
    pushToast(
      'success',
      opts?.toastTitle || `Gaadi & Demand No Updated (${validFixes.length})`,
      `${summary}${opts?.toastDetailSuffix ? ` — ${opts.toastDetailSuffix}` : ''}${
        lockedIds.length > 0 ? ` (${lockedIds.length} day-locked skipped)` : ''
      }`
    );

    return validFixes.map((f) => ({
      oldDemandId: f.oldDemandId,
      newDemandId: f.newDemandId,
      oldVehicleNo: f.oldVehicleNo,
      newVehicleNo: f.cleanVeh,
    }));
  };

  const handleRenameVehicleNo = (newVehNo: string) => {
    const cleanVeh = newVehNo.trim().toUpperCase().replace(/\s+/g, '');
    if (!cleanVeh || !currentMatrix || currentMatrix.isMultiDemand) return;
    if (checkLockedDemandGuard(currentMatrix.demandId)) return;
    pushUndoSnapshot(currentMatrix);
    applyDemandVehicleReplacements(
      [
        {
          demandId: currentMatrix.demandId,
          oldVehicleNo: currentMatrix.vehicleNo,
          newVehicleNo: cleanVeh,
          routeHint: currentMatrix.route,
        },
      ],
      {
        undoTitle: `Rename Gaadi (${currentMatrix.vehicleNo} -> ${cleanVeh})`,
        toastTitle: 'Vehicle & Demand No Updated',
        toastDetailSuffix: `Gaadi No (${cleanVeh}) aur Demand ID dono Archive, Matrix & Summary mein update ho gaye.`,
        keepUnsavedEdits: hasUnsavedEdits,
      }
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
        tokenOrderDates,
        demandDateIso: quickDemandDate || undefined,
        preDemandOverrides: ln.preDemandOverrides,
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

  // Easy 2 & 3: Reassign Real Gaadi No on Hold/Archived Demand + Auto-Rename Demand ID
  const handleReassignHoldVehicle = (demandId: string, newVehicleNo: string) => {
    const cleanVeh = newVehicleNo.trim().toUpperCase().replace(/\s+/g, '');
    if (!cleanVeh || !demandId) return;
    applyDemandVehicleReplacements(
      [{ demandId, newVehicleNo: cleanVeh }],
      {
        undoTitle: `Assign Gaadi -> ${cleanVeh}`,
        toastTitle: `Gaadi & Demand No Updated: ${cleanVeh}`,
        toastDetailSuffix: `Real Gaadi No (${cleanVeh}) aur naya Demand No update ho gaya.`,
      }
    );
  };

  // VL06O 0-Error 1-Click Fix: Bulk replace swapped vehicle numbers + rename Demand IDs directly from Detailed Audit
  const handleFixDemandVehiclesFromVl06o = (
    fixes: Array<{ demandId: string; oldVehicleNo: string; newVehicleNo: string }>
  ) => {
    if (!fixes || fixes.length === 0) return;
    applyDemandVehicleReplacements(
      fixes.map((f) => ({
        demandId: f.demandId,
        oldVehicleNo: f.oldVehicleNo,
        newVehicleNo: f.newVehicleNo,
      })),
      {
        undoTitle: `VL06O Fix Gaadi & Demand No (${fixes.length})`,
        toastTitle: `Gaadi & Demand No Fixed (${fixes.length} Truck)`,
        toastDetailSuffix: 'Demand ID & Gaadi No dono update ho gaye — VL06O audit live refresh ho gaya!',
        useDayCloseLockOnly: true,
      }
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
    const prevArchive = archiveRef.current;
    captureShortageIdentityBeforeObd(Array.from(obdByDemand.keys()), prevArchive);
    let hitLines = 0;
    const todayStampIso = localDateIso();
    const punchedAtNow = new Date().toISOString();
    const nextArchive = prevArchive.map((rec) => {
      const obd = obdByDemand.get(rec.demandId.trim().toUpperCase());
      if (!obd) return rec;
      hitLines += 1;
      return {
        ...rec,
        status: isArchiveDeducted(rec) ? ('SAP Punched (Deducted)' as const) : ('SAP Punched' as const),
        sapObdNo: obd,
        obdDateIso: rec.obdDateIso || todayStampIso,
        obdPunchedAt: rec.obdPunchedAt || punchedAtNow,
      };
    });
    archiveRef.current = nextArchive;
    setArchive(nextArchive);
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
            salesman: row.salesman || prevRec?.salesman,
            salesManager: row.salesManager || prevRec?.salesManager,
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
            dateTime: currentMatrix.dateTime || now.toISOString(),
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
            salesman: row.salesman || prevRec?.salesman,
            salesManager: row.salesManager || prevRec?.salesManager,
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

  const buildCurrentFullWorkbookParams = () => ({
    cleanedData,
    archive,
    currentMatrix,
    quickInput: {
      vehicleNo,
      rawParties,
      routeFilter,
      freightRate: Number(quickFreightRate) || undefined,
      freightMode: quickFreightMode || undefined,
      channel: planMode,
      posCode: quickPosCode,
    },
    demandMeta,
    defaultBagWeightKg,
    fgStock: effectiveFgStock,
    fgDeductionMode,
    fgBaselineAt: opsConfig.fgBaselineAt,
    opsConfig,
    lastSapRecoSnapshot,
  });

  const handleExportWorkbookSafe = async () => {
    try {
      await exportFullWorkbookExcel(buildCurrentFullWorkbookParams());
      pushToast(
        'success',
        'Complete Workbook Exported',
        'Downloaded full 25+ sheet workbook (.xlsx) with Quick Input KPIs, Pending/Route/Production Plans, Freight, MIS, 360 Reco, Masters & live Excel formulas.'
      );
    } catch (err) {
      pushToast(
        'error',
        'Export Failed',
        err instanceof Error ? err.message : 'Unable to generate Excel workbook.'
      );
    }
  };

  const handleExportOfflineExcelSoftwareZip = async () => {
    try {
      const zipName = await exportCompleteOfflineExcelSoftwareZip(
        buildCurrentFullWorkbookParams()
      );
      pushToast(
        'success',
        'Offline Excel Software Kit Ready (.zip)',
        `Downloaded ${zipName} — Extract karke LAUNCH_EXCEL_SOFTWARE.bat par double-click karein, 25 VBA Macros & live formulas wali .xlsm software file khud ban kar open ho jayegi.`
      );
    } catch (err) {
      pushToast(
        'error',
        'Offline Excel Kit Failed',
        err instanceof Error ? err.message : 'Unable to build Offline Excel Software ZIP.'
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
      persistFgBaselineAt(snapshotIso);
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
      persistFgBaselineAt('');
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
      persistFgBaselineAt(nextBaseline);
      setOpsConfig((prev) => ({
        ...prev,
        fgBaselineAt: nextBaseline,
        openingFgSnapshotBags: totalOpeningBags,
        openingFgSnapshotAt: nextBaseline,
      }));
    }
  }, [persistFgBaselineAt]);

  const handleSyncFgBaselineNow = useCallback(() => {
    const nowIso = new Date().toISOString();
    persistFgBaselineAt(nowIso);
    setOpsConfig((prev) => ({
      ...prev,
      fgBaselineAt: nowIso,
      openingFgSnapshotAt: nowIso,
    }));
    appendActivityLog(
      'PRODUCTION_ADDED',
      'FG Stock Cutoff Synced',
      'Marked current FG stock as fresh baseline — earlier planned demands will not double-deduct.'
    );
    pushToast(
      'success',
      'FG Baseline Synced to Now',
      'Abhi tak ki purani planned demands current FG stock se dubara minus nahi hongi — sirf aage ki nayi demands deduct hongi (refresh par bhi saved rahega).'
    );
  }, [appendActivityLog, persistFgBaselineAt, pushToast]);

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
      demandDateIso: quickDemandDate || undefined,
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

  const handleInspectBackupFileReadOnly = async (file: File) => {
    try {
      let rawRecords: ArchiveRecord[] = [];
      let labelName = file.name;
      if (file.name.toLowerCase().endsWith('.json')) {
        const text = await file.text();
        const full = parseFullWorkspaceJsonPayload(text);
        if (full) {
          rawRecords = full.archive;
        } else {
          const parsedRaw = JSON.parse(text) as unknown;
          if (Array.isArray(parsedRaw)) {
            rawRecords = parsedRaw as ArchiveRecord[];
          } else if (
            parsedRaw &&
            typeof parsedRaw === 'object' &&
            Array.isArray((parsedRaw as { archive?: unknown }).archive)
          ) {
            rawRecords = (parsedRaw as { archive: ArchiveRecord[] }).archive;
          } else {
            throw new Error('Selected JSON file me archive records nahi mile.');
          }
        }
      } else {
        const parsedXlsx = await parseArchiveBackupFile(file);
        rawRecords = parsedXlsx.records;
        labelName = parsedXlsx.fileName || file.name;
      }

      const { normalized } = normalizeArchiveRecords(rawRecords, colorCounterRef.current);
      if (normalized.length === 0) {
        pushToast('warning', 'No Records Found', `"${labelName}" me koi demand rows nahi mili.`);
        return;
      }
      const demandCount = getDistinctDemandSummaries(normalized).length;
      const snap: ArchiveBackupSnapshot = {
        id: `file_peek_${Date.now()}`,
        name: `File Peek · ${labelName}`,
        createdAt: new Date().toISOString(),
        recordCount: normalized.length,
        demandCount,
        records: normalized,
      };
      setEphemeralPeekBackup(snap);
      setInspectBackupId(snap.id);
      setShowBackupModal(false);
      setActiveTab('demand_archive');
      pushToast(
        'success',
        'Read-Only Backup Loaded',
        `"${labelName}" (${demandCount} demands · ${normalized.length} lines) Read-Only khul gayi hai — aaj ka live planning bilkul untouched hai.`
      );
    } catch (err) {
      pushToast(
        'error',
        'Read-Only Backup Open Failed',
        err instanceof Error ? err.message : 'Unable to read selected backup file.'
      );
    }
  };

  const handleImportArchiveBackupFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    try {
      upsertAutoBackupSnapshot(archiveRef.current);
      const { records, fileName } = await parseArchiveBackupFile(file);
      const { normalized, nextColorCounter } = normalizeArchiveRecords(records, colorCounter);
      archiveRef.current = normalized;
      setArchive(normalized);
      setColorCounter(nextColorCounter);
      const summaries = getDistinctDemandSummaries(normalized);
      const todayIso = localDateIso();
      const importedDateIso = resolvePrimaryArchiveDateIso(normalized);
      setQuickDemandDate(importedDateIso && importedDateIso !== todayIso ? importedDateIso : '');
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
        'Backup Loaded (Aaj Ka Data Safe Hai)',
        `Loaded ${normalized.length} rows (${summaries.length} demands) from ${fileName}. Upar 'Wapas Today' dabakar kabhi bhi aaj par laut sakte hain.`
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
      const preservedColor =
        existingForId.find((r) => r.colorCode)?.colorCode || matrix.colorCode;
      const prevDeducted = existingForId.some(isArchiveDeducted);

      const existingMetaByKey = new Map<string, ArchiveRecord>();
      const existingMetaByDrSoMat = new Map<string, ArchiveRecord>();
      const existingMetaByDrMat = new Map<string, ArchiveRecord>();
      const existingUnpunchedKeys = new Set<string>();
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
        const drSoMat = `${(rec.drCode || '').trim().toUpperCase()}||${normalizeSalesOrderKey(rec.salesOrder)}||${normalizeSkuKey(rec.materialCode)}`;
        if (!existingMetaByDrSoMat.has(drSoMat)) existingMetaByDrSoMat.set(drSoMat, rec);
        const drMatKey = `${(rec.drCode || '').trim().toUpperCase()}||${(rec.materialCode || '').trim().toUpperCase()}`;
        if (!existingMetaByDrMat.has(drMatKey)) existingMetaByDrMat.set(drMatKey, rec);
        const isLinePunched =
          Boolean(rec.sapObdNo?.trim()) || /SAP\s*PUNCHED|BILLED/i.test(rec.status || '');
        if (!isLinePunched) {
          existingUnpunchedKeys.add(drSoMat);
        }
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
      const reObdLinesToClear: Array<{ salesOrder?: string; materialCode?: string; reason: string }> = [];
      const addedNewSos = new Set<string>();
      const newLineKeySet = new Set<string>();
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
            const drSoMat = `${(row.drCode || '').trim().toUpperCase()}||${normalizeSalesOrderKey(row.salesOrder)}||${normalizeSkuKey(prod.materialCode)}`;
            newLineKeySet.add(drSoMat);
            const drMatKey = `${(row.drCode || '').trim().toUpperCase()}||${prod.materialCode.trim().toUpperCase()}`;
            const drMatFallback = existingMetaByDrMat.get(drMatKey);
            const obdSourceRec =
              (k ? existingMetaByKey.get(k) : undefined) || existingMetaByDrSoMat.get(drSoMat);
            const prevRec = obdSourceRec || drMatFallback;
            const cleanRec = (k ? cleanMetaByKey.get(k) : undefined) || cleanMetaByDrMat.get(drMatKey);

            const lineObdNo = obdSourceRec?.sapObdNo?.trim() ? obdSourceRec.sapObdNo : '';
            const wasPunchedLine = Boolean(
              obdSourceRec &&
                (obdSourceRec.sapObdNo?.trim() || /SAP\s*PUNCHED|BILLED/i.test(obdSourceRec.status || ''))
            );
            if (wasPunchedLine && obdSourceRec && q > (Number(obdSourceRec.qty) || 0) + 0.001) {
              reObdLinesToClear.push({
                salesOrder: obdSourceRec.salesOrder,
                materialCode: obdSourceRec.materialCode,
                reason: `Demand qty updated (${obdSourceRec.qty} → ${q}) — Re-OBD Ready`,
              });
            }
            const lineStatus = lineObdNo
              ? prevDeducted || (obdSourceRec ? isArchiveDeducted(obdSourceRec) : false)
                ? ('SAP Punched (Deducted)' as const)
                : ('SAP Punched' as const)
              : wasPunchedLine && obdSourceRec
              ? obdSourceRec.status
              : prevDeducted
              ? ('DEDUCTED' as const)
              : ('Planned' as const);

            if (!wasPunchedLine && !existingUnpunchedKeys.has(drSoMat)) {
              const soTxt = String(row.salesOrder || row.partyName || row.drCode || '').trim();
              if (soTxt) addedNewSos.add(soTxt);
            }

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
              status: lineStatus,
              sapObdNo: lineObdNo,
              obdDateIso: lineObdNo ? obdSourceRec?.obdDateIso : undefined,
              obdPunchedAt: lineObdNo ? obdSourceRec?.obdPunchedAt : undefined,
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
              salesman: row.salesman || prevRec?.salesman || cleanRec?.salesman,
              salesManager: row.salesManager || prevRec?.salesManager || cleanRec?.salesManager,
            });
          }
        }
      }

      for (const oldRec of existingForId) {
        const oldWasPunched =
          Boolean(oldRec.sapObdNo?.trim()) || /SAP\s*PUNCHED|BILLED/i.test(oldRec.status || '');
        if (!oldWasPunched) continue;
        const oldKey = `${(oldRec.drCode || '').trim().toUpperCase()}||${normalizeSalesOrderKey(oldRec.salesOrder)}||${normalizeSkuKey(oldRec.materialCode)}`;
        if (!newLineKeySet.has(oldKey)) {
          reObdLinesToClear.push({
            salesOrder: oldRec.salesOrder,
            materialCode: oldRec.materialCode,
            reason: `Order line updated (${oldRec.salesOrder || oldRec.materialCode}) — Re-OBD Ready`,
          });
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
      syncUpdatedDemandsIntoBackups(nextArchive, [matrix.demandId]);

      try {
        const hadAnyPunchedInArchive = existingForId.some(
          (r) => Boolean(r.sapObdNo?.trim()) || /SAP\s*PUNCHED|BILLED/i.test(r.status || '')
        );
        const hadAnyPunchedInLedger = (() => {
          try {
            const raw = localStorage.getItem(SKU_LEDGER_MIRROR_KEY);
            if (!raw) return false;
            const parsed = JSON.parse(raw) as Record<string, SkuLedgerEntry>;
            return Object.values(parsed || {}).some(
              (e) => e && String(e.demandId || '').trim().toUpperCase() === targetIdUp
            );
          } catch {
            return false;
          }
        })();
        if (reObdLinesToClear.length > 0) {
          reObdLinesToClear.forEach((item) => {
            clearVl01nDemandMemoryInExtension(
              matrix.demandId,
              item.salesOrder,
              item.materialCode
            );
          });
          publishVl01nDemandSignal({
            type: 'REOBD_ACTIVE',
            demandId: matrix.demandId,
            vehicleNo: matrix.vehicleNo,
            reason: reObdLinesToClear[0].reason,
          });
        } else if ((hadAnyPunchedInArchive || hadAnyPunchedInLedger) && addedNewSos.size > 0) {
          publishVl01nDemandSignal({
            type: 'NEW_ORDER_ADDED',
            demandId: matrix.demandId,
            vehicleNo: matrix.vehicleNo,
            reason: `Naya Party / Order added (${Array.from(addedNewSos).slice(0, 2).join(', ')})`,
            newSalesOrders: Array.from(addedNewSos),
          });
        }
      } catch {
        // non-blocking extension signal
      }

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
    [pushToast, recordActionUndoSnapshot, syncUpdatedDemandsIntoBackups]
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
    const snapDate = resolvePrimaryArchiveDateIso(snapshot.records) || localDateIso();
    handleActivateWorkspaceDate(snapDate, snapshot.records, { label: snapshot.name });
  };

  const handleLoadBackupSafe = (snapshot: ArchiveBackupSnapshot) => {
    const snapDate = resolvePrimaryArchiveDateIso(snapshot.records) || localDateIso();
    handleActivateWorkspaceDate(snapDate, snapshot.records, {
      label: snapshot.name,
      nextTab: 'demand_archive',
    });
  };

  // NON-DESTRUCTIVE BACKUP MERGE (Preserve active Today / Kal / Backdate planned qty)
  const handleMergeBackup = (snapshot: ArchiveBackupSnapshot, dateIsoFilter?: string) => {
    const normRes = normalizeArchiveRecords(snapshot.records, colorCounterRef.current);
    const candidateRecords = dateIsoFilter
      ? normRes.normalized.filter((r) => normalizeDateIso(r.dateTime) === dateIsoFilter)
      : normRes.normalized;

    if (candidateRecords.length === 0) {
      pushToast(
        'warning',
        'No Matching Backup Rows',
        dateIsoFilter
          ? `${snapshot.name} mein ${dateIsoFilter} date ka koi archived demand nahi mila.`
          : `${snapshot.name} mein koi valid archived rows nahi hain.`
      );
      return;
    }

    const existingDemandIds = new Set(
      archiveRef.current.map((r) => r.demandId.trim().toUpperCase())
    );
    const existingRowKeys = new Set(
      archiveRef.current.map(
        (r) =>
          `${r.demandId.trim().toUpperCase()}||${(r.salesOrder || '').trim().toUpperCase()}||${normalizeSkuKey(r.materialCode)}`
      )
    );

    const recordsToAppend: ArchiveRecord[] = [];
    const addedDemandIds = new Set<string>();
    for (const rec of candidateRecords) {
      const didUp = rec.demandId.trim().toUpperCase();
      if (existingDemandIds.has(didUp)) continue;
      const rk = `${didUp}||${(rec.salesOrder || '').trim().toUpperCase()}||${normalizeSkuKey(rec.materialCode)}`;
      if (existingRowKeys.has(rk)) continue;
      existingRowKeys.add(rk);
      addedDemandIds.add(didUp);
      recordsToAppend.push(rec);
    }

    if (recordsToAppend.length === 0) {
      pushToast(
        'info',
        'Already Present in Archive',
        dateIsoFilter
          ? `${dateIsoFilter} ke saare backup demands pehle se active Archive mein maujood hain.`
          : `Is backup ke saare demands pehle se active Archive mein maujood hain.`
      );
      return;
    }

    const mergedArchive = [...archiveRef.current, ...recordsToAppend];
    archiveRef.current = mergedArchive;
    setArchive(mergedArchive);

    const maxMergedColor = recordsToAppend.reduce(
      (mx, r) => Math.max(mx, Number(extractDigits(r.colorCode)) || 0),
      0
    );
    if (maxMergedColor > colorCounterRef.current) {
      colorCounterRef.current = maxMergedColor;
      setColorCounter(maxMergedColor);
    }

    const addedBags = recordsToAppend.reduce((s, r) => s + (Number(r.qty) || 0), 0);
    appendActivityLog(
      'DEMAND_CREATED',
      `Safe Merge: ${snapshot.name}`,
      `Merged ${addedDemandIds.size} demand(s) / ${addedBags} bags${dateIsoFilter ? ` for ${dateIsoFilter}` : ''} without overwriting active Archive`
    );
    pushToast(
      'success',
      `Safely Merged ${addedDemandIds.size} Demand(s)`,
      `${addedBags} bags active Archive mein add ho gaye — aaj/kal ka chalu planning qty bilkul safe hai.`
    );
  };

  // CLEAR PAST DATES ONLY (Auto-Backup & remove < todayIso while preserving Today & Future/Kal plans)
  const handleClearPastDatesOnly = () => {
    const todayIso = localDateIso();
    const pastRows = archiveRef.current.filter((r) => {
      const iso = normalizeDateIso(r.dateTime);
      return Boolean(iso && iso < todayIso);
    });
    const keptRows = archiveRef.current.filter((r) => {
      const iso = normalizeDateIso(r.dateTime);
      return !iso || iso >= todayIso;
    });

    if (pastRows.length === 0) {
      pushToast(
        'info',
        'No Past-Date Demands',
        'Archive mein koi purane date ka demand nahi hai — saara data Today ya Future planning ka hai.'
      );
      return;
    }

    const pastDemandsCount = new Set(pastRows.map((r) => r.demandId)).size;
    const keptDemandsCount = new Set(keptRows.map((r) => r.demandId)).size;

    setConfirmPrompt({
      title: 'Clear Past Dates Only (Keep Today & Future Plans)',
      message:
        `Pehle poore Archive ka backup snapshot + colour .xlsx download hoga.\n\nUske baad sirf purane dates ke ${pastDemandsCount} demands (${pastRows.length} rows) archive se hatenge, jabki Today & Kal/Future ke ${keptDemandsCount} demands (${keptRows.length} rows) bilkul safe rahenge. Continue?`,
      confirmLabel: 'Backup & Clear Past Dates',
      tone: 'primary',
      onConfirm: () => {
        setConfirmPrompt(null);
        void (async () => {
          await handleCreateBackup();
          archiveRef.current = keptRows;
          setArchive(keptRows);
          const keptIds = new Set(
            keptRows.map((r) => normalizeDemandMetaKey(r.demandId))
          );
          setDemandMeta((prev) => {
            const next: Record<string, DemandLogisticsMeta> = {};
            for (const [k, v] of Object.entries(prev)) {
              if (keptIds.has(normalizeDemandMetaKey(k))) next[k] = v;
            }
            demandMetaRef.current = next;
            return next;
          });
          pushToast(
            'success',
            `Cleared ${pastDemandsCount} Past-Date Demand(s)`,
            `Today & Future ke ${keptDemandsCount} planned demand(s) safe rakhe gaye hain.`
          );
        })();
      },
    });
  };

  // MONTH-END ARCHIVE CLEANUP (EXPORT >N DAYS OLD ROWS TO EXCEL + TRIM FROM LIVE ARCHIVE)
  const handleMonthEndPruneArchive = (olderThanDays: number) => {
    const cutoffIso = localDateIso(new Date(Date.now() - olderThanDays * 86400000));
    const oldRows = archiveRef.current.filter((r) => {
      const iso = normalizeDateIso(r.dateTime);
      return Boolean(iso && iso < cutoffIso);
    });
    if (oldRows.length === 0) {
      pushToast(
        'info',
        `Koi ${olderThanDays}+ Din Purana Data Nahi`,
        `Archive me ${cutoffIso} se pehle ki koi demand nahi mili.`
      );
      return;
    }
    const keptRows = archiveRef.current.filter((r) => {
      const iso = normalizeDateIso(r.dateTime);
      return !iso || iso >= cutoffIso;
    });
    const oldDemandsCount = new Set(oldRows.map((r) => r.demandId)).size;
    const keptDemandsCount = new Set(keptRows.map((r) => r.demandId)).size;
    setConfirmPrompt({
      title: `Month-End Archive Cleanup (>${olderThanDays} Days)`,
      message:
        `Pehle ${oldDemandsCount} purani demands (${oldRows.length} rows, < ${cutoffIso}) ki Excel file download hogi aur backup snapshot save hoga.\n\nUske baad recent ${keptDemandsCount} demands ko safe rakh kar purana data archive se trim kar diya jayega. Continue?`,
      confirmLabel: `Export Excel & Trim >${olderThanDays}d`,
      tone: 'primary',
      onConfirm: () => {
        setConfirmPrompt(null);
        void (async () => {
          const pad = (n: number) => String(n).padStart(2, '0');
          const d = new Date();
          const stampStr = `Trim_${olderThanDays}d_${d.getFullYear()}${pad(d.getMonth() + 1)}${pad(d.getDate())}`;
          await handleCreateBackup();
          await exportArchiveBackupExcel(oldRows, stampStr);
          archiveRef.current = keptRows;
          setArchive(keptRows);
          const keptIds = new Set(keptRows.map((r) => normalizeDemandMetaKey(r.demandId)));
          setDemandMeta((prev) => {
            const next: Record<string, DemandLogisticsMeta> = {};
            for (const [k, v] of Object.entries(prev)) {
              if (keptIds.has(normalizeDemandMetaKey(k))) next[k] = v;
            }
            demandMetaRef.current = next;
            return next;
          });
          setShowBackupModal(false);
          pushToast(
            'success',
            `Trimmed ${oldDemandsCount} Old Demand(s)`,
            `Excel backup downloaded (${stampStr}). Archive me ab ${keptDemandsCount} recent demands bachi hain.`
          );
        })();
      },
    });
  };

  // MULTI-FILE SAP AUTO-DROP SYNC HANDLER (1. FG -> 2. PENDING -> 3. VL06O)
  const handleSyncMultiSapFiles = async (
    items: Array<{ file: File; type: 'fg_stock' | 'pending_orders' | 'billing_obd' }>
  ) => {
    let fgDone = 0;
    let pendingDone = 0;
    let vl06oDone = 0;
    let vl06oAutoPunched = 0;

    for (const item of items) {
      if (item.type === 'fg_stock') {
        await handleImportFgStockFile(item.file);
        fgDone += 1;
      } else if (item.type === 'pending_orders') {
        await processImportedPendingFile(item.file, { fromWatch: true, autoAdjustUndeducted: true });
        pendingDone += 1;
      } else if (item.type === 'billing_obd') {
        try {
          const parsedBilling = await parseSapBillingReportFile(item.file, {
            defaultBagWeightKg: bagWeightRef.current,
            autoConvertMtToBags: watchConfigRef.current.autoConvertMtToBags,
          });
          const recoTodayIso = localDateIso();
          const { combinedArchive: multiRecoArch, backupDemandIds: multiBackupIds } =
            buildCombinedRecoArchiveWithBackups(archiveRef.current, backupsRef.current);
          const rec = reconcileSapBillingAgainstArchive(
            parsedBilling.lines,
            multiRecoArch,
            item.file.name,
            {
              detectedQtyHeader: parsedBilling.detectedQtyHeader,
              detectedSoHeader: parsedBilling.detectedSoHeader,
              detectedObdHeader: parsedBilling.detectedObdHeader,
              detectedMatHeader: parsedBilling.detectedMatHeader,
              recoDateIso: recoTodayIso,
              backupDemandIds: multiBackupIds,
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
                obdDateIso: m.suggestedObdDateIso,
                matchedLineObds: m.matchedLineObds,
                changed:
                  Boolean(m.needsObdUpdate) ||
                  merged !== String(m.existingObdNo || '').trim().toUpperCase(),
              };
            })
            .filter((x) => x.changed)
            .map(({ demandId, obdNo, obdDateIso, matchedLineObds }) => ({
              demandId,
              obdNo,
              obdDateIso,
              matchedLineObds,
            }));

          if (pairsToPunch.length > 0) {
            applyBulkObdRef.current(pairsToPunch, { silent: true });
            vl06oAutoPunched += pairsToPunch.length;
          }

          setLastSapRecoSnapshot({
            id: `sap_drop_${Date.now()}`,
            savedAtIso: new Date().toISOString(),
            source: 'MANUAL',
            fileName: parsedBilling.fileName,
            recoDateIso: recoTodayIso,
            selectedQtyCol: parsedBilling.detectedQtyColIndex,
            autoPunchedCount: pairsToPunch.length,
            autoCreatedCount: 0,
            parsedPayload: {
              lines: parsedBilling.lines,
              fileName: parsedBilling.fileName,
              detectedSoHeader: parsedBilling.detectedSoHeader,
              detectedObdHeader: parsedBilling.detectedObdHeader,
              detectedMatHeader: parsedBilling.detectedMatHeader,
              detectedDrHeader: parsedBilling.detectedDrHeader,
              detectedVehHeader: parsedBilling.detectedVehHeader,
              detectedPartyHeader: parsedBilling.detectedPartyHeader,
              detectedDateHeader: parsedBilling.detectedDateHeader,
              detectedRouteHeader: parsedBilling.detectedRouteHeader,
              detectedAgHeader: parsedBilling.detectedAgHeader,
              detectedPosHeader: parsedBilling.detectedPosHeader,
              detectedPlantHeader: parsedBilling.detectedPlantHeader,
              detectedHeaders: parsedBilling.detectedHeaders,
              qtyColumnOptions: parsedBilling.qtyColumnOptions,
            },
            result: rec,
          });
          vl06oDone += 1;
        } catch (err) {
          pushToast(
            'error',
            `VL06O Parse Error (${item.file.name})`,
            err instanceof Error ? err.message : 'VL06O file parse nahi ho payi.'
          );
        }
      }
    }

    const summaryParts: string[] = [];
    if (fgDone > 0) summaryParts.push(`${fgDone} FG Stock`);
    if (pendingDone > 0) summaryParts.push(`${pendingDone} Pending`);
    if (vl06oDone > 0) {
      summaryParts.push(
        `${vl06oDone} VL06O${vl06oAutoPunched > 0 ? ` (${vl06oAutoPunched} OBD punched)` : ''}`
      );
    }
    if (summaryParts.length > 0) {
      pushToast(
        'success',
        'Multi-File SAP Sync Complete',
        `Sequence me sync complete: ${summaryParts.join(' → ')}.`
      );
      if (vl06oDone > 0) {
        openSapBillingWithTab('date_summary');
      }
    }
  };
  const syncMultiSapFilesRef = useRef(handleSyncMultiSapFiles);
  syncMultiSapFilesRef.current = handleSyncMultiSapFiles;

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
              setPreDemandOverrides({});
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
    syncUpdatedDemandsIntoBackups(nextArchive, [targetId]);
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

  const handleDeleteStaleSapDemands = (demandIds: string[]) => {
    const cleanIds = Array.from(
      new Set(demandIds.map((id) => String(id || '').trim()).filter(Boolean))
    );
    const targetSet = new Set(cleanIds.map((id) => id.toUpperCase()));
    if (targetSet.size === 0) return;

    const curArchive = archiveRef.current;
    const removedRows = curArchive.filter((r) =>
      targetSet.has(r.demandId.trim().toUpperCase())
    );
    const existsInBackups = backupsRef.current.some((bkp) =>
      bkp.records.some((r) => targetSet.has((r.demandId || '').trim().toUpperCase()))
    );
    if (removedRows.length === 0 && !existsInBackups) {
      pushToast('info', 'Nothing to Remove', 'Ye SAP-Auto demands Archive me already remove ho chuki hain.');
      return;
    }

    const removedIds = Array.from(
      new Set([...removedRows.map((r) => r.demandId), ...cleanIds])
    );
    recordActionUndoSnapshot(
      `Remove ${removedIds.length} Absent SAP-Auto Demand(s)`,
      removedIds.slice(0, 3).join(', ')
    );

    const nextArchive = curArchive.filter(
      (r) => !targetSet.has(r.demandId.trim().toUpperCase())
    );
    archiveRef.current = nextArchive;
    setArchive(nextArchive);
    syncUpdatedDemandsIntoBackups(nextArchive, removedIds);

    setDemandMeta((prev) => {
      const hasAny = Object.keys(prev).some((k) => targetSet.has(normalizeDemandMetaKey(k)));
      if (!hasAny) return prev;
      const copy: Record<string, DemandLogisticsMeta> = {};
      for (const [k, v] of Object.entries(prev)) {
        if (!targetSet.has(normalizeDemandMetaKey(k))) copy[k] = v;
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
      targetSet.has(currentMatrix.demandId.trim().toUpperCase())
    ) {
      setCurrentMatrix(null);
      setBaselineMatrix(null);
      setUndoStack([]);
      setHasUnsavedEdits(false);
    }

    appendActivityLog(
      'DEMAND_DELETED',
      `Removed ${removedIds.length} Absent SAP-Auto Demand(s)`,
      `Latest VL06O me absent purani SAP-Auto demands hatayi gayi: ${removedIds.join(', ')}`
    );
    pushToast(
      'success',
      `${removedIds.length} Absent SAP-Auto Demand Removed`,
      `${removedIds.slice(0, 3).join(', ')}${removedIds.length > 3 ? ` +${removedIds.length - 3}` : ''} Archive & Backups se hata di gayi (Undo button se wapas la sakte hain).`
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

  const handleClearQuickInput = (options?: {
    reopenPopup?: boolean;
    focusTarget?: 'focus-vehicle' | 'focus-express';
  }) => {
    clearQuickInputAutoDraft();
    setRestoredAutoDraftAt(null);
    setVehicleNo('');
    setRawParties('');
    setRouteFilter('');
    setPlanMode('ALL');
    setQuickPosCode('');
    setSelectedOrderDates([]);
    setTokenOrderDates({});
    setQuickDemandDate('');
    setPreDemandOverrides({});
    setQuickFreightMode(defaultQuickFreightMode);
    setQuickFreightRate('');
    setQuickDriverContact('');
    setLastUnmatchedTokens([]);
    const clearedSlots = draftSlotsRef.current.map((s, idx) =>
      s.id === activeDraftSlotIdRef.current
        ? { ...makeEmptyDraftSlot(idx + 1, defaultQuickFreightMode), id: s.id, label: s.label }
        : s
    );
    setDraftSlots(clearedSlots);
    persistDraftSlotsNow(clearedSlots, activeDraftSlotIdRef.current);
    const shouldReopenPopup = Boolean(
      options?.reopenPopup ||
        showQuickInputPopupRef.current ||
        quickPopupSessionActiveRef.current ||
        activeTabRef.current !== 'quick_input'
    );
    if (shouldReopenPopup) {
      setQuickPopupSessionActive(true);
      setShowQuickInputPopup(true);
    }
    const focusTarget = options?.focusTarget || 'focus-vehicle';
    pushToast(
      'info',
      shouldReopenPopup ? 'Quick Input Cleared · Popup Ready' : 'Quick Input Cleared',
      'Ready for the next vehicle sequence.'
    );
    if (typeof window !== 'undefined') {
      requestAnimationFrame(() => {
        window.dispatchEvent(
          new CustomEvent('gd-quickinput-action', { detail: { action: focusTarget } })
        );
      });
      window.setTimeout(() => {
        window.dispatchEvent(
          new CustomEvent('gd-quickinput-action', { detail: { action: focusTarget } })
        );
      }, 60);
    }
  };

  // 9. MARK SAP OBD / PUNCHED (supports __CLEAR_OBD__ sentinel for cancelled OBDs)
  const handleConfirmMarkObd = (targetId: string, obdNo: string) => {
    const targetUp = targetId.trim().toUpperCase();
    const prevArchive = archiveRef.current;
    const matchedLines = prevArchive.filter(
      (r) => r.demandId.trim().toUpperCase() === targetUp
    );
    if (matchedLines.length === 0) {
      pushToast('warning', 'Not Found', `Demand ID "${targetId}" was not found in Archive.`);
      return;
    }
    const isClearObd = obdNo.trim() === '__CLEAR_OBD__';
    if (isClearObd) {
      recordActionUndoSnapshot(`Clear / Cancel OBD ${targetId}`, 'Re-OBD Activated');
      let hits = 0;
      const nextArchive = prevArchive.map((rec) => {
        if (rec.demandId.trim().toUpperCase() === targetUp) {
          hits += 1;
          return {
            ...rec,
            status: isArchiveDeducted(rec) ? ('DEDUCTED' as const) : ('Planned' as const),
            sapObdNo: '',
            obdDateIso: undefined,
            obdPunchedAt: undefined,
          };
        }
        return rec;
      });
      archiveRef.current = nextArchive;
      setArchive(nextArchive);
      clearVl01nDemandMemoryInExtension(targetId);
      publishVl01nDemandSignal({
        type: 'REOBD_ACTIVE',
        demandId: targetId,
        vehicleNo: matchedLines[0]?.vehicleNo || '',
        reason: 'OBD Cancelled / Cleared — Re-OBD Ready',
      });
      if (
        currentMatrix &&
        !currentMatrix.isMultiDemand &&
        currentMatrix.demandId.trim().toUpperCase() === targetUp
      ) {
        const rebuilt = buildDemandMatrixFromArchiveIds(nextArchive, [currentMatrix.demandId]);
        if (rebuilt) {
          const enriched = enrichMatrixOrderMetadata(rebuilt, cleanedRef.current, nextArchive);
          setCurrentMatrix(enriched);
          setBaselineMatrix(enriched);
          setUndoStack([]);
          setHasUnsavedEdits(false);
        }
      }
      pushToast(
        'info',
        'OBD Cancelled · Re-OBD Ready',
        `Cleared OBD for ${targetId} (${hits} lines). Bot me Re-OBD auto-activate ho gaya hai.`
      );
      return;
    }

    recordActionUndoSnapshot(`SAP OBD Punch ${targetId}`, `OBD ${obdNo || '—'}`);
    captureShortageIdentityBeforeObd([targetId], prevArchive);
    const todayStampIso = localDateIso();
    const punchedAtNow = new Date().toISOString();
    let hits = 0;
    const nextArchive = prevArchive.map((rec) => {
      if (rec.demandId.trim().toUpperCase() === targetUp) {
        hits += 1;
        const nextObd = obdNo || rec.sapObdNo;
        return {
          ...rec,
          status: isArchiveDeducted(rec) ? ('SAP Punched (Deducted)' as const) : ('SAP Punched' as const),
          sapObdNo: nextObd,
          obdDateIso: nextObd ? rec.obdDateIso || todayStampIso : rec.obdDateIso,
          obdPunchedAt: rec.obdPunchedAt || punchedAtNow,
        };
      }
      return rec;
    });
    archiveRef.current = nextArchive;
    setArchive(nextArchive);
    markDemandsClearedIfCarryForward([targetId]);
    pushToast(
      'success',
      'Marked SAP Punched',
      `Updated ${targetId} (${hits} lines)${obdNo ? ` · OBD ${obdNo}` : ''}.`
    );
  };

  const handleBulkMarkObd = (demandIds: string[], obdNo: string) => {
    const idSet = new Set(demandIds.map((id) => id.trim().toUpperCase()).filter(Boolean));
    if (idSet.size === 0) return;
    const prevArchive = archiveRef.current;
    recordActionUndoSnapshot(
      `Bulk OBD Punch (${idSet.size} demands)`,
      `OBD ${obdNo || '—'}`
    );
    captureShortageIdentityBeforeObd(demandIds, prevArchive);
    const todayStampIso = localDateIso();
    const punchedAtNow = new Date().toISOString();
    let hits = 0;
    const nextArchive = prevArchive.map((rec) => {
      if (idSet.has(rec.demandId.trim().toUpperCase())) {
        hits += 1;
        const nextObd = obdNo || rec.sapObdNo;
        return {
          ...rec,
          status: isArchiveDeducted(rec) ? ('SAP Punched (Deducted)' as const) : ('SAP Punched' as const),
          sapObdNo: nextObd,
          obdDateIso: nextObd ? rec.obdDateIso || todayStampIso : rec.obdDateIso,
          obdPunchedAt: rec.obdPunchedAt || punchedAtNow,
        };
      }
      return rec;
    });
    archiveRef.current = nextArchive;
    setArchive(nextArchive);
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
      } · Tab Bar ${norm.tabBarSize.toUpperCase()} (${norm.tabBarLayout}) · Page ${norm.workspaceWidth.toUpperCase()} default ban gaya hai.`
    );
  };

  const handleApplyDefaultDisplaySize = () => {
    const norm = normalizeDisplaySizeSettings(defaultDisplaySize);
    setDisplaySize(norm);
    saveDisplaySize(norm);
    pushToast(
      'info',
      'Restored Saved Default Size',
      `Restored your saved default display fit (${norm.uiScalePct}% zoom).`
    );
  };

  const handleApplyDisplaySizeAndClose = () => {
    const norm = normalizeDisplaySizeSettings(displaySize);
    setDisplaySize(norm);
    saveDisplaySize(norm);
    applyThemeToDocument(appThemeId, tableDensity, norm);
    setShowSizePopover(false);
    setShowCustomizeTabsPopover(false);
    pushToast(
      'success',
      'Display & UI Applied',
      `UI ${norm.uiScalePct}% · Tab ${norm.tabButtonFontPx}px · Sidebar ${norm.sidebarTabFontPx}px · Btn ${norm.uiBtnFontPx}px · Table ${norm.tableFontPx}px saved.`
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
      'UI 100%, Sidebar 248px, Tab Bar Std (36px), Standard Sub-Windows aur 1600px Page Width restore ho gaya.'
    );
  };

  const handleApplyLaptopComfort = useCallback(() => {
    const laptop = { ...LAPTOP_COMFORT_DISPLAY_SIZE };
    setDisplaySize(laptop);
    saveDisplaySize(laptop);
    setTableDensity('comfortable');
    saveTableDensity('comfortable');
    pushToast(
      'success',
      'Laptop Comfort Fit Applied',
      'Saare table rows, buttons, inputs aur sidebar 1366px/1440px laptop screen ke liye comfortable set ho gaye.'
    );
  }, []);

  const handleApplyMobileFit = useCallback(() => {
    const mobilePreset: DisplaySizeSettings = normalizeDisplaySizeSettings({
      ...ACTUAL_NATIVE_DISPLAY_SIZE,
      uiScalePct: 85,
      headerCompact: true,
      tabBarLayout: 'hidden',
      subWindowSize: 'fullscreen',
      workspaceWidth: 'full',
      hideAllKbdBadges: true,
    });
    setDisplaySize(mobilePreset);
    saveDisplaySize(mobilePreset);
    setTableDensity('compact');
    saveTableDensity('compact');
    pushToast(
      'success',
      'Mobile Screen Fit (85%) Applied',
      'Chhoti mobile screen ke liye 85% Zoom, Compact Tables aur Fullscreen Modals set ho gaye.'
    );
  }, []);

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

  const startTabBarResizeDrag = (e: React.MouseEvent<HTMLDivElement>) => {
    e.preventDefault();
    const startY = e.clientY;
    const baseDisplaySize = displaySize;
    const startH = baseDisplaySize.tabBarHeightPx || 36;
    let latestH = startH;
    let rafId = 0;

    const resolveSizeForHeight = (h: number): TabBarSizeMode =>
      h <= 32 ? 'compact' : h >= 44 ? 'large' : 'normal';

    const applyHeightUi = (h: number) => {
      setDisplaySize((prev) =>
        normalizeDisplaySizeSettings({
          ...prev,
          tabBarLayout: prev.tabBarLayout === 'hidden' ? 'scroll' : prev.tabBarLayout,
          tabBarHeightPx: h,
          tabBarSize: resolveSizeForHeight(h),
        })
      );
    };

    const onMove = (ev: MouseEvent) => {
      latestH = Math.min(64, Math.max(28, Math.round(startH + (ev.clientY - startY))));
      if (!rafId) {
        rafId = window.requestAnimationFrame(() => {
          rafId = 0;
          applyHeightUi(latestH);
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
        tabBarLayout: baseDisplaySize.tabBarLayout === 'hidden' ? 'scroll' : baseDisplaySize.tabBarLayout,
        tabBarHeightPx: latestH,
        tabBarSize: resolveSizeForHeight(latestH),
      });
      setDisplaySize(finalSettings);
      saveDisplaySize(finalSettings);
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
      window.removeEventListener('blur', onUp);
      document.body.style.cursor = '';
    };
    document.body.style.cursor = 'row-resize';
    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
    window.addEventListener('blur', onUp);
  };

  const handleMoveTabOrder = (tabId: SheetTabId, delta: -1 | 1) => {
    const ids = orderedNavItems.map((t) => t.id);
    const idx = ids.indexOf(tabId);
    const target = idx + delta;
    if (idx < 0 || target < 0 || target >= ids.length) return;
    const copy = [...ids];
    const [moved] = copy.splice(idx, 1);
    copy.splice(target, 0, moved);
    handleChangeDisplaySize({ ...displaySize, tabOrder: copy });
  };

  const handleToggleTabVisibility = (tabId: SheetTabId) => {
    if (tabId === 'quick_input') return;
    const nextHidden = new Set(displaySize.hiddenTabs || []);
    if (nextHidden.has(tabId)) nextHidden.delete(tabId);
    else nextHidden.add(tabId);
    handleChangeDisplaySize({ ...displaySize, hiddenTabs: Array.from(nextHidden) });
  };

  const isActualNativeDisplaySize =
    isDisplaySizeEqual(displaySize, ACTUAL_NATIVE_DISPLAY_SIZE) &&
    tableDensity === 'comfortable';

  const isDefaultDisplaySizeMatch = isDisplaySizeEqual(displaySize, defaultDisplaySize);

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

  const applyManualToRealSoAutoLink = useCallback(
    (
      baseArchive: ArchiveRecord[],
      baseCleaned: CleanedOrderRow[],
      sourceLabel: string,
      opts?: { onlyDemandId?: string }
    ) => {
      const res = autoLinkManualRecordsToRealSapSos({
        archive: baseArchive,
        cleanedData: baseCleaned,
        onlyDemandId: opts?.onlyDemandId,
      });
      if (res.linkedCount > 0) {
        if (
          currentMatrix &&
          !currentMatrix.isMultiDemand &&
          res.affectedDemandIds.includes(currentMatrix.demandId.trim().toUpperCase())
        ) {
          const rebuilt = buildDemandMatrixFromArchiveIds(res.updatedArchive, [
            currentMatrix.demandId,
          ]);
          const enriched = rebuilt
            ? enrichMatrixOrderMetadata(rebuilt, res.updatedCleaned, res.updatedArchive)
            : null;
          if (enriched) {
            setCurrentMatrix(enriched);
            setBaselineMatrix(enriched);
            setUndoStack([]);
            setHasUnsavedEdits(false);
          }
        }
        const previewPairs = res.linkedEvents
          .slice(0, 3)
          .map((ev) => `${ev.partyName || ev.drCode} → SO ${ev.newSalesOrder}`)
          .join(', ');
        appendActivityLog(
          'DEMAND_EDITED',
          `Auto-Linked ${res.linkedCount} Manual Line(s) to Real SAP SO`,
          `${sourceLabel}: ${previewPairs}${res.linkedEvents.length > 3 ? ` (+${res.linkedEvents.length - 3} more)` : ''}`
        );
        pushToast(
          'success',
          `${res.linkedCount} Manual Order → Real SAP SO Linked`,
          `${previewPairs}${res.linkedEvents.length > 3 ? ` +${res.linkedEvents.length - 3} more` : ''} — SAP SO auto-linked & VA05 qty deducted.`
        );
      }
      return res;
    },
    [appendActivityLog, currentMatrix, pushToast]
  );

  const handleConfirmPasteVa05Rows = (payload: {
    pastedRows: CleanedOrderRow[];
    modeLabel: string;
  }) => {
    const mergeRes = mergePastedPendingRows(cleanedRef.current, payload.pastedRows);
    const linkRes = applyManualToRealSoAutoLink(
      archiveRef.current,
      mergeRes.mergedCleaned,
      'VA05 Paste'
    );
    cleanedRef.current = linkRes.updatedCleaned;
    setCleanedData(linkRes.updatedCleaned);
    if (linkRes.linkedCount > 0) {
      archiveRef.current = linkRes.updatedArchive;
      setArchive(linkRes.updatedArchive);
    }
    const parts: string[] = [];
    if (mergeRes.addedCount > 0) parts.push(`+${mergeRes.addedCount} new`);
    if (mergeRes.updatedCount > 0) parts.push(`${mergeRes.updatedCount} qty updated`);
    if (mergeRes.skippedDuplicateCount > 0) parts.push(`${mergeRes.skippedDuplicateCount} unchanged`);
    if (linkRes.linkedCount > 0) parts.push(`${linkRes.linkedCount} Manual SO linked`);
    const summary = parts.length > 0 ? parts.join(' · ') : `${payload.pastedRows.length} rows processed`;
    appendActivityLog(
      'PENDING_UPLOADED',
      `VA05 Rows Pasted (${payload.modeLabel})`,
      `${summary} (+${mergeRes.addedQty.toLocaleString()} bags).`
    );
    pushToast(
      'success',
      'VA05 Rows Merged',
      `${summary} (+${mergeRes.addedQty.toLocaleString()} bags).`
    );
  };

  const handleAutoLinkCurrentDemandManualSos = () => {
    if (!currentMatrix || currentMatrix.isMultiDemand) return;
    const res = applyManualToRealSoAutoLink(
      archiveRef.current,
      cleanedRef.current,
      'Demand Gate Auto-Link',
      { onlyDemandId: currentMatrix.demandId }
    );
    if (res.linkedCount > 0) {
      archiveRef.current = res.updatedArchive;
      cleanedRef.current = res.updatedCleaned;
      setArchive(res.updatedArchive);
      setCleanedData(res.updatedCleaned);
    } else {
      pushToast(
        'info',
        'No Matching Real SO in VA05 Yet',
        'Abhi current Cleaned Data me matching real SAP SO nahi mila. Naya VA05 row "Paste VA05 Row" se paste karein ya file re-sync karein.'
      );
    }
  };

  const handleSyncReducedVa05Impacts = (impacts: Va05DemandImpact[]) => {
    if (!currentMatrix || currentMatrix.isMultiDemand) return;
    const updates: Array<{ rowIndex: number; prodKey: string; newQty: number }> = [];
    for (const imp of impacts) {
      if (imp.kind !== 'VA05_QTY_REDUCED' || imp.va05Qty === undefined) continue;
      const targetSku = normalizeSkuKey(imp.materialCode || imp.productDescription || '');
      const prod = currentMatrix.products.find(
        (p) => normalizeSkuKey(p.materialCode || p.productDescription || '') === targetSku
      );
      if (!prod) continue;
      updates.push({
        rowIndex: imp.rowIndex,
        prodKey: prod.key,
        newQty: Math.max(0, Math.round(imp.va05Qty)),
      });
    }
    if (updates.length === 0) return;
    handleBatchQuantityUpdates(updates);
    pushToast(
      'success',
      'VA05 Reduced Qty Synced',
      `Updated ${updates.length} SKU line(s) on ${currentMatrix.colorCode} to match latest VA05 open qty.`
    );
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
          const linkedAfterReconcile = applyManualToRealSoAutoLink(
            updatedArchive,
            updatedCleaned,
            options?.fromWatch ? 'VA05 Watch Auto-Sync' : 'VA05 Re-Import'
          );
          cleanedRef.current = linkedAfterReconcile.updatedCleaned;
          setCleanedData(linkedAfterReconcile.updatedCleaned);
          archiveRef.current = linkedAfterReconcile.updatedArchive;
          setArchive(linkedAfterReconcile.updatedArchive);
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
        const linkedFresh = applyManualToRealSoAutoLink(
          currentArchive,
          rows,
          options?.fromWatch ? 'VA05 Watch Sync' : 'VA05 Import'
        );
        cleanedRef.current = linkedFresh.updatedCleaned;
        setCleanedData(linkedFresh.updatedCleaned);
        if (linkedFresh.linkedCount > 0) {
          archiveRef.current = linkedFresh.updatedArchive;
          setArchive(linkedFresh.updatedArchive);
        }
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
    (
      pairs: Array<{
        demandId: string;
        obdNo: string;
        obdDateIso?: string;
        matchedLineObds?: SapBillingMatchedLineObd[];
      }>,
      opts?: { silent?: boolean }
    ) => void
  >(() => undefined);
  const applyPrintedBillsRef = useRef<
    (
      entries: Array<{
        billNo: string;
        obdNo?: string;
        salesOrder?: string;
        demandId?: string;
        partyName?: string;
        at?: string;
      }>,
      opts?: { silent?: boolean }
    ) => number
  >(() => 0);
  const createDemandsFromSapRef = useRef<
    (
      groups: Array<{
        vehicleNo: string;
        route: string;
        demandDateIso: string;
        rows: SapBillingExcelLine[];
      }>,
      opts?: { openDemandView?: boolean; silent?: boolean }
    ) => number
  >(() => 0);

  const runWatchFolderScan = useCallback(
    async (isManualTrigger = false, scanOptions?: { includeSeenBilling?: boolean }) => {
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
            const billingRecovery =
              seenKind === 'billing_obd' &&
              (Boolean(scanOptions?.includeSeenBilling) ||
                (!lastSapRecoSnapshotRef.current &&
                  ((cfg.mode === 'BOTH' && cfg.autoSyncBillingObd) || cfg.mode === 'BILLING_ONLY') &&
                  !cfg.skipExistingOnStart));
            if (!manualRecovery && !billingRecovery) {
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
              (((cfg.mode === 'BOTH' && cfg.autoSyncBillingObd) ||
                cfg.mode === 'BILLING_ONLY' ||
                Boolean(scanOptions?.includeSeenBilling)) &&
                detectedType === 'billing_obd');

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
                : !scanOptions?.includeSeenBilling && Boolean(lastSapRecoSnapshotRef.current);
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
              // SAP Billing / OBD / Dispatch & Sales Register auto-punch + auto-create missing demands
              const hadPrevReco = Boolean(lastSapRecoSnapshotRef.current);
              const parsedBilling = await parseSapBillingReportFile(latest.file, {
                defaultBagWeightKg: bagWeightRef.current,
                autoConvertMtToBags: cfg.autoConvertMtToBags,
              });
              if (scanEpoch !== watchEpochRef.current) return 0;
              const watchTodayIso = localDateIso();
              const prevWatchPlantOverride =
                normalizePlantCode(
                  lastSapRecoSnapshotRef.current?.vl06oPlantOverride ||
                    lastSapRecoSnapshotRef.current?.result?.vl06oPlantOverride
                ) || undefined;
              const { combinedArchive: watchRecoArch, backupDemandIds: watchBackupIds } =
                buildCombinedRecoArchiveWithBackups(archiveRef.current, backupsRef.current);
              const rec = reconcileSapBillingAgainstArchive(
                parsedBilling.lines,
                watchRecoArch,
                latest.entry.name,
                {
                  detectedQtyHeader: parsedBilling.detectedQtyHeader,
                  detectedSoHeader: parsedBilling.detectedSoHeader,
                  detectedObdHeader: parsedBilling.detectedObdHeader,
                  detectedMatHeader: parsedBilling.detectedMatHeader,
                  recoDateIso: watchTodayIso,
                  vl06oPlantOverride: prevWatchPlantOverride,
                  backupDemandIds: watchBackupIds,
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
                    obdDateIso: m.suggestedObdDateIso,
                    matchedLineObds: m.matchedLineObds,
                    changed:
                      Boolean(m.needsObdUpdate) ||
                      merged !== String(m.existingObdNo || '').trim().toUpperCase(),
                  };
                })
                .filter((x) => x.changed)
                .map(({ demandId, obdNo, obdDateIso, matchedLineObds }) => ({
                  demandId,
                  obdNo,
                  obdDateIso,
                  matchedLineObds,
                }));

              if (pairsToPunch.length > 0) {
                applyBulkObdRef.current(pairsToPunch, { silent: true });
              }

              let autoCreatedDemandCount = 0;
              let autoCreatedBagsCount = 0;
              if (cfg.autoCreateDemandsFromWatchBilling && rec.unmatchedSapRows.length > 0) {
                const effectiveUnmatched = rec.vl06oPlantOverride
                  ? rec.unmatchedSapRows.map((r) => ({
                      ...r,
                      plantCode: normalizePlantCode(r.plantCode) || rec.vl06oPlantOverride,
                    }))
                  : rec.unmatchedSapRows;
                const candidateGroups = buildUnmatchedSapDemandGroups({
                  unmatchedRows: effectiveUnmatched,
                  groupBy: 'VEHICLE_TRIP_WISE',
                  cleanedData: cleanedRef.current,
                  archive: watchRecoArch,
                  historicalObdNos: getHistoricalObdNosFromBackups(),
                  skipOlderDatesThanIso: watchTodayIso,
                  partyRouteMaster: opsConfigRef.current.partyRouteMaster || [],
                  defaultBagWeightKg: bagWeightRef.current,
                }).filter((g) => g.totalBags > 0);
                if (candidateGroups.length > 0) {
                  autoCreatedBagsCount = candidateGroups.reduce(
                    (s, g) => s + (Number(g.totalBags) || 0),
                    0
                  );
                  autoCreatedDemandCount = createDemandsFromSapRef.current(
                    candidateGroups.map((g) => ({
                      vehicleNo: g.vehicleNo,
                      route: g.route,
                      demandDateIso: g.docDateIso || watchTodayIso,
                      rows: g.rows,
                    })),
                    { openDemandView: false, silent: true }
                  );
                }
              }

              const watchSavedIso = new Date().toISOString();
              setLastSapRecoSnapshot({
                id: `sap_watch_${Date.now()}`,
                savedAtIso: watchSavedIso,
                source: 'WATCH',
                fileName: parsedBilling.fileName,
                recoDateIso: watchTodayIso,
                selectedQtyCol: parsedBilling.detectedQtyColIndex,
                vl06oPlantOverride: rec.vl06oPlantOverride,
                autoPunchedCount: pairsToPunch.length,
                autoCreatedCount: autoCreatedDemandCount,
                parsedPayload: {
                  lines: parsedBilling.lines,
                  fileName: parsedBilling.fileName,
                  detectedSoHeader: parsedBilling.detectedSoHeader,
                  detectedObdHeader: parsedBilling.detectedObdHeader,
                  detectedMatHeader: parsedBilling.detectedMatHeader,
                  detectedDrHeader: parsedBilling.detectedDrHeader,
                  detectedVehHeader: parsedBilling.detectedVehHeader,
                  detectedPartyHeader: parsedBilling.detectedPartyHeader,
                  detectedDateHeader: parsedBilling.detectedDateHeader,
                  detectedRouteHeader: parsedBilling.detectedRouteHeader,
                  detectedAgHeader: parsedBilling.detectedAgHeader,
                  detectedPosHeader: parsedBilling.detectedPosHeader,
                  detectedPlantHeader: parsedBilling.detectedPlantHeader,
                  detectedHeaders: parsedBilling.detectedHeaders,
                  qtyColumnOptions: parsedBilling.qtyColumnOptions,
                },
                result: rec,
              });

              seenMap[latest.sig] = {
                ts: Date.now(),
                kind: 'billing_obd',
                hash: latest.contentHash,
                name: latest.entry.name,
              };
              saveProcessedWatchSignatures(seenMap);
              watchErrorRetryRef.current.delete(latest.sig);

              const mismatchNote =
                rec.mismatches.length > 0
                  ? ` · ${rec.mismatches.length} Qty Mismatch detected`
                  : '';
              const kalExcludedNote =
                (rec.earlierDateUnmatchedBags || 0) > 0
                  ? ` · ${rec.earlierDateUnmatchedBags} Kal bags excluded`
                  : '';

              if (pairsToPunch.length > 0 || autoCreatedDemandCount > 0) {
                const parts: string[] = [];
                if (pairsToPunch.length > 0) {
                  parts.push(`${pairsToPunch.length} demand(s) OBD Punched`);
                }
                if (autoCreatedDemandCount > 0) {
                  parts.push(
                    `${autoCreatedDemandCount} missing demand(s) auto-created (${autoCreatedBagsCount} bags)`
                  );
                }
                const summary = parts.join(' + ');
                appendWatchLogEntry({
                  fileName: latest.entry.name,
                  detectedType: 'billing_obd',
                  status: 'imported',
                  message: `${summary} from ${parsedBilling.lines.length} register rows${mismatchNote}${kalExcludedNote}. Result saved in VL06O Match tab.`,
                });
                pushToastRef.current(
                  rec.mismatches.length > 0 ? 'warning' : 'success',
                  'Dispatch / Billing Register Auto-Synced',
                  `Watch synced "${latest.entry.name}" — ${summary}${mismatchNote}. Header/Quick Input mein "VL06O Result" button se 1-click mein result dekhein.`
                );
                return 1;
              } else {
                appendWatchLogEntry({
                  fileName: latest.entry.name,
                  detectedType: 'billing_obd',
                  status: 'imported',
                  message: `Loaded ${parsedBilling.lines.length} register rows — ${rec.demandMatches.length} demand(s) matched, ${rec.unmatchedSapRows.length} unmatched${
                    rec.mismatches.length > 0 ? ` (${rec.mismatches.length} qty mismatch)` : ''
                  }${kalExcludedNote}. Result saved in VL06O Reco tab.`,
                });
                if (isManualTrigger || scanOptions?.includeSeenBilling || !hadPrevReco) {
                  pushToastRef.current(
                    rec.mismatches.length > 0 ? 'warning' : 'success',
                    'VL06O Reconciliation Loaded',
                    `Watch synced "${latest.entry.name}" — ${rec.demandMatches.length} matched, ${rec.mismatches.length} diff, ${rec.unmatchedSapRows.length} unmatched rows VL06O Reco tab mein ready hain.`
                  );
                }
                return 1;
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

  const handleSyncWatchVl06o = async () => {
    if (watchBackend === 'unsupported_file_protocol' || watchBackend === 'unsupported_browser') {
      setShowWatchFolderModal(true);
      return;
    }
    if (watchBackend === 'electron') {
      if (!watchConfigRef.current.electronFolderPath) {
        await handlePickWatchFolder();
      }
      if (watchConfigRef.current.electronFolderPath) {
        await runWatchFolderScan(true, { includeSeenBilling: true });
      }
      return;
    }
    if (watchBackend === 'browser_fsa') {
      if (!watchBrowserDirHandleRef.current) {
        await handlePickWatchFolder();
        if (watchBrowserDirHandleRef.current) {
          await runWatchFolderScan(true, { includeSeenBilling: true });
        }
        return;
      }
      const permitted = await ensureBrowserDirPermission(watchBrowserDirHandleRef.current, true);
      if (!permitted) {
        setWatchNeedsPermissionResume(true);
        pushToast('warning', 'Permission Needed', 'Watch folder access allow karein taaki VL06O file load ho sake.');
        return;
      }
      setWatchNeedsPermissionResume(false);
      await runWatchFolderScan(true, { includeSeenBilling: true });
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

  const handleQuickSendAndCopyQueue = async () => {
    try {
      let ledger: Record<string, SkuLedgerEntry> = {};
      try {
        const raw = localStorage.getItem(SKU_LEDGER_MIRROR_KEY);
        if (raw) {
          const parsed = JSON.parse(raw);
          if (parsed && typeof parsed === 'object') ledger = parsed as Record<string, SkuLedgerEntry>;
        }
      } catch {
        // ignore storage errors
      }
      const focusId =
        currentMatrix && !currentMatrix.isMultiDemand ? currentMatrix.demandId : undefined;
      const base = buildFioriVl01nQueuePayload({
        scope: 'today_and_pending',
        focusDemandId: focusId,
        currentMatrix,
        archive,
        cleanedData,
        materialSlocs: opsConfig.materialSlocs,
        demandMeta: demandMetaRef.current,
      });
      const filtered = applySkuLedgerToQueuePayload(base, ledger, true);
      const finalPayload =
        filtered.payload.trucks.length > 0 ? filtered.payload : base;
      if (finalPayload.trucks.length === 0) {
        pushToast(
          'warning',
          'No Pending Demands for Queue',
          'Aaj ya pending me koi unpunched SO demand nahi mila.'
        );
        return;
      }
      publishVl01nQueueToExtension(finalPayload, true);
      const json = JSON.stringify(finalPayload, null, 2);
      const copied = await copyTextToClipboard(json, 'VL01N Bot Queue (Today + Pending)');
      const totalOrders = finalPayload.trucks.reduce((s, t) => s + t.orders.length, 0);
      const totalBags =
        Math.round(
          finalPayload.trucks.reduce(
            (s, t) => s + t.orders.reduce((so, o) => so + o.totalQty, 0),
            0
          ) * 100
        ) / 100;
      setQuickQueueCopied(true);
      setTimeout(() => setQuickQueueCopied(false), 2200);
      pushToast(
        'success',
        copied ? 'Queue Sent & Copied!' : 'Queue Sent to Extension!',
        `${finalPayload.trucks.length} demand(s) · ${totalOrders} OBD job(s) · ${totalBags} bags${
          focusId ? ` (Active: ${focusId})` : ''
        }. Purane pending demands dropdown me safe rahenge.`
      );
    } catch {
      pushToast('error', 'Queue Send Failed', 'Queue taiyar karne me problem aayi — dubara try karein.');
    }
  };

  const handleRunRowWiseBackToBack = (targetDemandIds: string[], targetSalesOrders: string[]) => {
    try {
      const wantDids = Array.from(
        new Set(targetDemandIds.map((d) => String(d || '').trim()).filter(Boolean))
      );
      if (wantDids.length === 0) {
        pushToast(
          'warning',
          'No Pending Row-Wise Orders',
          'Filtered Row-Wise sheet me koi pending unpunched OBD order nahi mila.'
        );
        return;
      }
      let ledger: Record<string, SkuLedgerEntry> = {};
      try {
        const raw = localStorage.getItem(SKU_LEDGER_MIRROR_KEY);
        if (raw) {
          const parsed = JSON.parse(raw);
          if (parsed && typeof parsed === 'object') ledger = parsed as Record<string, SkuLedgerEntry>;
        }
      } catch {
        // ignore storage errors
      }
      const base = buildFioriVl01nQueuePayload({
        scope: 'pending_all',
        selectedDemandIds: wantDids,
        focusDemandId: wantDids[0],
        currentMatrix,
        archive,
        cleanedData,
        materialSlocs: opsConfig.materialSlocs,
        demandMeta: demandMetaRef.current,
      });
      const soFilterSet = new Set(
        targetSalesOrders.map((s) => normalizeSalesOrderKey(s)).filter(Boolean)
      );
      const filteredTrucksPayload =
        soFilterSet.size > 0
          ? {
              ...base,
              trucks: base.trucks
                .map((tr) => ({
                  ...tr,
                  orders: tr.orders.filter((ord) =>
                    soFilterSet.has(normalizeSalesOrderKey(ord.salesOrder))
                  ),
                }))
                .filter((tr) => tr.orders.length > 0),
            }
          : base;
      const ledgerFiltered = applySkuLedgerToQueuePayload(filteredTrucksPayload, ledger, true);
      const finalPayload =
        ledgerFiltered.payload.trucks.length > 0 ? ledgerFiltered.payload : filteredTrucksPayload;
      if (finalPayload.trucks.length === 0) {
        pushToast(
          'warning',
          'Sabhi Filtered Orders Complete',
          'Is Row-Wise filter ke sabhi pending Sales Orders ka OBD pehle hi punch ho chuka hai.'
        );
        return;
      }
      const multiTruck = finalPayload.trucks.length > 1;
      const payloadWithAutoNext = {
        ...finalPayload,
        autoContinueTruck: multiTruck ? true : undefined,
      };
      publishVl01nQueueToExtension(payloadWithAutoNext, true);
      if (multiTruck) {
        window.postMessage(
          {
            source: 'GD_APP_QUEUE',
            action: 'SET_AUTO_NEXT_TRUCK',
            enabled: true,
          },
          window.location.origin
        );
      }
      setTimeout(() => {
        window.postMessage(
          { source: 'GD_APP_QUEUE', action: 'REMOTE_START_AUTORUN' },
          window.location.origin
        );
      }, 240);
      const totalOrders = finalPayload.trucks.reduce((s, t) => s + t.orders.length, 0);
      const totalBags =
        Math.round(
          finalPayload.trucks.reduce(
            (s, t) => s + t.orders.reduce((so, o) => so + o.totalQty, 0),
            0
          ) * 100
        ) / 100;
      pushToast(
        'success',
        multiTruck ? 'Back-to-Back Multi-Truck OBD Started!' : 'Row-Wise OBD Auto-Run Started!',
        `${finalPayload.trucks.length} truck(s) · ${totalOrders} OBD job(s) · ${totalBags} bags SAP VL01N par back-to-back chal rahe hain (OBD auto-sync active).`
      );
    } catch {
      pushToast(
        'error',
        'Back-to-Back Launch Failed',
        'Row-Wise queue start karne me problem aayi — SAP VL01N tab khula hone ki pushti karein.'
      );
    }
  };

  const handleApplyBulkObdMatches = (
    pairs: Array<{
      demandId: string;
      obdNo: string;
      obdDateIso?: string;
      matchedLineObds?: SapBillingMatchedLineObd[];
    }>,
    opts?: { silent?: boolean }
  ) => {
    const map = new Map<
      string,
      {
        obdNo: string;
        obdDateIso?: string;
        matchedLineObds?: SapBillingMatchedLineObd[];
      }
    >();
    for (const p of pairs) {
      map.set(p.demandId.trim().toUpperCase(), {
        obdNo: p.obdNo.trim().toUpperCase(),
        obdDateIso: normalizeDateIso(p.obdDateIso),
        matchedLineObds: p.matchedLineObds,
      });
    }
    if (map.size === 0) return;

    const normDoc = (val: string | undefined) => {
      const up = String(val || '').trim().toUpperCase();
      if (!up) return '';
      return /^\d+$/.test(up) ? up.replace(/^0+/, '') || '0' : up;
    };
    const splitObdTokens = (raw: string | undefined): string[] =>
      String(raw || '')
        .split(/[,;\s/]+/)
        .map((t) => t.trim().toUpperCase())
        .filter(Boolean);

    // Track which demands in this VL06O batch legitimately claim each OBD so previously
    // mis-punched cross-truck OBDs are cleanly replaced instead of concatenated.
    const obdClaimedByDemands = new Map<string, Set<string>>();
    for (const [didKey, ent] of map.entries()) {
      const allToks = [
        ...splitObdTokens(ent.obdNo),
        ...(ent.matchedLineObds || []).flatMap((m) => splitObdTokens(m.obdNo)),
      ];
      for (const tok of allToks) {
        const nk = normDoc(tok) || tok;
        let set = obdClaimedByDemands.get(nk);
        if (!set) {
          set = new Set<string>();
          obdClaimedByDemands.set(nk, set);
        }
        set.add(didKey);
      }
    }
    const stripReassignedStaleObds = (existingRaw: string | undefined, ownDemandIdKey: string): string => {
      const kept = splitObdTokens(existingRaw).filter((tok) => {
        const nk = normDoc(tok) || tok;
        const claimants = obdClaimedByDemands.get(nk);
        if (!claimants || claimants.size === 0) return true;
        return claimants.has(ownDemandIdKey);
      });
      return kept.join(', ');
    };
    const normDr = (val: string | undefined) => {
      let up = String(val || '')
        .trim()
        .toUpperCase()
        .replace(/^(DR|AG|POS)[-\s:_]*/i, '')
        .replace(/[\s-]+/g, '');
      if (!up || up === 'MANUAL' || up === 'NODR' || up === 'NA' || up === '-') return '';
      if (/^\d+$/.test(up)) up = up.replace(/^0+/, '') || '0';
      return up;
    };

    const fallbackSnapPlant = normalizePlantCode(
      lastSapRecoSnapshotRef.current?.vl06oPlantOverride ||
        lastSapRecoSnapshotRef.current?.result?.vl06oPlantOverride
    );
    const autoPlantItems: SapBillingPlantSyncItem[] = [];

    const todayStampIso = localDateIso();
    let updatedLines = 0;
    const baseArchiveWithBackups = ensureArchiveContainsBackupDemands(
      archiveRef.current,
      Array.from(map.keys())
    );
    const nextArchive = baseArchiveWithBackups.map((rec) => {
      const recDemandKey = rec.demandId.trim().toUpperCase();
      const entry = map.get(recDemandKey);
      if (!entry || !entry.obdNo) return rec;
      const cleanedExistingObd = stripReassignedStaleObds(rec.sapObdNo, recDemandKey);

      // When per-line VL06O matches are supplied (e.g. 3 of 5 agencies got OBDs now, 2 pending for 1 hr later),
      // stamp ONLY the matched agency lines and leave unbilled lines cleanly open!
      if (entry.matchedLineObds && entry.matchedLineObds.length > 0) {
        const isPlaceholderSo = (v: string) =>
          !v || v === 'MANUAL-ORD' || v === 'MANUAL' || v === 'NO-SO' || v === 'NA' || v === '-';
        const recSo = isPlaceholderSo(normDoc(rec.salesOrder)) ? '' : normDoc(rec.salesOrder);
        const recDr = normDr(rec.drCode) || normDr(rec.agNo);
        const recMat = normalizeSkuKey(rec.materialCode);
        const lineHits = entry.matchedLineObds.filter((ml) => {
          const mlSo = isPlaceholderSo(normDoc(ml.salesOrder)) ? '' : normDoc(ml.salesOrder);
          const mlDr = normDr(ml.drCode);
          const mlMat = normalizeSkuKey(ml.materialCode);
          if (mlMat && recMat && mlMat !== recMat) return false;
          if (mlSo && recSo && mlSo === recSo) return true;
          if (mlDr && recDr && mlDr === recDr) return true;
          return !mlSo && !mlDr;
        });
        if (lineHits.length === 0) {
          return rec;
        }
        updatedLines += 1;
        const lineObdJoined = lineHits.reduce((acc, h) => mergeObdStrings(acc, h.obdNo), '');
        const mergedObd = mergeObdStrings(cleanedExistingObd, lineObdJoined);
        const hitDate =
          lineHits
            .map((h) => normalizeDateIso(h.obdDateIso))
            .filter(Boolean)
            .sort()
            .pop() ||
          entry.obdDateIso ||
          rec.obdDateIso ||
          todayStampIso;
        const hitPlant =
          lineHits.map((h) => normalizePlantCode(h.plantCode)).find(Boolean) || fallbackSnapPlant;
        if (hitPlant) {
          autoPlantItems.push({
            demandId: rec.demandId,
            salesOrder: rec.salesOrder,
            drCode: rec.drCode,
            materialCode: rec.materialCode,
            plantCode: hitPlant,
          });
        }
        const stampedPunchedAt =
          rec.obdPunchedAt ||
          (hitDate && hitDate < todayStampIso ? `${hitDate}T23:59:59` : new Date().toISOString());
        return {
          ...rec,
          status: isArchiveDeducted(rec) ? ('SAP Punched (Deducted)' as const) : ('SAP Punched' as const),
          sapObdNo: mergedObd || lineObdJoined || entry.obdNo,
          obdDateIso: hitDate,
          obdPunchedAt: stampedPunchedAt,
          plantCode: hitPlant || rec.plantCode,
        };
      }

      updatedLines += 1;
      const mergedObd = mergeObdStrings(cleanedExistingObd, entry.obdNo);
      const effectiveObdDate = entry.obdDateIso || rec.obdDateIso || todayStampIso;
      const stampedPunchedAt =
        rec.obdPunchedAt ||
        (effectiveObdDate && effectiveObdDate < todayStampIso
          ? `${effectiveObdDate}T23:59:59`
          : new Date().toISOString());
      if (fallbackSnapPlant) {
        autoPlantItems.push({
          demandId: rec.demandId,
          salesOrder: rec.salesOrder,
          drCode: rec.drCode,
          materialCode: rec.materialCode,
          plantCode: fallbackSnapPlant,
        });
      }
      return {
        ...rec,
        status: isArchiveDeducted(rec) ? ('SAP Punched (Deducted)' as const) : ('SAP Punched' as const),
        sapObdNo: mergedObd || entry.obdNo,
        obdDateIso: effectiveObdDate,
        obdPunchedAt: stampedPunchedAt,
        plantCode: fallbackSnapPlant || rec.plantCode,
      };
    });
    if (updatedLines > 0) {
      captureShortageIdentityBeforeObd(Array.from(map.keys()), archiveRef.current);
      recordActionUndoSnapshot(
        `VL06O Matched OBD (${map.size} Demand)`,
        `${updatedLines} line(s) par OBD stamp hua`
      );
    }
    archiveRef.current = nextArchive;
    setArchive(nextArchive);
    syncUpdatedDemandsIntoBackups(nextArchive, Array.from(map.keys()));
    if (
      updatedLines > 0 &&
      currentMatrix &&
      !currentMatrix.isMultiDemand &&
      !hasUnsavedEdits &&
      map.has(currentMatrix.demandId.trim().toUpperCase())
    ) {
      const rebuilt = buildDemandMatrixFromArchiveIds(nextArchive, [currentMatrix.demandId]);
      if (rebuilt) {
        const nextMat = enrichMatrixOrderMetadata(rebuilt, cleanedRef.current, nextArchive);
        setCurrentMatrix(nextMat);
        setBaselineMatrix(nextMat);
      }
    }
    if (autoPlantItems.length > 0) {
      handleSyncSapPlantsFromVl06o(autoPlantItems, { skipUndo: true, silent: true, skipArchive: true });
    }
    markDemandsClearedIfCarryForward(Array.from(map.keys()));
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

  const handleApplyPrintedBills = (
    entries: Array<{
      billNo: string;
      obdNo?: string;
      salesOrder?: string;
      demandId?: string;
      partyName?: string;
      at?: string;
    }>,
    opts?: { silent?: boolean }
  ): number => {
    if (!Array.isArray(entries) || entries.length === 0) return 0;
    const normDoc = (raw: string | undefined) => {
      const s = String(raw || '').trim().toUpperCase().replace(/\s+/g, '');
      if (!s) return '';
      return /^\d+$/.test(s) ? s.replace(/^0+/, '') || '0' : s;
    };
    const normParty = (raw: string | undefined) =>
      String(raw || '').trim().toUpperCase().replace(/[^A-Z0-9]+/g, '');
    const mergeBills = (prev: string | undefined, add: string) => {
      const toks = new Set(
        String(prev || '')
          .split(/[,;\s/]+/)
          .map((t) => t.trim().toUpperCase())
          .filter(Boolean)
      );
      toks.add(add.trim().toUpperCase());
      return Array.from(toks).join(', ');
    };

    try {
      localStorage.setItem('gd_bill_print_synced_bills_v1', JSON.stringify(entries.slice(-500)));
    } catch {
      // ignore storage errors
    }

    const touchedDemands = new Set<string>();
    let updatedLines = 0;
    const baseArchive = archiveRef.current;
    const nextArchive = baseArchive.map((rec) => {
      const recObds = new Set(
        String(rec.sapObdNo || '')
          .split(/[,;\s/]+/)
          .map((t) => normDoc(t))
          .filter(Boolean)
      );
      const recSo = normDoc(rec.salesOrder);
      const recDid = String(rec.demandId || '').trim().toUpperCase();
      const recParty = normParty(rec.partyName);

      const matchedBills: Array<{ billNo: string; at?: string }> = [];
      for (const ent of entries) {
        const bNo = String(ent?.billNo || '').trim().toUpperCase();
        if (!bNo) continue;
        const eDid = String(ent?.demandId || '').trim().toUpperCase();
        const eObd = normDoc(ent?.obdNo);
        const eSo = normDoc(ent?.salesOrder);
        const eParty = normParty(ent?.partyName);
        const hitByDid = Boolean(eDid && recDid && eDid === recDid);
        const hitByObd = Boolean(eObd && recObds.has(eObd));
        const hitBySo = Boolean(eSo && recSo && eSo === recSo);
        const hitByPartyToday =
          !hitByDid &&
          !hitByObd &&
          !hitBySo &&
          Boolean(eParty && recParty && eParty === recParty && recObds.size > 0);
        if (hitByDid || hitByObd || hitBySo || hitByPartyToday) {
          matchedBills.push({ billNo: bNo, at: ent?.at });
        }
      }
      if (matchedBills.length === 0) return rec;

      let nextBillStr = String(rec.sapBillNo || '').trim();
      let changed = false;
      for (const mb of matchedBills) {
        const merged = mergeBills(nextBillStr, mb.billNo);
        if (merged !== nextBillStr) {
          nextBillStr = merged;
          changed = true;
        }
      }
      if (!changed) return rec;
      updatedLines += 1;
      if (recDid) touchedDemands.add(recDid);
      return {
        ...rec,
        sapBillNo: nextBillStr,
        billPrintedAt: rec.billPrintedAt || matchedBills[matchedBills.length - 1]?.at || new Date().toISOString(),
      };
    });

    if (updatedLines > 0) {
      archiveRef.current = nextArchive;
      setArchive(nextArchive);
      syncUpdatedDemandsIntoBackups(nextArchive, Array.from(touchedDemands));
      if (!opts?.silent) {
        pushToast(
          'success',
          `Billing Bot Synced (${touchedDemands.size} Demand)`,
          `${updatedLines} line(s) par Printed Bill No update ho gaya.`
        );
      }
    }
    return updatedLines;
  };
  applyPrintedBillsRef.current = handleApplyPrintedBills;

  const handleMarkUnbilledCarryForward = (demandIds: string[], reason?: string) => {
    const cleanIds = Array.from(new Set(demandIds.map((id) => id.trim()).filter(Boolean)));
    if (cleanIds.length === 0) return;
    recordActionUndoSnapshot(
      `Carry-Forward ${cleanIds.length} Unbilled Demand(s)`,
      reason || 'VL06O Next-Day Rollover'
    );
    setDemandMeta((prev) => {
      const next = { ...prev };
      for (const did of cleanIds) {
        const canonicalKey = normalizeDemandMetaKey(did) || did;
        const existing = getDemandMetaEntry(next, canonicalKey);
        const origLine = archiveRef.current.find(
          (r) => r.demandId.trim().toUpperCase() === did.trim().toUpperCase()
        );
        const origDate = normalizeDateIso(origLine?.dateTime) || localDateIso();
        next[canonicalKey] = {
          driverName: existing?.driverName || '',
          driverMobile: existing?.driverMobile || '',
          transporterName: existing?.transporterName || '',
          lrChallanNo: existing?.lrChallanNo || '',
          truckCapacityMt: existing?.truckCapacityMt || 0,
          ...(existing || {}),
          carryForwardStatus: 'POSTPONED_HOLD',
          postponedFromDate: existing?.postponedFromDate || origDate,
          carryForwardReason:
            reason || existing?.carryForwardReason || 'Unbilled Today — Carry Forward to Next Day',
        };
      }
      demandMetaRef.current = next;
      return next;
    });
    pushToast(
      'warning',
      `${cleanIds.length} Demand(s) Marked Carry-Forward`,
      'Aaj unbilled demands ko Next-Day Carry-Forward queue me move kar diya gaya.'
    );
  };

  const handleMergeSapRowsIntoDemand = (
    demandId: string,
    rows: SapBillingExcelLine[],
    opts?: { openDemandView?: boolean; silent?: boolean }
  ): boolean => {
    if (!demandId || rows.length === 0) return false;
    const baseArchiveWithDemand = ensureArchiveContainsBackupDemands(archiveRef.current, [demandId]);
    const mergeRes = mergeSapRowsIntoExistingDemand({
      archive: baseArchiveWithDemand,
      demandId,
      rows,
      cleanedData: cleanedRef.current,
      partyRouteMaster: opsConfigRef.current.partyRouteMaster || [],
    });
    if (mergeRes.updatedExistingLines === 0 && mergeRes.addedNewLines === 0) {
      if (!opts?.silent) {
        pushToast('warning', 'No Lines Updated', `Demand ${demandId} me koi matching line nahi mili.`);
      }
      return false;
    }
    recordActionUndoSnapshot(
      `VL06O Merge OBD → ${demandId}`,
      `${mergeRes.updatedExistingLines} existing updated, ${mergeRes.addedNewLines} added`
    );
    archiveRef.current = mergeRes.nextArchive;
    setArchive(mergeRes.nextArchive);
    syncUpdatedDemandsIntoBackups(mergeRes.nextArchive, [demandId]);
    const mergePlantItems: SapBillingPlantSyncItem[] = rows
      .filter((r) => Boolean(normalizePlantCode(r.plantCode)))
      .map((r) => ({
        demandId,
        salesOrder: r.salesOrder,
        drCode: r.drCode,
        materialCode: r.materialCode,
        plantCode: normalizePlantCode(r.plantCode),
      }));
    if (mergePlantItems.length > 0) {
      handleSyncSapPlantsFromVl06o(mergePlantItems, { skipUndo: true, silent: true, skipArchive: true });
    }
    markDemandsClearedIfCarryForward([demandId]);

    const summaryNote = [
      mergeRes.updatedExistingLines > 0
        ? `${mergeRes.updatedExistingLines} purani agency line par OBD mark`
        : '',
      mergeRes.addedNewLines > 0 ? `${mergeRes.addedNewLines} nayi line add` : '',
    ]
      .filter(Boolean)
      .join(' · ');

    appendActivityLog(
      'OBD_PUNCHED',
      `Merged VL06O → ${demandId}`,
      `${summaryNote}${mergeRes.mergedObdNos.length > 0 ? ` (OBD: ${mergeRes.mergedObdNos.join(', ')})` : ''}`
    );
    if (!opts?.silent) {
      pushToast(
        'success',
        `Purani Demand ${demandId} Update Hui`,
        `Duplicate demand banaye bina ${summaryNote}${mergeRes.mergedObdNos.length > 0 ? ` · OBD ${mergeRes.mergedObdNos.join(', ')}` : ''}.`
      );
    }
    if (opts?.openDemandView) {
      handleLoadSingleDemand(demandId);
      setShowSapBillingModal(false);
    }
    return true;
  };

  const handleCreateDemandsFromSap = (
    groups: Array<{
      vehicleNo: string;
      route: string;
      demandDateIso: string;
      rows: SapBillingExcelLine[];
    }>,
    opts?: { openDemandView?: boolean; silent?: boolean }
  ): number => {
    if (groups.length === 0) return 0;

    // Duplicate-Demand Guard: if a group's agencies ALREADY exist in an earlier demand on the same vehicle,
    // automatically merge & mark OBD into that existing demand instead of creating a duplicate demand!
    let workingArchive = archiveRef.current;
    const { combinedArchive: matchSearchArchive } = buildCombinedRecoArchiveWithBackups(
      workingArchive,
      backupsRef.current
    );
    const mergedDemandIds: string[] = [];
    let mergedLinesTotal = 0;
    let mergedAddedLinesTotal = 0;
    const trulyNewGroups: typeof groups = [];

    for (const g of groups) {
      const existingHit = findMatchingExistingDemandForSapGroup({
        archive: matchSearchArchive,
        vehicleNo: g.vehicleNo,
        docDateIso: g.demandDateIso,
        rows: g.rows,
      });
      if (existingHit && existingHit.matchedAgencyCount > 0) {
        workingArchive = ensureArchiveContainsBackupDemands(workingArchive, [existingHit.demandId]);
        const res = mergeSapRowsIntoExistingDemand({
          archive: workingArchive,
          demandId: existingHit.demandId,
          rows: g.rows,
          cleanedData: cleanedRef.current,
          partyRouteMaster: opsConfigRef.current.partyRouteMaster || [],
        });
        if (res.updatedExistingLines > 0 || res.addedNewLines > 0) {
          workingArchive = res.nextArchive;
          mergedDemandIds.push(existingHit.demandId);
          mergedLinesTotal += res.updatedExistingLines;
          mergedAddedLinesTotal += res.addedNewLines;
          continue;
        }
      }
      trulyNewGroups.push(g);
    }

    if (trulyNewGroups.length === 0) {
      if (mergedDemandIds.length > 0) {
        recordActionUndoSnapshot(
          `VL06O OBD Merge (${mergedDemandIds.length} Demand)`,
          `Existing ${mergedDemandIds.slice(0, 3).join(', ')} me ${mergedLinesTotal} lines OBD mark`
        );
        archiveRef.current = workingArchive;
        setArchive(workingArchive);
        syncUpdatedDemandsIntoBackups(workingArchive, mergedDemandIds);
        const mergedOnlyPlants: SapBillingPlantSyncItem[] = groups
          .flatMap((g) => g.rows)
          .filter((r) => Boolean(normalizePlantCode(r.plantCode)))
          .map((r) => ({
            salesOrder: r.salesOrder,
            drCode: r.drCode,
            materialCode: r.materialCode,
            plantCode: normalizePlantCode(r.plantCode),
          }));
        if (mergedOnlyPlants.length > 0) {
          handleSyncSapPlantsFromVl06o(mergedOnlyPlants, { skipUndo: true, silent: true, skipArchive: true });
        }
        markDemandsClearedIfCarryForward(mergedDemandIds);
        appendActivityLog(
          'OBD_PUNCHED',
          `VL06O Auto-Merged into Existing (${mergedDemandIds.length})`,
          `Duplicate demand roka gaya — ${mergedDemandIds.join(', ')} me ${mergedLinesTotal} existing agency lines OBD mark hui${mergedAddedLinesTotal > 0 ? ` + ${mergedAddedLinesTotal} nayi line` : ''}`
        );
        if (!opts?.silent) {
          pushToast(
            'success',
            `Purani Demand Me OBD Update (${mergedDemandIds.length})`,
            `Naya duplicate demand nahi banaya — ${mergedDemandIds.join(', ')} me ${mergedLinesTotal} existing agency lines par OBD mark ho gaya. (Undo button se wapas kar sakte hain)`
          );
        }
        if (opts?.openDemandView) {
          handleLoadSingleDemand(mergedDemandIds[mergedDemandIds.length - 1]);
          setShowSapBillingModal(false);
        }
        return mergedDemandIds.length;
      }
      return 0;
    }

    const createdRes = createDemandsFromSapBillingGroups({
      groups: trulyNewGroups,
      cleanedData: cleanedRef.current,
      archive: workingArchive,
      historicalObdNos: getHistoricalObdNosFromBackups(),
      partyRouteMaster: opsConfigRef.current.partyRouteMaster || [],
      colorCounter: colorCounterRef.current,
    });
    if (createdRes.createdDemands.length === 0) {
      if (mergedDemandIds.length > 0) {
        recordActionUndoSnapshot(
          `VL06O OBD Merge (${mergedDemandIds.length} Demand)`,
          `Existing ${mergedDemandIds.slice(0, 3).join(', ')} me ${mergedLinesTotal} lines OBD mark`
        );
        archiveRef.current = workingArchive;
        setArchive(workingArchive);
        syncUpdatedDemandsIntoBackups(workingArchive, mergedDemandIds);
        markDemandsClearedIfCarryForward(mergedDemandIds);
        appendActivityLog(
          'OBD_PUNCHED',
          `VL06O Auto-Merged into Existing (${mergedDemandIds.length})`,
          `Duplicate demand roka gaya — ${mergedDemandIds.join(', ')} me ${mergedLinesTotal} existing agency lines OBD mark hui${mergedAddedLinesTotal > 0 ? ` + ${mergedAddedLinesTotal} nayi line` : ''}`
        );
        if (!opts?.silent) {
          pushToast(
            'success',
            `Purani Demand Me OBD Update (${mergedDemandIds.length})`,
            `${mergedDemandIds.join(', ')} me ${mergedLinesTotal} agency lines par OBD mark ho gaya.`
          );
        }
        return mergedDemandIds.length;
      }
      if (!opts?.silent) {
        pushToast(
          'warning',
          'No Valid SAP Lines',
          'Selected unmatched SAP groups me positive billed qty nahi mili.'
        );
      }
      return 0;
    }

    const newArchiveLines = createdRes.createdDemands.flatMap((d) =>
      tagArchiveRecordsWithBatch(d.archiveRecords)
    );
    const totalBagsCreated = newArchiveLines.reduce((s, r) => s + (Number(r.qty) || 0), 0);
    const createdIdsPreview = createdRes.createdDemands.map((d) => d.matrix.demandId);
    recordActionUndoSnapshot(
      `VL06O Created ${createdRes.createdDemands.length} Demand(s)`,
      `${totalBagsCreated} bags · ${createdIdsPreview.slice(0, 3).join(', ')}${
        createdIdsPreview.length > 3 ? ` +${createdIdsPreview.length - 3}` : ''
      }`
    );

    const nextArchive = [...workingArchive, ...newArchiveLines];
    archiveRef.current = nextArchive;
    setArchive(nextArchive);
    if (mergedDemandIds.length > 0) {
      syncUpdatedDemandsIntoBackups(nextArchive, mergedDemandIds);
    }
    const createdPlantItems: SapBillingPlantSyncItem[] = groups
      .flatMap((g) => g.rows)
      .filter((r) => Boolean(normalizePlantCode(r.plantCode)))
      .map((r) => ({
        salesOrder: r.salesOrder,
        drCode: r.drCode,
        materialCode: r.materialCode,
        plantCode: normalizePlantCode(r.plantCode),
      }));
    if (createdPlantItems.length > 0) {
      handleSyncSapPlantsFromVl06o(createdPlantItems, { skipUndo: true, silent: true, skipArchive: true });
    }
    if (mergedDemandIds.length > 0) {
      markDemandsClearedIfCarryForward(mergedDemandIds);
      appendActivityLog(
        'OBD_PUNCHED',
        `VL06O Auto-Merged into Existing (${mergedDemandIds.length})`,
        `Duplicate demand roka gaya — ${mergedDemandIds.join(', ')} me ${mergedLinesTotal} existing agency lines OBD mark hui${mergedAddedLinesTotal > 0 ? ` + ${mergedAddedLinesTotal} nayi line` : ''}`
      );
    }
    colorCounterRef.current = createdRes.nextColorCounter;
    setColorCounter(createdRes.nextColorCounter);

    for (const d of createdRes.createdDemands) {
      seedDemandMetaFromVehicle(d.matrix.demandId, d.matrix.vehicleNo, d.archiveRecords);
      recordVehicleNoInDirectory(d.matrix.vehicleNo, d.matrix.route);
    }

    const lastCreated = createdRes.createdDemands[createdRes.createdDemands.length - 1];
    if (lastCreated) {
      const enriched = enrichMatrixOrderMetadata(
        lastCreated.matrix,
        cleanedRef.current,
        nextArchive
      );
      setCurrentMatrix(enriched);
      setBaselineMatrix(enriched);
      setUndoStack([]);
      setHasUnsavedEdits(false);
    }

    appendActivityLog(
      'DEMAND_CREATED',
      `Direct SAP Demands (${createdRes.createdDemands.length})`,
      `Created ${createdRes.createdDemands.length} SAP Punched demand(s) (${totalBagsCreated} bags) directly from SAP Register`
    );
    if (!opts?.silent) {
      const mergePrefix =
        mergedDemandIds.length > 0
          ? `${mergedDemandIds.length} purani demand me OBD merge hua + `
          : '';
      pushToast(
        'success',
        `${createdRes.createdDemands.length} Demand(s) Created from SAP`,
        `${mergePrefix}${totalBagsCreated} bags SAP Punched save hue. Galti se bana ho to upar Undo button se 1 click me wapas karein.`
      );
    }
    if (opts?.openDemandView) {
      setShowSapBillingModal(false);
      setActiveTab('demand_view');
    }
    return createdRes.createdDemands.length + mergedDemandIds.length;
  };
  createDemandsFromSapRef.current = handleCreateDemandsFromSap;

  const handleMergeMultipleDemands = (
    demandIds: string[],
    opts?: { openAfter?: boolean; preferredMasterDemandId?: string }
  ) => {
    const cleanIds = Array.from(new Set(demandIds.map((id) => id.trim()).filter(Boolean)));
    if (cleanIds.length < 2) {
      pushToast('info', 'Select 2+ Demands', 'Merge karne ke liye kam se kam 2 demands select karein.');
      return;
    }

    const executeMerge = () => {
      const mergeRes = mergeMultipleDemandsInArchive({
        archive: archiveRef.current,
        demandMeta: demandMetaRef.current,
        targetDemandIds: cleanIds,
        preferredMasterDemandId: opts?.preferredMasterDemandId,
      });
      if (!mergeRes) {
        pushToast('warning', 'Merge Not Possible', 'Selected demands Archive me nahi mile.');
        return;
      }

      recordActionUndoSnapshot(
        `Merge ${mergeRes.mergedDemandIds.length} Demands -> ${mergeRes.masterDemandId}`,
        `${mergeRes.masterVehicleNo} · ${mergeRes.totalBags} bags (${mergeRes.mergedDemandIds.join(' + ')})`
      );

      archiveRef.current = mergeRes.nextArchive;
      setArchive(mergeRes.nextArchive);
      demandMetaRef.current = mergeRes.nextDemandMeta;
      setDemandMeta(mergeRes.nextDemandMeta);

      const mergedSetUp = new Set(mergeRes.mergedDemandIds.map((id) => id.toUpperCase()));
      const shouldReloadMatrix =
        Boolean(opts?.openAfter) ||
        Boolean(currentMatrix && mergedSetUp.has(currentMatrix.demandId.trim().toUpperCase()));
      if (shouldReloadMatrix) {
        const rebuilt = buildDemandMatrixFromArchiveIds(mergeRes.nextArchive, [
          mergeRes.masterDemandId,
        ]);
        if (rebuilt) {
          const enriched = enrichMatrixOrderMetadata(
            rebuilt,
            cleanedRef.current,
            mergeRes.nextArchive
          );
          setCurrentMatrix(enriched);
          setBaselineMatrix(enriched);
          setUndoStack([]);
          setHasUnsavedEdits(false);
          if (opts?.openAfter) setActiveTab('demand_view');
        }
      }

      appendActivityLog(
        'DEMAND_EDITED',
        `Merged ${mergeRes.mergedDemandIds.length} Demands -> ${mergeRes.masterDemandId}`,
        `Vehicle ${mergeRes.masterVehicleNo} · Total ${mergeRes.totalBags} bags unified from ${mergeRes.mergedDemandIds.join(', ')}`
      );
      pushToast(
        'success',
        `${mergeRes.mergedDemandIds.length} Demands Merged -> ${mergeRes.masterDemandId}`,
        `Gaadi ${mergeRes.masterVehicleNo} ki ${mergeRes.totalBags} bags ek hi demand me aa gayi. Galti se merge hua ho to Undo button se wapas alag karein.`
      );
    };

    const hasLocked = cleanIds.some((id) => isDemandIdLocked(id));
    if (hasLocked) {
      runWithSupervisorPin(
        `Merge ${cleanIds.length} Demands`,
        'Day-Close locked demand(s) ko merge karne ke liye Supervisor PIN darj karein.',
        executeMerge
      );
    } else {
      executeMerge();
    }
  };

  // Sync authoritative Plant Code from SAP VL06O -> Archive, Pending Orders (cleanedData), and Active Matrix
  const handleSyncSapPlantsFromVl06o = (
    items: SapBillingPlantSyncItem[],
    opts?: { skipUndo?: boolean; silent?: boolean; skipArchive?: boolean }
  ) => {
    if (!items || items.length === 0) return;

    const byComposite = new Map<string, string>();
    const byDidSoSku = new Map<string, string>();
    const byDidDrSku = new Map<string, string>();
    const bySoSku = new Map<string, string>();
    const byDrSku = new Map<string, string>();
    const didPlantSets = new Map<string, Set<string>>();
    const soPlantSets = new Map<string, Set<string>>();
    const touchedDemands = new Set<string>();

    for (const raw of items) {
      const targetPlant = normalizePlantCode(raw.plantCode);
      if (!targetPlant) continue;
      const did = (raw.demandId || '').trim().toUpperCase();
      const so = (raw.salesOrder || '').trim().toUpperCase();
      const dr = (raw.drCode || '').trim().toUpperCase();
      const sku = normalizeSkuKey(raw.materialCode || '');

      if (did) {
        touchedDemands.add(did);
        const set = didPlantSets.get(did) || new Set<string>();
        set.add(targetPlant);
        didPlantSets.set(did, set);
      }
      if (so) {
        const set = soPlantSets.get(so) || new Set<string>();
        set.add(targetPlant);
        soPlantSets.set(so, set);
      }
      byComposite.set(`${did}||${so}||${dr}||${sku}`, targetPlant);
      if (did && so && sku) byDidSoSku.set(`${did}||${so}||${sku}`, targetPlant);
      if (did && dr && sku) byDidDrSku.set(`${did}||${dr}||${sku}`, targetPlant);
      if (so && sku) bySoSku.set(`${so}||${sku}`, targetPlant);
      if (dr && sku) byDrSku.set(`${dr}||${sku}`, targetPlant);
    }

    const bySingleDid = new Map<string, string>();
    for (const [did, set] of didPlantSets.entries()) {
      if (set.size === 1) bySingleDid.set(did, Array.from(set)[0]);
    }
    const bySingleSo = new Map<string, string>();
    for (const [so, set] of soPlantSets.entries()) {
      if (set.size === 1) bySingleSo.set(so, Array.from(set)[0]);
    }

    const resolveTargetForArchive = (rec: ArchiveRecord): string => {
      const did = rec.demandId.trim().toUpperCase();
      const so = (rec.salesOrder || '').trim().toUpperCase();
      const dr = (rec.drCode || '').trim().toUpperCase();
      const sku = normalizeSkuKey(rec.materialCode);
      return (
        byComposite.get(`${did}||${so}||${dr}||${sku}`) ||
        (did && so && sku ? byDidSoSku.get(`${did}||${so}||${sku}`) : '') ||
        (did && dr && sku ? byDidDrSku.get(`${did}||${dr}||${sku}`) : '') ||
        (so && sku ? bySoSku.get(`${so}||${sku}`) : '') ||
        (so ? bySingleSo.get(so) : '') ||
        (dr && sku ? byDrSku.get(`${dr}||${sku}`) : '') ||
        (did ? bySingleDid.get(did) : '') ||
        ''
      );
    };

    const resolveTargetForCleaned = (row: CleanedOrderRow): string => {
      const so = (row.salesOrder || '').trim().toUpperCase();
      const dr = (row.drCode || '').trim().toUpperCase();
      const sku = normalizeSkuKey(row.productCode);
      return (
        (so && sku ? bySoSku.get(`${so}||${sku}`) : '') ||
        (so ? bySingleSo.get(so) : '') ||
        (dr && sku ? byDrSku.get(`${dr}||${sku}`) : '') ||
        ''
      );
    };

    let archiveUpdatedCount = 0;
    const prevArchive = opts?.skipArchive
      ? archiveRef.current
      : ensureArchiveContainsBackupDemands(archiveRef.current, Array.from(touchedDemands));
    const nextArchive = opts?.skipArchive
      ? prevArchive
      : prevArchive.map((rec) => {
          const targetPlant = resolveTargetForArchive(rec);
          if (!targetPlant) return rec;
          const currentPlant = normalizePlantCode(rec.plantCode);
          if (currentPlant === targetPlant) return rec;
          archiveUpdatedCount += 1;
          return {
            ...rec,
            plantCode: targetPlant,
          };
        });

    let cleanedUpdatedCount = 0;
    const prevCleaned = cleanedRef.current;
    const nextCleaned = prevCleaned.map((row) => {
      const targetPlant = resolveTargetForCleaned(row);
      if (!targetPlant) return row;
      const currentPlant = normalizePlantCode(row.plantCode);
      if (currentPlant === targetPlant) return row;
      cleanedUpdatedCount += 1;
      return {
        ...row,
        plantCode: targetPlant,
      };
    });

    if (archiveUpdatedCount === 0 && cleanedUpdatedCount === 0 && !opts?.skipArchive) {
      return;
    }

    if (!opts?.skipUndo && (archiveUpdatedCount > 0 || cleanedUpdatedCount > 0)) {
      recordActionUndoSnapshot(
        `Sync VL06O Plant (${touchedDemands.size || items.length} lines)`,
        `${archiveUpdatedCount} demand line, ${cleanedUpdatedCount} pending order updated`
      );
    }

    if (archiveUpdatedCount > 0 && !opts?.skipArchive) {
      archiveRef.current = nextArchive;
      setArchive(nextArchive);
      syncUpdatedDemandsIntoBackups(nextArchive, Array.from(touchedDemands));
    }
    if (cleanedUpdatedCount > 0) {
      cleanedRef.current = nextCleaned;
      setCleanedData(nextCleaned);
    }

    // Refresh active matrix so Demand View Header & Row Plant pills immediately show synced Plant (e.g. 2100)
    if (currentMatrix) {
      if (!currentMatrix.isMultiDemand) {
        const openDid = currentMatrix.demandId.trim().toUpperCase();
        const matrixTouched =
          touchedDemands.has(openDid) ||
          currentMatrix.rows.some(
            (r) =>
              Boolean(bySingleSo.get((r.salesOrder || '').trim().toUpperCase())) ||
              Object.keys(r.quantities || {}).some((prodKey) => {
                const so = (r.salesOrder || '').trim().toUpperCase();
                const dr = (r.drCode || '').trim().toUpperCase();
                const sku = normalizeSkuKey(prodKey);
                return Boolean(
                  (so && bySoSku.get(`${so}||${sku}`)) || (dr && byDrSku.get(`${dr}||${sku}`))
                );
              })
          );
        if (matrixTouched) {
          const rebuilt = buildDemandMatrixFromArchiveIds(nextArchive, [currentMatrix.demandId]);
          const enriched = rebuilt
            ? enrichMatrixOrderMetadata(rebuilt, nextCleaned, nextArchive)
            : null;
          if (enriched) {
            setCurrentMatrix(enriched);
            setBaselineMatrix(enriched);
            setUndoStack([]);
            setHasUnsavedEdits(false);
          }
        }
      } else {
        const patchedRows = currentMatrix.rows.map((r) => {
          const so = (r.salesOrder || '').trim().toUpperCase();
          const dr = (r.drCode || '').trim().toUpperCase();
          const nextPlantCodes = { ...(r.plantCodes || {}) };
          let rowPlant = r.plantCode;
          let changed = false;
          for (const prod of currentMatrix.products) {
            const sku = normalizeSkuKey(prod.materialCode || prod.key);
            const target =
              (so && sku ? bySoSku.get(`${so}||${sku}`) : '') ||
              (so ? bySingleSo.get(so) : '') ||
              (dr && sku ? byDrSku.get(`${dr}||${sku}`) : '') ||
              '';
            if (target && normalizePlantCode(nextPlantCodes[prod.key]) !== target) {
              nextPlantCodes[prod.key] = target;
              rowPlant = target;
              changed = true;
            }
          }
          return changed ? { ...r, plantCode: rowPlant, plantCodes: nextPlantCodes } : r;
        });
        const enriched = enrichMatrixOrderMetadata(
          { ...currentMatrix, rows: patchedRows },
          nextCleaned,
          nextArchive
        );
        setCurrentMatrix(enriched);
        setBaselineMatrix(enriched);
      }
    }

    // Re-sync persisted VL06O snapshot against updated archive so 360° Full Reco & badges reflect 0 plant gaps immediately
    const snap = lastSapRecoSnapshotRef.current;
    if (snap && (archiveUpdatedCount > 0 || cleanedUpdatedCount > 0) && !opts?.skipArchive) {
      const chosenOpt = snap.parsedPayload.qtyColumnOptions.find(
        (o) => o.colIndex === snap.selectedQtyCol
      );
      const adjustedLines =
        snap.selectedQtyCol >= 0
          ? snap.parsedPayload.lines.map((ln) => ({
              ...ln,
              billedQty: ln.numericByCol ? ln.numericByCol[snap.selectedQtyCol] ?? 0 : ln.billedQty,
            }))
          : snap.parsedPayload.lines;
      const snapPlant =
        normalizePlantCode(snap.vl06oPlantOverride || snap.result?.vl06oPlantOverride) || undefined;
      const { combinedArchive: plantRecoArch, backupDemandIds: plantBackupIds } =
        buildCombinedRecoArchiveWithBackups(nextArchive, backupsRef.current);
      const nextRec = reconcileSapBillingAgainstArchive(
        adjustedLines,
        plantRecoArch,
        snap.fileName || snap.parsedPayload.fileName,
        {
          detectedQtyHeader: chosenOpt?.header || '',
          detectedSoHeader: snap.parsedPayload.detectedSoHeader,
          detectedObdHeader: snap.parsedPayload.detectedObdHeader,
          detectedMatHeader: snap.parsedPayload.detectedMatHeader,
          recoDateIso: snap.recoDateIso || localDateIso(),
          vl06oPlantOverride: snapPlant,
          backupDemandIds: plantBackupIds,
        }
      );
      setLastSapRecoSnapshot({
        ...snap,
        vl06oPlantOverride: snapPlant,
        result: nextRec,
      });
    }

    if (!opts?.silent && (archiveUpdatedCount > 0 || cleanedUpdatedCount > 0)) {
      appendActivityLog(
        'OBD_PUNCHED',
        `VL06O Plant Synced`,
        `Updated ${archiveUpdatedCount} archive demand line(s) and ${cleanedUpdatedCount} pending order row(s) to SAP VL06O Plant`
      );
      pushToast(
        'success',
        'VL06O Plant Synced',
        `${archiveUpdatedCount} Demand line(s) aur ${cleanedUpdatedCount} Pending Order row(s) ko SAP VL06O Plant par update kar diya gaya — MIS & 360° Reco updated!`
      );
    }
  };

  // Sync partial billed qty from VL06O Reconciler -> Archive, CleanedData, and Active Matrix
  const handleSyncSapMismatchQty = (items: SapBillingMismatchSyncItem[]) => {
    if (items.length === 0) return;

    const itemByCompositeKey = new Map<string, SapBillingMismatchSyncItem>();
    const touchedDemands = new Set<string>();
    const plantSyncItems: SapBillingPlantSyncItem[] = [];
    const fallbackSnapPlant = normalizePlantCode(
      lastSapRecoSnapshotRef.current?.vl06oPlantOverride ||
        lastSapRecoSnapshotRef.current?.result?.vl06oPlantOverride
    );

    for (const item of items) {
      const demUp = item.demandId.trim().toUpperCase();
      const soUp = (item.salesOrder || '').trim().toUpperCase();
      const drUp = (item.drCode || '').trim().toUpperCase();
      const matNorm = normalizeSkuKey(item.materialCode);
      const compKey = `${demUp}||${soUp}||${drUp}||${matNorm}`;
      itemByCompositeKey.set(compKey, item);
      touchedDemands.add(demUp);
      const itemPlant = normalizePlantCode(item.plantCode) || fallbackSnapPlant;
      if (itemPlant) {
        plantSyncItems.push({
          demandId: item.demandId,
          salesOrder: item.salesOrder,
          drCode: item.drCode,
          materialCode: item.materialCode,
          plantCode: itemPlant,
        });
      }
    }

    const oldArchive = ensureArchiveContainsBackupDemands(
      archiveRef.current,
      Array.from(touchedDemands)
    );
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
      const syncedPlant = normalizePlantCode(syncItem.plantCode) || fallbackSnapPlant || rec.plantCode;
      nextArchive.push({
        ...rec,
        qty: billedQty,
        plantCode: syncedPlant,
        sapObdNo: syncItem.obdNo || rec.sapObdNo,
        obdDateIso: syncItem.obdNo ? rec.obdDateIso || localDateIso() : rec.obdDateIso,
        obdPunchedAt: syncItem.obdNo
          ? rec.obdPunchedAt || new Date().toISOString()
          : rec.obdPunchedAt,
        status: pickHigherDemandStatus(rec.status, nextStatus),
        originalPendingQty: origQty > billedQty ? origQty : rec.originalPendingQty,
        shortageReason:
          billedQty < origQty ? 'SAP VL06O Billed Qty Synced' : rec.shortageReason,
      });
    }

    archiveRef.current = nextArchive;
    setArchive(nextArchive);
    syncUpdatedDemandsIntoBackups(nextArchive, Array.from(touchedDemands));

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
    if (plantSyncItems.length > 0) {
      const pBySoSku = new Map<string, string>();
      const pBySoSet = new Map<string, Set<string>>();
      const pByDrSku = new Map<string, string>();
      for (const p of plantSyncItems) {
        const so = (p.salesOrder || '').trim().toUpperCase();
        const dr = (p.drCode || '').trim().toUpperCase();
        const sku = normalizeSkuKey(p.materialCode || '');
        if (so && sku) pBySoSku.set(`${so}||${sku}`, p.plantCode);
        if (so) {
          const s = pBySoSet.get(so) || new Set<string>();
          s.add(p.plantCode);
          pBySoSet.set(so, s);
        }
        if (dr && sku) pByDrSku.set(`${dr}||${sku}`, p.plantCode);
      }
      nextCleaned = nextCleaned.map((row) => {
        const so = (row.salesOrder || '').trim().toUpperCase();
        const dr = (row.drCode || '').trim().toUpperCase();
        const sku = normalizeSkuKey(row.productCode);
        const soSet = so ? pBySoSet.get(so) : undefined;
        const target =
          (so && sku ? pBySoSku.get(`${so}||${sku}`) : '') ||
          (soSet && soSet.size === 1 ? Array.from(soSet)[0] : '') ||
          (dr && sku ? pByDrSku.get(`${dr}||${sku}`) : '') ||
          '';
        if (target && normalizePlantCode(row.plantCode) !== target) {
          cleanedChanged = true;
          return { ...row, plantCode: target };
        }
        return row;
      });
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
        demandDateIso: quickDemandDate || undefined,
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
    preDemandOverrides?: Record<string, PreDemandLineOverride>;
    autoCreate?: boolean;
  }) => {
    setRawParties(draft.tokensText);
    setSelectedOrderDates([]);
    setTokenOrderDates({});
    setPreDemandOverrides(draft.preDemandOverrides || {});
    let resolvedFreightMode = defaultQuickFreightMode;
    let resolvedFreightRate = '';
    if (draft.vehicleNo) {
      setVehicleNo(draft.vehicleNo);
      const cleanVehNoSpace = draft.vehicleNo.trim().toUpperCase().replace(/\s+/g, '');
      const dirHit = opsConfigRef.current.vehicleDirectory.find(
        (v) => v.vehicleNo.trim().toUpperCase().replace(/\s+/g, '') === cleanVehNoSpace
      );
      if (dirHit && (dirHit.freightRate || 0) > 0) {
        resolvedFreightMode = dirHit.freightMode || defaultQuickFreightMode;
        resolvedFreightRate = String(dirHit.freightRate);
        setQuickFreightMode(resolvedFreightMode);
        setQuickFreightRate(resolvedFreightRate);
      } else {
        setQuickFreightMode(defaultQuickFreightMode);
        setQuickFreightRate('');
      }
    }
    if (draft.routeFilter !== undefined) setRouteFilter(draft.routeFilter);
    if (draft.planMode) setPlanMode(draft.planMode);
    if (draft.posCode !== undefined) setQuickPosCode(draft.posCode);

    if (draft.autoCreate && draft.vehicleNo && draft.tokensText.trim()) {
      handleGenerateDemand({
        vehicleNo: draft.vehicleNo,
        rawParties: draft.tokensText,
        routeFilter: draft.routeFilter ?? '',
        planMode: draft.planMode ?? planMode,
        posCode: draft.posCode ?? '',
        preDemandOverrides: draft.preDemandOverrides || {},
        quickFreightMode: resolvedFreightMode,
        quickFreightRate: resolvedFreightRate,
      });
      return;
    }

    setActiveTab('quick_input');
    pushToast(
      'info',
      'Draft Loaded in Quick Input',
      draft.preDemandOverrides && Object.keys(draft.preDemandOverrides).length > 0
        ? 'Gaadi, parties aur modified SKU quantities load ho gayi hain — Pre-Demand SKU Table check karke Create Demand dabayein.'
        : 'Review vehicle number and preview live stock before generating demand.'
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
    if (code === 'Backquote') return '`';
    if (code === 'BracketLeft') return '[';
    if (code === 'BracketRight') return ']';
    if (code === 'Equal') return '=';
    if (code === 'Backslash') return '\\';
    return (e.key || '').toLowerCase();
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

    if (key === 'f8' && !e.ctrlKey && !e.metaKey && !e.altKey && !e.shiftKey) {
      if (!confirmPrompt && !showStartupAuthGate) {
        e.preventDefault();
        toggleSapWorkspaceMode();
        return;
      }
    }

    if (key === 'f9' && !e.ctrlKey && !e.metaKey && !e.altKey && !e.shiftKey) {
      if (!confirmPrompt && !showStartupAuthGate) {
        e.preventDefault();
        activateSapWorkspaceMode();
        setTimeout(() => {
          const el = document.getElementById('gd-sap-tcode-input') as HTMLInputElement | null;
          el?.focus();
          el?.select();
        }, 60);
        return;
      }
    }

    if (
      (key === 'f4' && !e.ctrlKey && !e.metaKey && !e.altKey && !e.shiftKey) ||
      ((e.ctrlKey || e.metaKey) && e.shiftKey && !e.altKey && (key === 'k' || key === 'q')) ||
      (e.altKey && !e.ctrlKey && !e.metaKey && !e.shiftKey && key === '`')
    ) {
      if (!confirmPrompt && !showStartupAuthGate) {
        e.preventDefault();
        if (showQuickInputPopupRef.current) {
          setShowQuickInputPopup(false);
        } else {
          openQuickInputPopup('focus-vehicle');
        }
        return;
      }
    }

    if (e.key === '?' && !e.ctrlKey && !e.metaKey && !e.altKey && !isTypingInput) {
      e.preventDefault();
      setShowShortcutsModal((prev) => !prev);
      return;
    }

    if (
      !confirmPrompt &&
      !showStartupAuthGate &&
      ((key === '/' && !isTypingInput && !e.ctrlKey && !e.metaKey && !e.altKey && !e.shiftKey) ||
        ((e.ctrlKey || e.metaKey) && !e.altKey && !e.shiftKey && key === '/'))
    ) {
      e.preventDefault();
      if (sapWorkspaceMode) {
        setTimeout(() => {
          const el = document.getElementById('gd-sap-tcode-input') as HTMLInputElement | null;
          el?.focus();
          el?.select();
        }, 20);
      } else {
        setSpotlightTCodeHint(true);
        setShowSpotlight(true);
      }
      return;
    }

    if ((e.ctrlKey || e.metaKey) && !e.altKey && !e.shiftKey && (e.code === 'Space' || e.key === ' ')) {
      if (!confirmPrompt && !showStartupAuthGate) {
        e.preventDefault();
        setSpotlightTCodeHint(false);
        setShowSpotlight((prev) => !prev);
        return;
      }
    }

    if (e.key === 'Escape') {
      if (confirmPrompt) setConfirmPrompt(null);
      else if (showMultiSapDropModal) setShowMultiSapDropModal(false);
      else if (showDailyAuditModal) setShowDailyAuditModal(false);
      else if (showMobileToolsPopover) setShowMobileToolsPopover(false);
      else if (showDesktopToolsPopover) setShowDesktopToolsPopover(false);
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
      else if (showPasteVa05Modal) setShowPasteVa05Modal(false);
      else if (manualModalState?.open) setManualModalState(null);
      else if (showCloudModal) setShowCloudModal(false);
      else if (showReverseLoadingModal) setShowReverseLoadingModal(false);
      else if (showA5ChallanModal) setShowA5ChallanModal(false);
      else if (showDeliverySlipsModal) setShowDeliverySlipsModal(false);
      else if (showBatchChallanModal) setShowBatchChallanModal(false);
      else if (showDowngradeModal) setShowDowngradeModal(false);
      else if (showBorrowModal) setShowBorrowModal(false);
      else if (showBulkObdModal) setShowBulkObdModal(false);
      else if (showFioriBotGlobal) setShowFioriBotGlobal(false);
      else if (showRemoteBotModal) setShowRemoteBotModal(false);
      else if (showWhatsAppParserModal) setShowWhatsAppParserModal(false);
      else if (showHardCopyScannerModal) setShowHardCopyScannerModal(false);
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
      else if (showQuickInputPopup) setShowQuickInputPopup(false);
      else if (focusMode) setFocusMode(false);
      else if (qrScannedDemand) {
        setQrScannedDemand(null);
        setQrStandaloneMode(false);
      }
      return;
    }

    const hasOpenBlockingModal = Boolean(
      confirmPrompt ||
        showMultiSapDropModal ||
        showDailyAuditModal ||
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
        showPasteVa05Modal ||
        manualModalState?.open ||
        showCloudModal ||
        showReverseLoadingModal ||
        showA5ChallanModal ||
        showDeliverySlipsModal ||
        showBatchChallanModal ||
        showDowngradeModal ||
        showBorrowModal ||
        showBulkObdModal ||
        showFioriBotGlobal ||
        showRemoteBotModal ||
        showWhatsAppParserModal ||
        showHardCopyScannerModal ||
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
        case '1':
        case '2':
        case '3':
        case '4': {
          e.preventDefault();
          const draftIdx = Number(key) - 1;
          const targetSlot = draftSlotsRef.current[draftIdx];
          if (targetSlot) {
            if (!showQuickInputPopupRef.current) setActiveTab('quick_input');
            handleSwitchDraftTab(targetSlot.id);
          } else {
            pushToast('info', `Draft ${key} Not Open`, '+ New Draft (Alt+=) se naya Draft Tab add karein.');
          }
          break;
        }
        case '7':
          e.preventDefault();
          handleApplyLaptopComfort();
          break;
        case '8':
          e.preventDefault();
          setActiveTab('ops_radar');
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
        case 'x':
          e.preventDefault();
          toggleExcelWorkspaceMode();
          break;
        case 'o':
          e.preventDefault();
          toggleOsWorkspaceMode();
          break;
        case '\\':
          e.preventDefault();
          toggleSapWorkspaceMode();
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
      if (e.shiftKey && key === 'q') {
        e.preventDefault();
        if (showQuickInputPopupRef.current) {
          setShowQuickInputPopup(false);
        } else {
          openQuickInputPopup('focus-vehicle');
        }
        return;
      }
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
          handleClearQuickInput({ reopenPopup: true, focusTarget: 'focus-vehicle' });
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
        openSapBillingWithTab();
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
      case '[':
      case ']': {
        e.preventDefault();
        const slots = draftSlotsRef.current;
        if (slots.length > 0) {
          if (!showQuickInputPopupRef.current) setActiveTab('quick_input');
          const curIdx = slots.findIndex((s) => s.id === activeDraftSlotIdRef.current);
          const baseIdx = curIdx >= 0 ? curIdx : 0;
          const nextIdx = key === '[' ? (baseIdx - 1 + slots.length) % slots.length : (baseIdx + 1) % slots.length;
          handleSwitchDraftTab(slots[nextIdx].id);
        }
        break;
      }
      case '=':
        e.preventDefault();
        if (!showQuickInputPopupRef.current) setActiveTab('quick_input');
        handleAddDraftTab();
        break;
      default:
        break;
    }
  };

  const activeNavMeta = SHEET_NAV_ITEMS.find((item) => item.id === activeTab) || SHEET_NAV_ITEMS[0];
  const previousTabId = tabHistory.length > 0 ? tabHistory[tabHistory.length - 1] : null;
  const previousTabLabel = previousTabId
    ? SHEET_NAV_ITEMS.find((item) => item.id === previousTabId)?.label || 'Back'
    : activeTab !== 'quick_input'
    ? 'Quick Input'
    : '';
  const canGoBack = Boolean(showQuickInputPopup || tabHistory.length > 0 || activeTab !== 'quick_input');

  const handleGoBackStep = useCallback((): boolean => {
    if (showQuickInputPopup) {
      setShowQuickInputPopup(false);
      return true;
    }
    if (tabHistory.length > 0) {
      const targetTab = tabHistory[tabHistory.length - 1];
      skipNextHistoryPushRef.current = true;
      setTabHistory((hist) => hist.slice(0, -1));
      switchTabInstant(targetTab);
      return true;
    }
    if (activeTab !== 'quick_input') {
      skipNextHistoryPushRef.current = true;
      switchTabInstant('quick_input');
      return true;
    }
    return false;
  }, [showQuickInputPopup, tabHistory, activeTab, switchTabInstant]);

  const appAndroidBackHandlerRef = useRef<() => boolean>(() => false);
  appAndroidBackHandlerRef.current = () => {
    if (confirmPrompt) { setConfirmPrompt(null); return true; }
    if (sidebarOpen) { setSidebarOpen(false); return true; }
    if (showMultiSapDropModal) { setShowMultiSapDropModal(false); return true; }
    if (showDailyAuditModal) { setShowDailyAuditModal(false); return true; }
    if (showMobileToolsPopover) { setShowMobileToolsPopover(false); return true; }
    if (showDesktopToolsPopover) { setShowDesktopToolsPopover(false); return true; }
    if (showUndoPopover) { setShowUndoPopover(false); return true; }
    if (showSizePopover) { setShowSizePopover(false); return true; }
    if (showCustomizeTabsPopover) { setShowCustomizeTabsPopover(false); return true; }
    if (showRemoteBotModal) { setShowRemoteBotModal(false); return true; }
    if (showFioriBotGlobal) { setShowFioriBotGlobal(false); return true; }
    if (showResetDataModal) { setShowResetDataModal(false); return true; }
    if (sapMappingPrompt) { setSapMappingPrompt(null); return true; }
    if (supervisorPinModalMode) { setSupervisorPinModalMode(null); setPinVerifyRequest(null); return true; }
    if (showAdminModal) { setShowAdminModal(false); return true; }
    if (showAuthModal && !showStartupAuthGate) { setShowAuthModal(false); return true; }
    if (showSpotlight) { setShowSpotlight(false); return true; }
    if (showTruckBalancer) { setShowTruckBalancer(false); return true; }
    if (partyHistoryTarget) { setPartyHistoryTarget(null); return true; }
    if (showBrandStampModal) { setShowBrandStampModal(false); return true; }
    if (showDeliveryBillingModal) { setShowDeliveryBillingModal(false); return true; }
    if (showThermalModal) { setShowThermalModal(false); return true; }
    if (showUserGuideModal) { setShowUserGuideModal(false); return true; }
    if (sapSummaryModalTab !== null) { setSapSummaryModalTab(null); return true; }
    if (showWatchFolderModal) { setShowWatchFolderModal(false); return true; }
    if (showOfflinePortableModal) { setShowOfflinePortableModal(false); return true; }
    if (showShortcutsModal) { setShowShortcutsModal(false); return true; }
    if (showGlobalSearch) { setShowGlobalSearch(false); return true; }
    if (showPreviewModal) { setShowPreviewModal(false); return true; }
    if (markObdDefaultId !== null) { setMarkObdDefaultId(null); return true; }
    if (deleteDefaultId !== null) { setDeleteDefaultId(null); return true; }
    if (showBackupModal) { setShowBackupModal(false); return true; }
    if (showExcelMacroModal) { setShowExcelMacroModal(false); return true; }
    if (showManualExcelModal) { setShowManualExcelModal(false); return true; }
    if (showPasteVa05Modal) { setShowPasteVa05Modal(false); return true; }
    if (manualModalState?.open) { setManualModalState(null); return true; }
    if (showCloudModal) { setShowCloudModal(false); return true; }
    if (showReverseLoadingModal) { setShowReverseLoadingModal(false); return true; }
    if (showA5ChallanModal) { setShowA5ChallanModal(false); return true; }
    if (showDeliverySlipsModal) { setShowDeliverySlipsModal(false); return true; }
    if (showBatchChallanModal) { setShowBatchChallanModal(false); return true; }
    if (showDowngradeModal) { setShowDowngradeModal(false); return true; }
    if (showBorrowModal) { setShowBorrowModal(false); return true; }
    if (showBulkObdModal) { setShowBulkObdModal(false); return true; }
    if (showWhatsAppParserModal) { setShowWhatsAppParserModal(false); return true; }
    if (showHardCopyScannerModal) { setShowHardCopyScannerModal(false); return true; }
    if (showSapBillingModal) { setShowSapBillingModal(false); return true; }
    if (showSkippedOrdersModal) { setShowSkippedOrdersModal(false); return true; }
    if (showEodWizard) { setShowEodWizard(false); return true; }
    if (showPendingDiffModal) { setShowPendingDiffModal(false); return true; }
    if (showDemandQrModal) { setShowDemandQrModal(false); return true; }
    if (showQrScannerModal) { setShowQrScannerModal(false); return true; }
    if (showThemeModal) { setShowThemeModal(false); return true; }
    if (showSapStrip) { setShowSapStrip(false); return true; }
    if (showCalcWidget) { setShowCalcWidget(false); return true; }
    if (flexToolbarOpen) { setFlexToolbarOpen(false); return true; }
    if (showQuickInputPopup) { setShowQuickInputPopup(false); return true; }
    if (focusMode) { setFocusMode(false); return true; }
    if (qrScannedDemand) { setQrScannedDemand(null); setQrStandaloneMode(false); return true; }
    if (window.__gdHandleOsAndroidBack && window.__gdHandleOsAndroidBack()) {
      return true;
    }
    return handleGoBackStep();
  };

  useEffect(() => {
    if (typeof window === 'undefined') return;
    window.__gdHandleAppAndroidBack = () => appAndroidBackHandlerRef.current();
    return () => {
      if (window.__gdHandleAppAndroidBack) {
        delete window.__gdHandleAppAndroidBack;
      }
    };
  }, []);

  const excelVisibleNavItems = useMemo(
    () =>
      visibleOrderedNavItems.filter((item) => {
        if (item.id === activeTab) return true;
        if (showAllDeskTabs) return true;
        const deskAllowed = DESK_MODE_TABS[deskMode];
        const roleAllowed = ROLE_PRESET_TABS[userRolePreset];
        if (deskAllowed && !deskAllowed.includes(item.id)) return false;
        if (roleAllowed && !roleAllowed.includes(item.id)) return false;
        return true;
      }),
    [visibleOrderedNavItems, activeTab, showAllDeskTabs, deskMode, userRolePreset]
  );

  const handleInspectExcelCell = useCallback((ev: React.SyntheticEvent<HTMLElement>) => {
    const target = ev.target as HTMLElement | null;
    if (!target) return;
    const commitCell = (next: { ref: string; label: string; value: string }) => {
      setExcelFocusedCell((prev) =>
        prev.ref === next.ref && prev.label === next.label && prev.value === next.value
          ? prev
          : next
      );
    };
    const inputEl =
      target instanceof HTMLInputElement ||
      target instanceof HTMLSelectElement ||
      target instanceof HTMLTextAreaElement
        ? target
        : null;
    const td = target.closest('td, th') as HTMLTableCellElement | null;
    if (td) {
      const colIdx = td.cellIndex >= 0 ? td.cellIndex : 0;
      let colCode = '';
      let n = colIdx + 1;
      while (n > 0) {
        const rem = (n - 1) % 26;
        colCode = String.fromCharCode(65 + rem) + colCode;
        n = Math.floor((n - 1) / 26);
      }
      const tr = td.closest('tr');
      const table = td.closest('table');
      let rowNum = 1;
      let colLabel = '';
      if (table && tr) {
        const rows = Array.from(table.querySelectorAll('tbody tr'));
        const idx = rows.indexOf(tr);
        rowNum = idx >= 0 ? idx + 1 : 1;
        const hdrRows = Array.from(table.querySelectorAll<HTMLTableRowElement>('thead tr'));
        const lastHdr = hdrRows[hdrRows.length - 1];
        if (lastHdr && lastHdr.cells[colIdx]) {
          colLabel = (lastHdr.cells[colIdx].innerText || '').replace(/\s+/g, ' ').trim();
        }
      }
      const rawVal = inputEl
        ? inputEl.value
        : (td.innerText || '').replace(/\s+/g, ' ').trim();
      commitCell({
        ref: `${colCode}${rowNum}`,
        label: colLabel.slice(0, 48),
        value: rawVal.slice(0, 140),
      });
      return;
    }
    const xlCell = target.closest('[data-xl-cell-ref]') as HTMLElement | null;
    if (xlCell) {
      const refCode = xlCell.getAttribute('data-xl-cell-ref') || 'B2';
      const xlLbl = xlCell.getAttribute('data-xl-cell-label') || 'Sheet Input';
      const cellVal = inputEl
        ? String(inputEl.value || '')
        : (xlCell.innerText || '').replace(/\s+/g, ' ').trim();
      commitCell({
        ref: refCode,
        label: xlLbl.slice(0, 48),
        value: cellVal.slice(0, 140),
      });
      return;
    }
    if (inputEl) {
      const lbl =
        inputEl.getAttribute('aria-label') ||
        inputEl.getAttribute('placeholder') ||
        'Input';
      commitCell({
        ref: 'INPUT',
        label: lbl.slice(0, 48),
        value: String(inputEl.value || '').slice(0, 140),
      });
    }
  }, []);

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
      case 'ops_radar':
        return '7';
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
      case 'vl06o_reco':
        if (!lastSapRecoSnapshot) return null;
        return lastSapRecoSnapshot.result.mismatches.length > 0
          ? `${lastSapRecoSnapshot.result.mismatches.length} diff`
          : lastSapRecoSnapshot.result.demandMatches.length > 0
          ? `${lastSapRecoSnapshot.result.demandMatches.length}M`
          : null;
      case 'daily_summary':
        return navCounts.vehicleCount > 0 ? String(navCounts.vehicleCount) : null;
      case 'cleaned_data':
        return cleanedData.length > 0 ? String(cleanedData.length) : null;
      default:
        return null;
    }
  };

  const hasActiveSupervisorPin = /^\d{4,6}$/.test((opsConfig.supervisorPin || '').trim());

  const quickInputSurfaceActive = activeTab === 'quick_input' || showQuickInputPopup;
  const memoizedDraftTabs = useMemo(() => {
    if (!quickInputSurfaceActive) return [];
    return draftSlots.map((s) => {
      const isAct = s.id === activeDraftSlotId;
      const slotVeh = isAct ? vehicleNo : s.vehicleNo;
      const slotRawParties = isAct ? rawParties : s.rawParties;
      const slotRoute = isAct ? routeFilter : s.routeFilter;
      const slotPlanMode = isAct ? planMode : s.planMode;
      const slotPos = isAct ? quickPosCode : s.posCode;
      const slotOrderDates = isAct ? selectedOrderDates : s.selectedOrderDates;
      const slotTokenDates = isAct ? tokenOrderDates : s.tokenOrderDates;
      const slotOverrides = isAct ? preDemandOverrides : s.preDemandOverrides;
      const expandedSlotParties = expandAliasTokensInInput(slotRawParties, shortNameAliases);
      const hasInput = Boolean(expandedSlotParties.trim() || slotPos.trim());
      const prev = hasInput
        ? previewQuickInputDemand({
            rawParties: expandedSlotParties,
            routeFilter: slotRoute,
            cleanedData,
            archive,
            fgStock: effectiveFgStock,
            fgDeductionMode,
            fgBaselineAt: opsConfig.fgBaselineAt,
            planMode: slotPlanMode,
            posCodeInput: slotPos,
            orderDateFilter: slotOrderDates,
            tokenOrderDates: slotTokenDates,
            defaultBagWeightKg,
            preDemandOverrides: slotOverrides,
          })
        : null;
      const bags = prev ? prev.totalQty : 0;
      const mt = prev ? Math.round(prev.totalMt * 100) / 100 : 0;
      const hasShortFg = prev ? prev.shortVariantCount > 0 : false;
      const isReady = Boolean(slotVeh.trim() && hasInput && bags > 0);
      return {
        id: s.id,
        label: s.label,
        vehicleNo: slotVeh,
        rawParties: slotRawParties,
        posCode: slotPos,
        bags,
        mt,
        hasShortFg,
        isReady,
      };
    });
  }, [
    quickInputSurfaceActive,
    draftSlots,
    activeDraftSlotId,
    vehicleNo,
    rawParties,
    routeFilter,
    planMode,
    quickPosCode,
    selectedOrderDates,
    tokenOrderDates,
    preDemandOverrides,
    shortNameAliases,
    cleanedData,
    archive,
    effectiveFgStock,
    fgDeductionMode,
    opsConfig.fgBaselineAt,
    defaultBagWeightKg,
  ]);

  const customCountForActiveTab = useMemo(
    () =>
      Object.entries(excelTableColWidths)
        .filter(([k]) => k.startsWith(`${activeTab}::`))
        .reduce((s, [, cols]) => s + Object.keys(cols).length, 0) +
      Object.keys(tableBoxHeights).filter((k) => k.startsWith(`${activeTab}::`)).length,
    [excelTableColWidths, tableBoxHeights, activeTab]
  );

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

  const quickInputViewProps: React.ComponentProps<typeof QuickInputView> = {
    vehicleNo,
    rawParties,
    routeFilter,
    planMode,
    posCode: quickPosCode,
    selectedOrderDates,
    tokenOrderDates,
    quickDemandDate,
    preDemandOverrides,
    draftTabs: memoizedDraftTabs,
    activeDraftTabId: activeDraftSlotId,
    onSwitchDraftTab: handleSwitchDraftTab,
    onAddDraftTab: handleAddDraftTab,
    onCloseDraftTab: handleCloseDraftTab,
    onMovePartyToDraft: handleMovePartyToDraft,
    onGenerateAllDrafts: handleGenerateAllDrafts,
    quickFreightMode,
    quickFreightRate,
    quickDriverContact,
    defaultQuickFreightMode,
    recentFreightPresets: recentQuickFreightPresets,
    lastUnmatchedTokens,
    onChangeVehicleNo: setVehicleNo,
    onChangeRawParties: (val) => {
      setRawParties(val);
      if (lastUnmatchedTokens.length > 0) setLastUnmatchedTokens([]);
    },
    onChangeRouteFilter: setRouteFilter,
    onChangePlanMode: setPlanMode,
    onChangePosCode: setQuickPosCode,
    onChangeSelectedOrderDates: setSelectedOrderDates,
    onChangeTokenOrderDates: setTokenOrderDates,
    onChangeQuickDemandDate: setQuickDemandDate,
    onChangePreDemandOverrides: setPreDemandOverrides,
    onChangeQuickFreightMode: setQuickFreightMode,
    onChangeQuickFreightRate: setQuickFreightRate,
    onChangeQuickDriverContact: setQuickDriverContact,
    onChangeDefaultQuickFreightMode: handleChangeDefaultQuickFreightMode,
    onRemoveRecentFreightPreset: (idx) =>
      setRecentQuickFreightPresets((prev) => removeRecentQuickFreightPreset(prev, idx)),
    onOpenManualDemand: (prefillDr) =>
      setManualModalState({ open: true, mode: 'create', prefillDr }),
    onOpenManualExcelUpload: () => setShowManualExcelModal(true),
    onOpenPasteVa05: () => setShowPasteVa05Modal(true),
    cleanedData,
    archive,
    fgStock: effectiveFgStock,
    openingFgStock: fgStock,
    productionReceipts: opsConfig.productionReceipts,
    millPipeline: opsConfig.millPipeline,
    agencyRules: opsConfig.agencyRules,
    vehicleDirectory: opsConfig.vehicleDirectory,
    adjacentRoutePairs: opsConfig.adjacentRoutePairs,
    skuSubstitutes: opsConfig.skuSubstitutes,
    materialSlocs: opsConfig.materialSlocs,
    fgDeductionMode,
    onChangeFgDeductionMode: persistFgDeductionMode,
    onSyncFgBaselineNow: handleSyncFgBaselineNow,
    fgBaselineAt: opsConfig.fgBaselineAt,
    defaultBagWeightKg,
    currentMatrix,
    hasUnsavedEdits,
    onGenerateDemand: (afterActionOverride?: 'open_demand' | 'stay_draft') =>
      handleGenerateDemand(
        afterActionOverride ? { afterCreateAction: afterActionOverride } : undefined
      ),
    mainQuickAfterCreateAction,
    onChangeMainQuickAfterCreateAction: handleChangeMainQuickAfterCreateAction,
    onSaveEditedDemand: handleSaveEditedDemand,
    onOpenPreviewModal: () => setShowPreviewModal(true),
    onExportSapPunch: handleExportSapPunch,
    onOpenBackupModal: () => setShowBackupModal(true),
    backupsCount: backups.length,
    onPeekLatestBackup: () => {
      if (backups[0]) {
        setInspectBackupId(backups[0].id);
      } else {
        setInspectBackupId(`date_peek::${localDateIso()}`);
      }
      setShowQuickInputPopup(false);
      setActiveTab('demand_archive');
    },
    onOpenFreightSearch: () => {
      setShowQuickInputPopup(false);
      setActiveTab('freight_ledger');
    },
    onOpenVl06oReco: () => {
      setShowQuickInputPopup(false);
      openSapBillingWithTab();
    },
    onDeductArchived: handleDeductArchived,
    onOpenDeleteModal: () =>
      setDeleteDefaultId(
        currentMatrix && !currentMatrix.isMultiDemand ? currentMatrix.demandId : ''
      ),
    onOpenDailySummary: () => {
      setShowQuickInputPopup(false);
      setActiveTab('daily_summary');
    },
    onOpenMarkObdModal: () =>
      setMarkObdDefaultId(
        currentMatrix && !currentMatrix.isMultiDemand ? currentMatrix.demandId : ''
      ),
    onOpenRemainingBalance: () => {
      setShowQuickInputPopup(false);
      setActiveTab('remaining_balance');
    },
    onTriggerImportFile: () => fileInputRef.current?.click(),
    onApplyAllAndSync: handleApplyAllAndSync,
    onClearQuickInput: () => handleClearQuickInput(),
    onExportWorkbook: handleExportWorkbookSafe,
    onOpenExcelMacroModal: () => setShowExcelMacroModal(true),
    onOpenRoutePlanner: () => {
      setShowQuickInputPopup(false);
      setActiveTab('route_planner');
    },
    onOpenPipelineHub: () => {
      setShowQuickInputPopup(false);
      setOpsHubInitialSubTab('fg_pipeline');
      setActiveTab('fg_pipeline');
    },
    onOpenWhatsAppParser: () => setShowWhatsAppParserModal(true),
    onOpenHardCopyScanner: () => setShowHardCopyScannerModal(true),
    gateQueue: opsConfig.gateQueue || [],
    onAssignGateQueueVehicle: handleAssignGateQueueVehicle,
    partyRouteMaster: opsConfig.partyRouteMaster || [],
    milkRunTemplates: opsConfig.milkRunTemplates || [],
    onApplyMilkRunTemplate: (tpl) =>
      handleLoadQuickInputWithDraft({
        tokensText: tpl.partyTokens.join(' '),
        vehicleNo: tpl.vehicleNo,
        routeFilter: tpl.route === 'ALL' ? '' : tpl.route,
      }),
    onOpenMasterSheet: () => {
      setShowQuickInputPopup(false);
      setActiveTab('master_sheet');
    },
    onOpenSkippedDrawer: () => setShowSkippedOrdersModal(true),
    onOpenPartyHistory: setPartyHistoryTarget,
    onManualCleanSalesOrders: handleManualCleanSalesOrders,
    onOpenSapSummary: (tab) => setSapSummaryModalTab(tab),
    isDemoData,
    onRemoveDemoData: handleRemoveDemoOrResetData,
    shortNameAliases,
    vehicleWarnings,
    restoredAutoDraftAt,
    onDismissAutoDraftBanner: () => setRestoredAutoDraftAt(null),
    onBatchMultiTruckGenerate: handleBatchMultiTruckGenerate,
    rapidNextTruckMode,
    onToggleRapidNextTruckMode: handleToggleRapidNextTruckMode,
    lastRapidCreated,
    onOpenDemandView: () => {
      setShowQuickInputPopup(false);
      setActiveTab('demand_view');
    },
    prefillBatchPadRequest,
    onLoadBatchRowInQuickInput: handleLoadQuickInputWithDraft,
    yesterdayCarryForwardItems,
    onLoadCarryForwardDemand: handleLoadSingleDemand,
    lastSapRecoSnapshot,
    onOpenLastSapReco: () => {
      setShowQuickInputPopup(false);
      openSapBillingWithTab();
    },
    routeRateCards: opsConfig.routeRateCards || [],
    demandMeta,
    onOpenMultiSapDrop: () => setShowMultiSapDropModal(true),
    onOpenDailyAudit: () => setShowDailyAuditModal(true),
    dailyAuditCount: dailyAuditIssues.length,
    displaySize,
    excelMode: excelWorkspaceMode,
    onBack: canGoBack ? () => { void handleGoBackStep(); } : undefined,
    backLabel: previousTabLabel || undefined,
  };

  return (
    <div className="min-h-screen w-full max-w-full overflow-x-clip flex gd-app-shell">
      {/* Hidden File Picker for 11. Import Pending File */}
      <input
        ref={fileInputRef}
        type="file"
        accept={getSpreadsheetFileAccept()}
        onChange={handleFileChange}
        className="hidden"
      />
      {/* Hidden File Picker for Importing Archive Backup .xlsx */}
      <input
        ref={backupFileInputRef}
        type="file"
        accept={getSpreadsheetFileAccept()}
        onChange={handleImportArchiveBackupFile}
        className="hidden"
      />

      {/* Hidden File Picker for Read-Only Any-Date Backup Inspect (.xlsx / .json) */}
      <input
        ref={readonlyPeekFileInputRef}
        type="file"
        accept={getSpreadsheetFileAccept(true)}
        onChange={(e) => {
          const f = e.target.files?.[0];
          e.target.value = '';
          if (f) void handleInspectBackupFileReadOnly(f);
        }}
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

      {/* Floating Focus Mode Controls */}
      {focusMode && (
        <div className="no-print fixed top-3 right-3 z-50 flex items-center gap-2">
          <button
            type="button"
            onClick={() => {
              if (showQuickInputPopup) setShowQuickInputPopup(false);
              else openQuickInputPopup('focus-vehicle');
            }}
            title="Quick Input Popup Window [F4]"
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-indigo-700 hover:bg-indigo-800 border border-indigo-500 rounded-full shadow-lg transition-all"
          >
            <Layers className="w-3.5 h-3.5" />
            <span>Quick Popup</span>
            <kbd className="px-1 text-[9px] font-mono-num bg-black/25 border border-white/25 rounded">
              F4
            </kbd>
          </button>
          <button
            type="button"
            onClick={() => setFocusMode(false)}
            title="Exit Focus Mode (Esc)"
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-slate-900/95 hover:bg-slate-800 border border-slate-700 rounded-full shadow-lg transition-all"
          >
            <Minimize2 className="w-3.5 h-3.5 text-amber-400" />
            <span>Exit Focus Mode</span>
            <kbd className="px-1 text-[9px] font-mono-num bg-slate-800 border border-slate-600 rounded">
              Esc
            </kbd>
          </button>
        </div>
      )}

      {/* Left Sidebar Navigation (Hidden when Focus Mode, Excel Mode, SAP Fiori Mode, or OS Mode is active) */}
      {!focusMode && !excelWorkspaceMode && !sapWorkspaceMode && !osWorkspaceMode && (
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
          <div className="px-1 pb-2">
            <button
              type="button"
              onClick={() => {
                setSidebarOpen(false);
                if (showQuickInputPopup) setShowQuickInputPopup(false);
                else openQuickInputPopup('focus-vehicle');
              }}
              title="Quick Input Popup Window (Ctrl+Enter = Create & Close · Alt+Shift+Backspace = Clear & Re-open) [F4]"
              className={`w-full py-2 rounded-md flex items-center justify-between gap-2 text-xs font-semibold transition-colors border whitespace-nowrap ${
                displaySize.sidebarCollapsed ? 'px-2 lg:justify-center' : 'px-2.5'
              } ${
                showQuickInputPopup
                  ? 'bg-indigo-600 text-white border-indigo-400'
                  : 'bg-indigo-950/75 text-indigo-100 border-indigo-700/70 hover:bg-indigo-800/80'
              }`}
            >
              <span className="flex items-center gap-2 truncate">
                <Layers className="w-3.5 h-3.5 text-indigo-300 shrink-0" />
                <span className={`truncate ${displaySize.sidebarCollapsed ? 'lg:hidden' : ''}`}>
                  Quick Input Popup
                </span>
              </span>
              <kbd
                className={`font-mono-num text-[9px] px-1 py-0.2 rounded bg-black/30 text-indigo-200 border border-indigo-500/50 shrink-0 ${
                  displaySize.sidebarCollapsed ? 'lg:hidden' : ''
                }`}
              >
                F4
              </kbd>
            </button>
          </div>
          <div className={`px-1.5 pb-2 space-y-1.5 ${displaySize.sidebarCollapsed ? 'lg:hidden' : ''}`}>
            <div className="flex items-center justify-between text-[10px] font-semibold uppercase tracking-wider text-slate-400">
              <span>Role Desk Mode</span>
              {(deskMode !== 'BILLING' || userRolePreset !== 'FULL_ADMIN') && (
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
            <div className="flex items-center justify-between pt-0.5 text-[10px] font-semibold uppercase tracking-wider text-slate-400">
              <span>Staff Role Preset</span>
            </div>
            <div className="flex flex-wrap gap-1">
              {ROLE_PRESET_LABELS.map((rp) => (
                <button
                  key={rp.id}
                  type="button"
                  onClick={() => {
                    setUserRolePreset(rp.id);
                    setShowAllDeskTabs(false);
                    const allowed = ROLE_PRESET_TABS[rp.id];
                    if (allowed && !allowed.includes(activeTab)) {
                      setActiveTab(allowed[0]);
                    }
                  }}
                  className={`px-1.5 py-0.5 rounded text-[10px] font-semibold transition-colors border ${
                    userRolePreset === rp.id
                      ? 'bg-indigo-600 text-white border-indigo-500'
                      : 'bg-slate-950/50 text-slate-400 border-slate-800 hover:text-white'
                  }`}
                >
                  {rp.label}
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
          {visibleOrderedNavItems.filter((item) => {
            if (showAllDeskTabs) return true;
            const deskAllowed = DESK_MODE_TABS[deskMode];
            const roleAllowed = ROLE_PRESET_TABS[userRolePreset];
            if (deskAllowed && !deskAllowed.includes(item.id)) return false;
            if (roleAllowed && !roleAllowed.includes(item.id)) return false;
            return true;
          }).map((item) => {
            const Icon = item.icon;
            const isActive = visualActiveTab === item.id;
            const isPinned = pinnedTabs.includes(item.id);
            const countLabel = getTabCountLabel(item.id);
            return (
              <div key={item.id} className="group flex items-center gap-0.5">
                <button
                  type="button"
                  title={`${item.label} [${item.shortcut}]${countLabel ? ` (${countLabel})` : ''}`}
                  onClick={() => {
                    switchTabInstant(item.id);
                    setSidebarOpen(false);
                  }}
                  className={`gd-sidebar-tab flex-1 min-w-0 py-2 rounded-md flex items-center justify-between gap-1.5 text-xs font-medium transition-colors whitespace-nowrap ${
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
            className={`gd-sidebar-tab w-full py-2 text-xs font-medium text-slate-200 hover:text-white bg-slate-800/70 hover:bg-slate-800 rounded-md flex items-center justify-between transition-colors whitespace-nowrap ${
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
            className={`gd-sidebar-tab w-full py-2 text-xs font-semibold rounded-md flex items-center justify-between transition-colors whitespace-nowrap ${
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
            className={`gd-sidebar-tab w-full py-2 text-xs font-semibold rounded-md flex items-center justify-between transition-colors whitespace-nowrap ${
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
            className={`gd-sidebar-tab w-full py-2 text-xs font-semibold rounded-md flex items-center justify-between transition-colors whitespace-nowrap ${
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
            className={`gd-sidebar-tab w-full py-2 text-xs font-medium text-slate-300 hover:text-white hover:bg-slate-800 rounded-md flex items-center justify-between transition-colors whitespace-nowrap ${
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
            className={`gd-sidebar-tab w-full py-2 text-xs font-semibold text-blue-200 hover:text-white hover:bg-slate-800 rounded-md flex items-center gap-2 transition-colors whitespace-nowrap ${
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
            className={`gd-sidebar-tab w-full py-2 text-xs font-semibold text-indigo-200 hover:text-white hover:bg-slate-800 rounded-md flex items-center gap-2 transition-colors whitespace-nowrap ${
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
            className={`gd-sidebar-tab w-full py-2 text-xs font-semibold text-emerald-300 hover:text-emerald-200 hover:bg-slate-800 rounded-md flex items-center justify-between gap-2 transition-colors whitespace-nowrap ${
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
            className={`gd-sidebar-tab w-full py-2 text-xs font-medium text-slate-300 hover:text-white hover:bg-slate-800 rounded-md flex items-center justify-between gap-2 transition-colors whitespace-nowrap ${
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
            className={`gd-sidebar-tab w-full py-2 text-xs font-semibold text-teal-300 hover:text-teal-200 hover:bg-slate-800 rounded-md flex items-center justify-between gap-2 transition-colors whitespace-nowrap ${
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
            className={`gd-sidebar-tab w-full py-2 text-xs font-medium text-emerald-300 hover:text-emerald-200 hover:bg-slate-800 rounded-md flex items-center justify-between gap-2 transition-colors whitespace-nowrap ${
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
            className={`gd-sidebar-tab w-full py-2 text-xs font-semibold text-amber-200 hover:text-white bg-amber-950/40 hover:bg-amber-900/60 border border-amber-800/40 rounded-md flex items-center justify-between transition-colors whitespace-nowrap ${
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
            className={`gd-sidebar-tab w-full py-2 text-xs font-semibold text-sky-200 hover:text-white bg-sky-950/45 hover:bg-sky-900/65 border border-sky-800/45 rounded-md flex items-center justify-between transition-colors whitespace-nowrap ${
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
            className={`gd-sidebar-tab w-full py-2 text-xs font-semibold rounded-md flex items-center justify-between transition-colors whitespace-nowrap ${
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
            className={`gd-sidebar-tab w-full py-2 text-xs font-semibold rounded-md flex items-center justify-between transition-colors whitespace-nowrap ${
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
              setSidebarOpen(false);
              toggleSapWorkspaceMode();
            }}
            title="Switch entire app into Latest SAP S/4HANA Fiori Look (T-Code Bar + Horizon Chrome + Tables) [F8]"
            className={`gd-sidebar-tab w-full py-2 text-xs font-semibold text-sky-100 hover:text-white bg-[#0b4a8b]/60 hover:bg-[#0070f2]/75 border border-[#0070f2]/60 rounded-md flex items-center justify-between transition-colors whitespace-nowrap ${
              displaySize.sidebarCollapsed ? 'px-3 lg:px-2 lg:justify-center' : 'px-3'
            }`}
          >
            <span className="flex items-center gap-2 truncate">
              <Command className="w-3.5 h-3.5 text-sky-300 shrink-0" />
              <span className={`truncate ${displaySize.sidebarCollapsed ? 'lg:hidden' : ''}`}>
                SAP Latest Look
              </span>
            </span>
            <span
              className={`font-mono-num text-[9.5px] text-sky-200 shrink-0 ${
                displaySize.sidebarCollapsed ? 'lg:hidden' : ''
              }`}
            >
              F8
            </span>
          </button>

          <button
            type="button"
            onClick={() => {
              setSidebarOpen(false);
              toggleExcelWorkspaceMode();
            }}
            title="Switch entire app into 1-Click Full Excel Mode (Ribbon + Formula Bar + Gridlines + Sheet Tabs) [Ctrl+Alt+X]"
            className={`gd-sidebar-tab w-full py-2 text-xs font-semibold text-emerald-200 hover:text-white bg-emerald-950/60 hover:bg-emerald-900/75 border border-emerald-700/60 rounded-md flex items-center justify-between transition-colors whitespace-nowrap ${
              displaySize.sidebarCollapsed ? 'px-3 lg:px-2 lg:justify-center' : 'px-3'
            }`}
          >
            <span className="flex items-center gap-2 truncate">
              <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-300 shrink-0" />
              <span className={`truncate ${displaySize.sidebarCollapsed ? 'lg:hidden' : ''}`}>
                Excel View Mode
              </span>
            </span>
            <span
              className={`font-mono-num text-[9.5px] text-emerald-300 shrink-0 ${
                displaySize.sidebarCollapsed ? 'lg:hidden' : ''
              }`}
            >
              Ctrl+Alt+X
            </span>
          </button>

          <div className="grid grid-cols-3 gap-1">
            <button
              type="button"
              onClick={() => {
                setSidebarOpen(false);
                activateOsEdition('apple_os');
              }}
              title="1-Click Apple macOS View (Traffic Lights + Translucent Menu Bar + Floating Dock)"
              className={`gd-sidebar-tab py-2 px-1.5 text-[11px] font-bold text-white bg-[#007aff]/85 hover:bg-[#007aff] border border-sky-400/50 rounded-md flex items-center justify-center gap-1 transition-colors whitespace-nowrap ${
                displaySize.sidebarCollapsed ? 'lg:px-1' : ''
              }`}
            >
              <LayoutGrid className="w-3 h-3 shrink-0" />
              <span className={`truncate ${displaySize.sidebarCollapsed ? 'lg:hidden' : ''}`}>
                Apple
              </span>
            </button>
            <button
              type="button"
              onClick={() => {
                setSidebarOpen(false);
                activateOsEdition('color_os');
              }}
              title="1-Click ColorOS Aquamorphic View (Fluid Cloud + Aqua Gradients + Pill Dock)"
              className={`gd-sidebar-tab py-2 px-1.5 text-[11px] font-bold text-white bg-[#00a884]/85 hover:bg-[#00a884] border border-teal-400/50 rounded-md flex items-center justify-center gap-1 transition-colors whitespace-nowrap ${
                displaySize.sidebarCollapsed ? 'lg:px-1' : ''
              }`}
            >
              <LayoutGrid className="w-3 h-3 shrink-0" />
              <span className={`truncate ${displaySize.sidebarCollapsed ? 'lg:hidden' : ''}`}>
                Color
              </span>
            </button>
            <button
              type="button"
              onClick={() => {
                setSidebarOpen(false);
                activateOsEdition('windows_os');
              }}
              title="1-Click Windows 11 Pro View (Fluent Mica + Centered Taskbar + Snap Split)"
              className={`gd-sidebar-tab py-2 px-1.5 text-[11px] font-bold text-white bg-[#0078d4]/90 hover:bg-[#0078d4] border border-sky-300/40 rounded-md flex items-center justify-center gap-1 transition-colors whitespace-nowrap ${
                displaySize.sidebarCollapsed ? 'lg:px-1' : ''
              }`}
            >
              <LayoutGrid className="w-3 h-3 shrink-0" />
              <span className={`truncate ${displaySize.sidebarCollapsed ? 'lg:hidden' : ''}`}>
                Win 11
              </span>
            </button>
          </div>

          <button
            type="button"
            onClick={() => {
              setShowThemeModal(true);
              setSidebarOpen(false);
            }}
            title="Themes, Display & Size Control [Alt+Shift+T]"
            className={`gd-sidebar-tab w-full py-2 text-xs font-medium text-slate-200 hover:text-white gd-sidebar-item rounded-md flex items-center justify-between transition-colors whitespace-nowrap ${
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
              className={`gd-sidebar-tab w-full py-2 text-xs font-medium text-red-300 hover:text-red-200 hover:bg-slate-800 rounded-md flex items-center gap-2 transition-colors whitespace-nowrap ${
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
            className={`gd-sidebar-tab w-full py-2 text-xs font-semibold text-rose-200 bg-rose-950/50 hover:bg-rose-900/70 hover:text-white border border-rose-800/60 rounded-md flex items-center justify-between gap-2 transition-colors whitespace-nowrap ${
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
        {excelWorkspaceMode && !focusMode ? (
          <ExcelTopRibbon
            appBrandTitle={appBrandTitle}
            activeTab={visualActiveTab}
            activeSheetMeta={activeNavMeta}
            navItems={excelVisibleNavItems}
            onSelectTab={switchTabInstant}
            ribbonTab={excelRibbonTab}
            onChangeRibbonTab={setExcelRibbonTab}
            ribbonCollapsed={excelRibbonCollapsed}
            onToggleRibbonCollapsed={() => setExcelRibbonCollapsed((v) => !v)}
            focusedCell={excelFocusedCell}
            deskMode={deskMode}
            onCycleDeskMode={() => {
              const modes: DeskMode[] = ['BILLING', 'GODOWN', 'GATE'];
              const nextMode = modes[(modes.indexOf(deskMode) + 1) % modes.length];
              setDeskMode(nextMode);
              setShowAllDeskTabs(false);
              const allowed = DESK_MODE_TABS[nextMode];
              if (allowed && !allowed.includes(activeTab)) setActiveTab(allowed[0]);
              pushToast('info', `Role Desk → ${nextMode}`, `Switched workspace mode to ${nextMode}.`);
            }}
            onSelectDeskMode={(modeId) => {
              setDeskMode(modeId);
              setShowAllDeskTabs(false);
              const allowed = DESK_MODE_TABS[modeId];
              if (allowed && !allowed.includes(activeTab)) setActiveTab(allowed[0]);
            }}
            userRolePreset={userRolePreset}
            onSelectRolePreset={(preset) => {
              setUserRolePreset(preset);
              setShowAllDeskTabs(false);
              const allowed = ROLE_PRESET_TABS[preset];
              if (allowed && !allowed.includes(activeTab)) setActiveTab(allowed[0]);
            }}
            rolePresetLabels={ROLE_PRESET_LABELS}
            showAllDeskTabs={showAllDeskTabs}
            onToggleShowAllDeskTabs={() => setShowAllDeskTabs((v) => !v)}
            distinctDemandCount={distinctDemandCount}
            pendingRowCount={cleanedData.length}
            archiveRowCount={archive.length}
            backupsCount={backups.length}
            auditIssueCount={dailyAuditIssues.length}
            hasAuditError={dailyAuditIssues.some((i) => i.severity === 'error')}
            hasActiveDemand={Boolean(currentMatrix)}
            hasSingleDemand={Boolean(currentMatrix && !currentMatrix.isMultiDemand)}
            userDisplayName={
              firebaseUser ? firebaseUser.displayName || firebaseUser.email || 'Account' : null
            }
            userRoleLabel={(userProfile?.role || 'USER').toUpperCase()}
            isCurrentUserAdmin={isCurrentUserAdmin}
            cloudWorkspace={cloudWorkspace}
            watchActive={watchActive}
            watchNeedsResume={watchNeedsPermissionResume}
            watchFolderLabel={watchConfig.folderLabel}
            hasActiveSupervisorPin={hasActiveSupervisorPin}
            lastSapRecoSnapshot={lastSapRecoSnapshot}
            undoSnapshots={undoSnapshots}
            tableDensity={tableDensity}
            uiScalePct={displaySize.uiScalePct}
            focusMode={focusMode}
            showSapStrip={showSapStrip}
            showCalcWidget={showCalcWidget}
            isDemoData={isDemoData}
            colorCounter={colorCounter}
            onExitExcelMode={toggleExcelWorkspaceMode}
            onOpenQuickPopup={() => {
              if (showQuickInputPopup) setShowQuickInputPopup(false);
              else openQuickInputPopup('focus-vehicle');
            }}
            onImportPending={() => fileInputRef.current?.click()}
            onSaveDemand={handleSaveEditedDemand}
            onApplyAllAndSync={handleApplyAllAndSync}
            onExportWorkbook={handleExportWorkbookSafe}
            onExportCurrentSheet={() => {
              if (currentMatrix) void handleExportCurrentSheetSafe(currentMatrix);
            }}
            onExportWorkspaceJson={handleExportFullWorkspaceJson}
            onOpenSpotlight={() => {
              setSpotlightTCodeHint(false);
              setShowSpotlight(true);
            }}
            onOpenGlobalSearch={() => setShowGlobalSearch(true)}
            onOpenAuthModal={() => {
              setAuthModalTab(firebaseUser ? 'profile' : 'login');
              setShowAuthModal(true);
            }}
            onOpenMultiSapDrop={() => setShowMultiSapDropModal(true)}
            onOpenDailyAudit={() => setShowDailyAuditModal(true)}
            onOpenVl06oSnapshot={() => {
              if (lastSapRecoSnapshot) {
                openSapBillingWithTab(
                  lastSapRecoSnapshot.result.mismatches.length > 0 ? 'mismatches' : 'date_summary'
                );
              }
            }}
            onOpenBulkObd={() => setShowBulkObdModal(true)}
            onOpenWatchFolder={() => setShowWatchFolderModal(true)}
            onResumeWatchPermission={() => {
              void handleResumeBrowserWatchPermission();
            }}
            onOpenDeliveryBilling={() => setShowDeliveryBillingModal(true)}
            onOpenBrandStamp={() => setShowBrandStampModal(true)}
            onOpenEodWizard={() => setShowEodWizard(true)}
            onOpenExcelMacro={() => setShowExcelMacroModal(true)}
            onOpenSkippedOrders={() => setShowSkippedOrdersModal(true)}
            onOpenQrScanner={() => setShowQrScannerModal(true)}
            onOpenBackupModal={() => setShowBackupModal(true)}
            onOpenCloudModal={() => setShowCloudModal(true)}
            onOpenSupervisorPin={() => setSupervisorPinModalMode('manage')}
            onOpenAdminModal={() => setShowAdminModal(true)}
            onOpenUserGuide={() => setShowUserGuideModal(true)}
            onOpenOfflinePortable={() => setShowOfflinePortableModal(true)}
            onOpenShortcuts={() => setShowShortcutsModal(true)}
            onOpenThemeModal={() => setShowThemeModal(true)}
            onToggleSapStrip={() => setShowSapStrip((v) => !v)}
            onToggleCalcWidget={() => setShowCalcWidget((v) => !v)}
            onToggleFocusMode={() => setFocusMode((v) => !v)}
            onToggleDensity={() => {
              const next = tableDensity === 'compact' ? 'comfortable' : 'compact';
              setTableDensity(next);
              saveTableDensity(next);
            }}
            sheetLayoutPrefs={excelSheetLayout}
            onChangeSheetLayoutPrefs={handleChangeExcelSheetLayout}
            onResetExcelGridSizing={handleResetExcelGridSizing}
            customResizedColCount={customCountForActiveTab}
            defaultBoxMaxHeightPx={defaultBoxMaxHeightPx}
            onChangeDefaultBoxMaxHeightPx={setDefaultBoxMaxHeightPx}
            onAdjustZoom={(delta) =>
              handleChangeDisplaySize({
                ...displaySize,
                uiScalePct: Math.min(115, Math.max(85, displaySize.uiScalePct + delta)),
              })
            }
            onResetZoom100={handleResetActualSize}
            onUndoSnapshot={handleRestoreUndoSnapshot}
            onPrintCurrent={() => window.print()}
            onRemoveDemoOrReset={handleRemoveDemoOrResetData}
            onHardReset={handleHardResetEverything}
            onSwitchToSapMode={toggleSapWorkspaceMode}
            onSwitchToOsMode={toggleOsWorkspaceMode}
            onSwitchToAppleOsMode={() => activateOsEdition('apple_os')}
            onSwitchToColorOsMode={() => activateOsEdition('color_os')}
            onSwitchToWindowsOsMode={() => activateOsEdition('windows_os')}
            onApplyLaptopComfort={handleApplyLaptopComfort}
            canGoBack={canGoBack}
            onGoBack={() => {
              void handleGoBackStep();
            }}
            onOpenRemoteBot={() => setShowRemoteBotModal(true)}
            remoteBotRunning={Boolean(vl01nBotStatus?.running || remoteRelayState?.botRunning)}
            remotePcOnline={Boolean(
              remoteRelayState && Date.now() - (remoteRelayState.pcOnlineAtMs || 0) < 300000
            )}
          />
        ) : sapWorkspaceMode && !focusMode ? (
          <SapTopShellBar
            appBrandTitle={appBrandTitle}
            activeTab={visualActiveTab}
            activeSheetMeta={activeNavMeta}
            navItems={excelVisibleNavItems}
            onSelectTab={switchTabInstant}
            floorplanTab={sapFloorplanTab}
            onChangeFloorplanTab={setSapFloorplanTab}
            ribbonCollapsed={sapRibbonCollapsed}
            onToggleRibbonCollapsed={() => setSapRibbonCollapsed((v) => !v)}
            focusedCell={excelFocusedCell}
            deskMode={deskMode}
            onCycleDeskMode={() => {
              const modes: DeskMode[] = ['BILLING', 'GODOWN', 'GATE'];
              const nextMode = modes[(modes.indexOf(deskMode) + 1) % modes.length];
              setDeskMode(nextMode);
              setShowAllDeskTabs(false);
              const allowed = DESK_MODE_TABS[nextMode];
              if (allowed && !allowed.includes(activeTab)) setActiveTab(allowed[0]);
              pushToast('info', `Role Desk → ${nextMode}`, `Switched workspace mode to ${nextMode}.`);
            }}
            onSelectDeskMode={(modeId) => {
              setDeskMode(modeId);
              setShowAllDeskTabs(false);
              const allowed = DESK_MODE_TABS[modeId];
              if (allowed && !allowed.includes(activeTab)) setActiveTab(allowed[0]);
            }}
            userRolePreset={userRolePreset}
            onSelectRolePreset={(preset) => {
              setUserRolePreset(preset);
              setShowAllDeskTabs(false);
              const allowed = ROLE_PRESET_TABS[preset];
              if (allowed && !allowed.includes(activeTab)) setActiveTab(allowed[0]);
            }}
            rolePresetLabels={ROLE_PRESET_LABELS}
            showAllDeskTabs={showAllDeskTabs}
            onToggleShowAllDeskTabs={() => setShowAllDeskTabs((v) => !v)}
            distinctDemandCount={distinctDemandCount}
            pendingRowCount={cleanedData.length}
            archiveRowCount={archive.length}
            backupsCount={backups.length}
            auditIssueCount={dailyAuditIssues.length}
            hasAuditError={dailyAuditIssues.some((i) => i.severity === 'error')}
            hasActiveDemand={Boolean(currentMatrix)}
            hasSingleDemand={Boolean(currentMatrix && !currentMatrix.isMultiDemand)}
            userDisplayName={
              firebaseUser ? firebaseUser.displayName || firebaseUser.email || 'Account' : null
            }
            userRoleLabel={(userProfile?.role || 'USER').toUpperCase()}
            isCurrentUserAdmin={isCurrentUserAdmin}
            cloudWorkspace={cloudWorkspace}
            watchActive={watchActive}
            watchNeedsResume={watchNeedsPermissionResume}
            watchFolderLabel={watchConfig.folderLabel}
            hasActiveSupervisorPin={hasActiveSupervisorPin}
            lastSapRecoSnapshot={lastSapRecoSnapshot}
            undoSnapshots={undoSnapshots}
            tableDensity={tableDensity}
            uiScalePct={displaySize.uiScalePct}
            focusMode={focusMode}
            showSapStrip={showSapStrip}
            showCalcWidget={showCalcWidget}
            isDemoData={isDemoData}
            colorCounter={colorCounter}
            onExitSapMode={toggleSapWorkspaceMode}
            onSwitchToExcelMode={toggleExcelWorkspaceMode}
            onSwitchToOsMode={toggleOsWorkspaceMode}
            onSwitchToAppleOsMode={() => activateOsEdition('apple_os')}
            onSwitchToColorOsMode={() => activateOsEdition('color_os')}
            onSwitchToWindowsOsMode={() => activateOsEdition('windows_os')}
            onApplyLaptopComfort={handleApplyLaptopComfort}
            onOpenQuickPopup={() => {
              if (showQuickInputPopup) setShowQuickInputPopup(false);
              else openQuickInputPopup('focus-vehicle');
            }}
            onImportPending={() => fileInputRef.current?.click()}
            onSaveDemand={handleSaveEditedDemand}
            onApplyAllAndSync={handleApplyAllAndSync}
            onExportWorkbook={handleExportWorkbookSafe}
            onExportCurrentSheet={() => {
              if (currentMatrix) void handleExportCurrentSheetSafe(currentMatrix);
            }}
            onExportWorkspaceJson={handleExportFullWorkspaceJson}
            onOpenSpotlight={() => {
              setSpotlightTCodeHint(false);
              setShowSpotlight(true);
            }}
            onOpenGlobalSearch={() => setShowGlobalSearch(true)}
            onOpenAuthModal={() => {
              setAuthModalTab(firebaseUser ? 'profile' : 'login');
              setShowAuthModal(true);
            }}
            onOpenMultiSapDrop={() => setShowMultiSapDropModal(true)}
            onOpenDailyAudit={() => setShowDailyAuditModal(true)}
            onOpenVl06oSnapshot={() => {
              if (lastSapRecoSnapshot) {
                openSapBillingWithTab(
                  lastSapRecoSnapshot.result.mismatches.length > 0 ? 'mismatches' : 'date_summary'
                );
              }
            }}
            onOpenBulkObd={() => setShowBulkObdModal(true)}
            onOpenWatchFolder={() => setShowWatchFolderModal(true)}
            onResumeWatchPermission={() => {
              void handleResumeBrowserWatchPermission();
            }}
            onOpenDeliveryBilling={() => setShowDeliveryBillingModal(true)}
            onOpenBrandStamp={() => setShowBrandStampModal(true)}
            onOpenEodWizard={() => setShowEodWizard(true)}
            onOpenExcelMacro={() => setShowExcelMacroModal(true)}
            onOpenSkippedOrders={() => setShowSkippedOrdersModal(true)}
            onOpenQrScanner={() => setShowQrScannerModal(true)}
            onOpenBackupModal={() => setShowBackupModal(true)}
            onOpenCloudModal={() => setShowCloudModal(true)}
            onOpenSupervisorPin={() => setSupervisorPinModalMode('manage')}
            onOpenAdminModal={() => setShowAdminModal(true)}
            onOpenUserGuide={() => setShowUserGuideModal(true)}
            onOpenOfflinePortable={() => setShowOfflinePortableModal(true)}
            onOpenShortcuts={() => setShowShortcutsModal(true)}
            onOpenThemeModal={() => setShowThemeModal(true)}
            onToggleSapStrip={() => setShowSapStrip((v) => !v)}
            onToggleCalcWidget={() => setShowCalcWidget((v) => !v)}
            onToggleFocusMode={() => setFocusMode((v) => !v)}
            onToggleDensity={() => {
              const next = tableDensity === 'compact' ? 'comfortable' : 'compact';
              setTableDensity(next);
              saveTableDensity(next);
            }}
            sheetLayoutPrefs={excelSheetLayout}
            onChangeSheetLayoutPrefs={handleChangeExcelSheetLayout}
            onResetGridSizing={handleResetExcelGridSizing}
            customResizedColCount={customCountForActiveTab}
            defaultBoxMaxHeightPx={defaultBoxMaxHeightPx}
            onChangeDefaultBoxMaxHeightPx={setDefaultBoxMaxHeightPx}
            onAdjustZoom={(delta) =>
              handleChangeDisplaySize({
                ...displaySize,
                uiScalePct: Math.min(115, Math.max(85, displaySize.uiScalePct + delta)),
              })
            }
            onResetZoom100={handleResetActualSize}
            onUndoSnapshot={handleRestoreUndoSnapshot}
            onPrintCurrent={() => window.print()}
            onRemoveDemoOrReset={handleRemoveDemoOrResetData}
            onHardReset={handleHardResetEverything}
            onNotifyInvalidTCode={(code) =>
              pushToast('info', `SAP T-Code: ${code}`, 'Valid T-Codes: ZQI01, VL01N, VL10B, VL06O, VA05N, MB52, VF04, XD03.')
            }
            canGoBack={canGoBack}
            onGoBack={() => {
              void handleGoBackStep();
            }}
            onOpenRemoteBot={() => setShowRemoteBotModal(true)}
            remoteBotRunning={Boolean(vl01nBotStatus?.running || remoteRelayState?.botRunning)}
            remotePcOnline={Boolean(
              remoteRelayState && Date.now() - (remoteRelayState.pcOnlineAtMs || 0) < 300000
            )}
          />
        ) : osWorkspaceMode && !focusMode ? (
          <OsTopMenuBar
            appBrandTitle={appBrandTitle}
            activeTab={visualActiveTab}
            activeSheetMeta={activeNavMeta}
            navItems={excelVisibleNavItems}
            onSelectTab={(tabId) => {
              switchTabInstant(tabId);
              setOsDesktopMinimized(false);
            }}
            getTabCountLabel={(id) => getTabCountLabel(id) || ''}
            deskMode={deskMode}
            onSelectDeskMode={(modeId) => {
              setDeskMode(modeId);
              setShowAllDeskTabs(false);
              const allowed = DESK_MODE_TABS[modeId];
              if (allowed && !allowed.includes(activeTab)) setActiveTab(allowed[0]);
            }}
            userRolePreset={userRolePreset}
            onSelectRolePreset={(preset) => {
              setUserRolePreset(preset);
              setShowAllDeskTabs(false);
              const allowed = ROLE_PRESET_TABS[preset];
              if (allowed && !allowed.includes(activeTab)) setActiveTab(allowed[0]);
            }}
            rolePresetLabels={ROLE_PRESET_LABELS}
            showAllDeskTabs={showAllDeskTabs}
            onToggleShowAllDeskTabs={() => setShowAllDeskTabs((v) => !v)}
            distinctDemandCount={distinctDemandCount}
            pendingRowCount={cleanedData.length}
            archiveRowCount={archive.length}
            backupsCount={backups.length}
            auditIssueCount={dailyAuditIssues.length}
            hasAuditError={dailyAuditIssues.some((i) => i.severity === 'error')}
            hasActiveDemand={Boolean(currentMatrix)}
            hasSingleDemand={Boolean(currentMatrix && !currentMatrix.isMultiDemand)}
            userDisplayName={
              firebaseUser ? firebaseUser.displayName || firebaseUser.email || 'Account' : null
            }
            userRoleLabel={(userProfile?.role || 'USER').toUpperCase()}
            isCurrentUserAdmin={isCurrentUserAdmin}
            cloudWorkspace={cloudWorkspace}
            watchActive={watchActive}
            watchNeedsResume={watchNeedsPermissionResume}
            watchFolderLabel={watchConfig.folderLabel}
            hasActiveSupervisorPin={hasActiveSupervisorPin}
            lastSapRecoSnapshot={lastSapRecoSnapshot}
            undoSnapshots={undoSnapshots}
            tableDensity={tableDensity}
            uiScalePct={displaySize.uiScalePct}
            showSapStrip={showSapStrip}
            showCalcWidget={showCalcWidget}
            isDemoData={isDemoData}
            colorCounter={colorCounter}
            flexToolbarOpen={flexToolbarOpen}
            onToggleFlexToolbar={handleToggleFlexToolbar}
            osEdition={osEdition}
            onChangeOsEdition={handleChangeOsEdition}
            wallpaperId={osWallpaperId}
            onChangeWallpaper={handleChangeOsWallpaper}
            desktopMinimized={osDesktopMinimized}
            onToggleDesktopMinimized={() => setOsDesktopMinimized((v) => !v)}
            windowMaximized={osWindowMaximized}
            onToggleWindowMaximized={() => setOsWindowMaximized((v) => !v)}
            startMenuOpen={osStartMenuOpen}
            onToggleStartMenu={() => setOsStartMenuOpen((v) => !v)}
            onCloseStartMenu={() => setOsStartMenuOpen(false)}
            onExitOsMode={toggleOsWorkspaceMode}
            onSwitchToSapMode={toggleSapWorkspaceMode}
            onSwitchToExcelMode={toggleExcelWorkspaceMode}
            onApplyLaptopComfort={handleApplyLaptopComfort}
            onOpenQuickPopup={() => {
              if (showQuickInputPopup) setShowQuickInputPopup(false);
              else openQuickInputPopup('focus-vehicle');
            }}
            onImportPending={() => fileInputRef.current?.click()}
            onSaveDemand={handleSaveEditedDemand}
            onApplyAllAndSync={handleApplyAllAndSync}
            onExportWorkbook={handleExportWorkbookSafe}
            onExportCurrentSheet={() => {
              if (currentMatrix) void handleExportCurrentSheetSafe(currentMatrix);
            }}
            onExportWorkspaceJson={handleExportFullWorkspaceJson}
            onOpenSpotlight={() => {
              setSpotlightTCodeHint(false);
              setShowSpotlight(true);
            }}
            onOpenGlobalSearch={() => setShowGlobalSearch(true)}
            onOpenAuthModal={() => {
              setAuthModalTab(firebaseUser ? 'profile' : 'login');
              setShowAuthModal(true);
            }}
            onOpenMultiSapDrop={() => setShowMultiSapDropModal(true)}
            onOpenDailyAudit={() => setShowDailyAuditModal(true)}
            onOpenVl06oSnapshot={() => {
              if (lastSapRecoSnapshot) {
                openSapBillingWithTab(
                  lastSapRecoSnapshot.result.mismatches.length > 0 ? 'mismatches' : 'date_summary'
                );
              }
            }}
            onOpenBulkObd={() => setShowBulkObdModal(true)}
            onOpenWatchFolder={() => setShowWatchFolderModal(true)}
            onResumeWatchPermission={() => {
              void handleResumeBrowserWatchPermission();
            }}
            onOpenDeliveryBilling={() => setShowDeliveryBillingModal(true)}
            onOpenBrandStamp={() => setShowBrandStampModal(true)}
            onOpenEodWizard={() => setShowEodWizard(true)}
            onOpenExcelMacro={() => setShowExcelMacroModal(true)}
            onOpenSkippedOrders={() => setShowSkippedOrdersModal(true)}
            onOpenQrScanner={() => setShowQrScannerModal(true)}
            onOpenBackupModal={() => setShowBackupModal(true)}
            onOpenCloudModal={() => setShowCloudModal(true)}
            onOpenSupervisorPin={() => setSupervisorPinModalMode('manage')}
            onOpenAdminModal={() => setShowAdminModal(true)}
            onOpenUserGuide={() => setShowUserGuideModal(true)}
            onOpenOfflinePortable={() => setShowOfflinePortableModal(true)}
            onOpenShortcuts={() => setShowShortcutsModal(true)}
            onOpenThemeModal={() => setShowThemeModal(true)}
            onToggleSapStrip={() => setShowSapStrip((v) => !v)}
            onToggleCalcWidget={() => setShowCalcWidget((v) => !v)}
            onToggleFocusMode={() => setFocusMode((v) => !v)}
            onToggleDensity={() => {
              const next = tableDensity === 'compact' ? 'comfortable' : 'compact';
              setTableDensity(next);
              saveTableDensity(next);
            }}
            onAdjustZoom={(delta) =>
              handleChangeDisplaySize({
                ...displaySize,
                uiScalePct: Math.min(115, Math.max(85, displaySize.uiScalePct + delta)),
              })
            }
            onResetZoom100={handleResetActualSize}
            onUndoSnapshot={handleRestoreUndoSnapshot}
            onPrintCurrent={() => window.print()}
            onRemoveDemoOrReset={handleRemoveDemoOrResetData}
            onHardReset={handleHardResetEverything}
            onQuickSendAndCopyQueue={() => void handleQuickSendAndCopyQueue()}
            quickQueueCopied={quickQueueCopied}
            onOpenVl01nDemo={() => setShowVl01nDemoModal(true)}
            onOpenOsSettings={() => setOsSettingsOpen(true)}
            onOpenPowerMenu={() => setOsPowerMenuOpen(true)}
            onLockOsScreen={() => setOsLocked(true)}
            advanceSettings={osAdvanceSettings}
            onChangeAdvanceSettings={handleChangeOsAdvanceSettings}
            clipboardCount={osClipboardHistory.length}
            onOpenClipboardHistory={() => setOsClipboardOpen(true)}
            shiftNotesCount={osShiftNotes.length}
            onOpenShiftNotes={() => setOsShiftNotesOpen(true)}
            onCopyShiftBrief={handleCopyOsShiftBrief}
            canGoBack={canGoBack}
            onGoBack={() => {
              void handleGoBackStep();
            }}
            onOpenRemoteBot={() => setShowRemoteBotModal(true)}
            remoteBotRunning={Boolean(vl01nBotStatus?.running || remoteRelayState?.botRunning)}
            remotePcOnline={Boolean(
              remoteRelayState && Date.now() - (remoteRelayState.pcOnlineAtMs || 0) < 300000
            )}
          />
        ) : (
        /* Top Bar: Clean 2-tier layout prevents breadcrumb / tab overlap & horizontal clipping at all widths */
        <header className="no-print gd-header sticky top-0 z-30 w-full max-w-full bg-white border-b border-slate-200 px-3 lg:px-5 py-2 flex flex-col gap-1.5">
          {/* Tier 1: Breadcrumb + Right Action Buttons */}
          <div className="flex flex-wrap items-center justify-between gap-2 min-w-0 w-full">
            <div className="flex items-center gap-1.5 sm:gap-2.5 min-w-0">
              <button
                type="button"
                onClick={() => setSidebarOpen(true)}
                aria-label="Open navigation"
                className="lg:hidden p-1.5 text-slate-600 hover:text-slate-900 rounded-md hover:bg-slate-100 shrink-0"
              >
                <Menu className="w-5 h-5" />
              </button>
              {canGoBack && (
                <button
                  type="button"
                  onClick={() => {
                    void handleGoBackStep();
                  }}
                  title={`Wapas pichhli screen (${previousTabLabel || 'Back'}) par jayein`}
                  aria-label="Go Back"
                  className="gd-action-btn inline-flex items-center gap-1 px-2 py-1 text-xs font-bold text-slate-800 bg-slate-100 hover:bg-slate-200 border border-slate-300 rounded-md transition-colors whitespace-nowrap shrink-0"
                >
                  <ArrowLeft className="w-3.5 h-3.5" />
                  <span>Back</span>
                </button>
              )}
              <div className="flex items-center gap-1.5 text-sm min-w-0 whitespace-nowrap">
                <span className="hidden sm:inline text-slate-500 shrink-0">Operations</span>
                <span className="hidden sm:inline text-slate-300 shrink-0">/</span>
                <span className="font-semibold text-slate-900 truncate max-w-[140px] sm:max-w-[280px]">
                  {activeNavMeta.label}
                </span>
              </div>
            </div>

            <div className="flex flex-wrap items-center justify-end gap-1.5 min-w-0">
              <button
                type="button"
                onClick={() => setShowRemoteBotModal(true)}
                title="Phone ↔ Office PC Remote SAP Bot Control"
                className={`gd-action-btn inline-flex items-center gap-1 px-2 py-1.5 text-xs font-bold border rounded-md transition-colors whitespace-nowrap shrink-0 ${
                  vl01nBotStatus?.running || remoteRelayState?.botRunning
                    ? 'text-white bg-emerald-700 border-emerald-700 hover:bg-emerald-800'
                    : remoteRelayState && Date.now() - (remoteRelayState.pcOnlineAtMs || 0) < 300000
                    ? 'text-emerald-900 bg-emerald-50 border-emerald-300 hover:bg-emerald-100'
                    : 'text-white bg-indigo-600 border-indigo-700 hover:bg-indigo-700'
                }`}
              >
                <Bot className="w-3.5 h-3.5" />
                <span className="sm:hidden">Bot</span>
                <span className="hidden sm:inline">
                  {isPhoneClient ? 'Remote Bot' : 'Phone Remote'}
                </span>
              </button>
              <button
                type="button"
                onClick={toggleSapWorkspaceMode}
                title="1-Click SAP Latest Look: SAP S/4HANA Fiori Horizon view + T-Code Command Bar [F8]"
                className="gd-action-btn hidden md:inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-bold text-[#0057c2] bg-[#ebf3ff] border border-[#0070f2]/50 hover:bg-[#dbeafe] rounded-md transition-colors whitespace-nowrap shrink-0"
              >
                <Command className="w-3.5 h-3.5 text-[#0070f2]" />
                <span>SAP Latest</span>
                <kbd className="hidden xl:inline px-1 py-0.2 text-[9px] font-mono-num bg-white/85 text-[#0057c2] border border-[#0070f2]/30 rounded">
                  F8
                </kbd>
              </button>
              <button
                type="button"
                onClick={toggleExcelWorkspaceMode}
                title="1-Click Excel View: Pura App Excel Ribbon, Formula Bar, Gridlines aur Bottom Sheet Tabs me badlein [Ctrl+Alt+X]"
                className="gd-action-btn hidden md:inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-bold text-[#145331] bg-[#eaf4ee] border border-[#217346]/60 hover:bg-[#d9eadf] rounded-md transition-colors whitespace-nowrap shrink-0"
              >
                <FileSpreadsheet className="w-3.5 h-3.5 text-[#217346]" />
                <span>Excel View</span>
                <kbd className="hidden xl:inline px-1 py-0.2 text-[9px] font-mono-num bg-white/85 text-[#145331] border border-[#217346]/30 rounded">
                  Ctrl+Alt+X
                </kbd>
              </button>
              <button
                type="button"
                onClick={() => activateOsEdition('apple_os')}
                title="1-Click Apple macOS View: Frosted Menu Bar, Traffic Lights & Floating Dock [Ctrl+Alt+O]"
                className="gd-action-btn hidden md:inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-bold text-white bg-[#007aff] border border-[#0062cc] hover:bg-[#0062cc] rounded-md transition-colors whitespace-nowrap shrink-0"
              >
                <LayoutGrid className="w-3.5 h-3.5 text-white" />
                <span>Apple OS</span>
              </button>
              <button
                type="button"
                onClick={() => activateOsEdition('color_os')}
                title="1-Click ColorOS Aquamorphic View: Fluid Cloud, Teal Gradients & Pill Dock"
                className="gd-action-btn hidden md:inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-bold text-white bg-[#00a884] border border-[#008a6c] hover:bg-[#008a6c] rounded-md transition-colors whitespace-nowrap shrink-0"
              >
                <LayoutGrid className="w-3.5 h-3.5 text-white" />
                <span>ColorOS</span>
              </button>
              <button
                type="button"
                onClick={() => activateOsEdition('windows_os')}
                title="1-Click Windows 11 Pro View: Fluent Mica, Centered Taskbar & Snap Split"
                className="gd-action-btn hidden md:inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-bold text-white bg-[#0078d4] border border-[#005a9e] hover:bg-[#005a9e] rounded-md transition-colors whitespace-nowrap shrink-0"
              >
                <LayoutGrid className="w-3.5 h-3.5 text-white" />
                <span>Win 11</span>
              </button>
              <button
                type="button"
                onClick={handleToggleFlexToolbar}
                title="Har Table & Box ko Excel jaisa drag-to-resize & adjust karein (Col Width, Row Height, Table Box Height)"
                className={`gd-action-btn hidden md:inline-flex items-center gap-1 px-2 py-1.5 text-xs font-semibold border rounded-md transition-colors whitespace-nowrap shrink-0 ${
                  flexToolbarOpen
                    ? 'text-emerald-950 bg-emerald-100 border-emerald-400'
                    : 'text-slate-700 bg-white border-slate-300 hover:bg-slate-50'
                }`}
              >
                <SlidersHorizontal className="w-3.5 h-3.5 text-emerald-700" />
                <span className="hidden sm:inline">Table Flex</span>
              </button>
              <button
                type="button"
                onClick={() => {
                  if (showQuickInputPopup) setShowQuickInputPopup(false);
                  else openQuickInputPopup('focus-vehicle');
                }}
                title="Quick Input Popup Window (Ctrl+Enter = Create & Close · Alt+Shift+Backspace = Clear & Re-open) [F4]"
                className={`gd-action-btn hidden md:inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-semibold border rounded-md transition-colors whitespace-nowrap shrink-0 ${
                  showQuickInputPopup
                    ? 'text-white bg-indigo-700 border-indigo-700'
                    : 'text-white bg-indigo-600 border-indigo-700 hover:bg-indigo-700'
                }`}
              >
                <Layers className="w-3.5 h-3.5" />
                <span>Quick Popup</span>
                <kbd className="hidden sm:inline px-1 py-0.2 text-[9px] font-mono-num bg-white/20 text-white border border-white/25 rounded">
                  F4
                </kbd>
              </button>
              <button
                type="button"
                onClick={() => void handleQuickSendAndCopyQueue()}
                title="1-Click Send & Copy VL01N Queue (Today + All Pending Demands) directly to SAP Extension — no need to open SAP Punch List"
                className={`gd-action-btn hidden md:inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-bold border rounded-md transition-colors whitespace-nowrap shrink-0 ${
                  quickQueueCopied
                    ? 'text-white bg-emerald-700 border-emerald-800'
                    : 'text-white bg-teal-700 border-teal-800 hover:bg-teal-800'
                }`}
              >
                {quickQueueCopied ? (
                  <Check className="w-3.5 h-3.5" />
                ) : (
                  <Copy className="w-3.5 h-3.5" />
                )}
                <span>{quickQueueCopied ? 'Copied Q!' : 'Send & Copy Q'}</span>
              </button>
              <button
                type="button"
                onClick={() => setShowVl01nDemoModal(true)}
                title="Offline Interactive SAP VL01N Demo Sandbox: Batch Split, Multi-Batch, Suffix, Stock Short, Error Skip sab live test karein"
                className="gd-action-btn hidden md:inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-bold border border-amber-400 bg-amber-50 hover:bg-amber-100 text-amber-950 rounded-md transition-colors whitespace-nowrap shrink-0"
              >
                <Command className="w-3.5 h-3.5 text-amber-700" />
                <span>SAP Demo</span>
              </button>
              <button
                type="button"
                onClick={() => {
                  setAuthModalTab(firebaseUser ? 'profile' : 'login');
                  setShowAuthModal(true);
                }}
                title="Current User Login, New User, Reset & Forgot Password"
                className={`gd-action-btn inline-flex items-center gap-1 px-2 py-1.5 text-xs font-semibold border rounded-md transition-colors whitespace-nowrap shrink-0 ${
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
                onClick={() => setShowMultiSapDropModal(true)}
                title="1-Click Multi-File SAP Auto-Drop (FG Stock + Pending Orders + VL06O)"
                className="gd-action-btn hidden md:inline-flex items-center gap-1 px-2 py-1.5 text-xs font-semibold text-indigo-900 bg-indigo-50 border border-indigo-300 hover:bg-indigo-100 rounded-md transition-colors whitespace-nowrap shrink-0"
              >
                <Layers className="w-3.5 h-3.5 text-indigo-700" />
                <span className="hidden sm:inline">Multi-Drop SAP</span>
              </button>
              <button
                type="button"
                onClick={() => setShowDailyAuditModal(true)}
                title="One-Click Daily Dispatch Sanity & Audit Check"
                className={`gd-action-btn hidden md:inline-flex items-center gap-1 px-2 py-1.5 text-xs font-semibold border rounded-md transition-colors whitespace-nowrap shrink-0 ${
                  dailyAuditIssues.some((i) => i.severity === 'error')
                    ? 'text-red-950 bg-red-50 border-red-300 hover:bg-red-100'
                    : dailyAuditIssues.length > 0
                    ? 'text-amber-950 bg-amber-50 border-amber-300 hover:bg-amber-100'
                    : 'text-emerald-950 bg-emerald-50 border-emerald-300 hover:bg-emerald-100'
                }`}
              >
                <ShieldCheck className="w-3.5 h-3.5" />
                <span className="hidden sm:inline">Audit</span>
                <span className="font-mono-num text-[10px] px-1 rounded bg-white/85 border border-black/10">
                  {dailyAuditIssues.length}
                </span>
              </button>
              <div ref={mobileToolsPopoverRef} className="relative md:hidden shrink-0">
                <button
                  type="button"
                  onClick={() => setShowMobileToolsPopover((v) => !v)}
                  className="gd-action-btn inline-flex items-center gap-1 px-2 py-1.5 text-xs font-semibold text-slate-800 bg-slate-100 border border-slate-300 hover:bg-slate-200 rounded-md whitespace-nowrap"
                >
                  <Wrench className="w-3.5 h-3.5 text-slate-700" />
                  <span>Tools</span>
                </button>
                {showMobileToolsPopover && (
                  <div className="fixed inset-x-2.5 top-14 max-h-[78vh] overflow-y-auto bg-white border border-slate-200 rounded-lg shadow-2xl p-3 z-50 text-xs space-y-2">
                    <div className="flex items-center justify-between border-b border-slate-100 pb-1.5">
                      <span className="font-bold text-slate-900">Quick Dispatch Tools</span>
                      <button
                        type="button"
                        onClick={() => setShowMobileToolsPopover(false)}
                        className="p-0.5 text-slate-400 hover:text-slate-700"
                      >
                        <X className="w-4 h-4" />
                      </button>
                    </div>
                    <div className="grid grid-cols-2 gap-1.5">
                      <button
                        type="button"
                        onClick={() => {
                          setShowMobileToolsPopover(false);
                          setShowRemoteBotModal(true);
                        }}
                        className="col-span-2 px-2.5 py-2 text-left font-bold bg-emerald-700 text-white border border-emerald-800 rounded flex items-center justify-between gap-1.5"
                      >
                        <span className="flex items-center gap-1.5">
                          <Radio className="w-3.5 h-3.5" />
                          Remote SAP Bot (Phone ↔ PC)
                        </span>
                        <span className="text-[10px] bg-white/20 px-1.5 py-0.5 rounded">
                          {vl01nBotStatus?.running || remoteRelayState?.botRunning ? 'RUNNING' : 'OPEN'}
                        </span>
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          setShowMobileToolsPopover(false);
                          openQuickInputPopup('focus-vehicle');
                        }}
                        className="px-2.5 py-2 text-left font-semibold bg-indigo-600 text-white border border-indigo-700 rounded flex items-center gap-1.5"
                      >
                        <Layers className="w-3.5 h-3.5" /> Quick Popup [F4]
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          setShowMobileToolsPopover(false);
                          void handleQuickSendAndCopyQueue();
                        }}
                        className="px-2.5 py-2 text-left font-semibold bg-teal-700 text-white border border-teal-800 rounded flex items-center gap-1.5"
                      >
                        {quickQueueCopied ? (
                          <Check className="w-3.5 h-3.5" />
                        ) : (
                          <Copy className="w-3.5 h-3.5" />
                        )}{' '}
                        Send &amp; Copy Q
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          setShowMobileToolsPopover(false);
                          handleClearQuickInput({ reopenPopup: true, focusTarget: 'focus-vehicle' });
                        }}
                        className="px-2.5 py-2 text-left font-semibold bg-indigo-50 text-indigo-900 border border-indigo-200 rounded flex items-center gap-1.5"
                      >
                        <RotateCcw className="w-3.5 h-3.5" /> Clear → Popup
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          setShowMobileToolsPopover(false);
                          setShowDeliveryBillingModal(true);
                        }}
                        className="px-2.5 py-2 text-left font-semibold bg-blue-50 text-blue-900 border border-blue-200 rounded flex items-center gap-1.5"
                      >
                        <FileText className="w-3.5 h-3.5" /> Challan / Bill
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          setShowMobileToolsPopover(false);
                          setShowSkippedOrdersModal(true);
                        }}
                        className="px-2.5 py-2 text-left font-semibold bg-amber-50 text-amber-900 border border-amber-200 rounded flex items-center gap-1.5"
                      >
                        <ClipboardList className="w-3.5 h-3.5" /> Skipped Orders
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          setShowMobileToolsPopover(false);
                          setShowSpotlight(true);
                        }}
                        className="px-2.5 py-2 text-left font-semibold bg-indigo-50 text-indigo-900 border border-indigo-200 rounded flex items-center gap-1.5"
                      >
                        <Command className="w-3.5 h-3.5" /> Spotlight
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          setShowMobileToolsPopover(false);
                          setShowCalcWidget((v) => !v);
                        }}
                        className="px-2.5 py-2 text-left font-semibold bg-amber-50 text-amber-900 border border-amber-200 rounded flex items-center gap-1.5"
                      >
                        <Calculator className="w-3.5 h-3.5" /> Freight Calc
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          setShowMobileToolsPopover(false);
                          setShowSapStrip((v) => !v);
                        }}
                        className="px-2.5 py-2 text-left font-semibold bg-sky-50 text-sky-900 border border-sky-200 rounded flex items-center gap-1.5"
                      >
                        <ClipboardList className="w-3.5 h-3.5" /> SAP Strip
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          setShowMobileToolsPopover(false);
                          setShowQrScannerModal(true);
                        }}
                        className="px-2.5 py-2 text-left font-semibold bg-sky-50 text-sky-900 border border-sky-200 rounded flex items-center gap-1.5"
                      >
                        <ScanLine className="w-3.5 h-3.5" /> Scan QR
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          setShowMobileToolsPopover(false);
                          setShowWatchFolderModal(true);
                        }}
                        className="px-2.5 py-2 text-left font-semibold bg-emerald-50 text-emerald-900 border border-emerald-200 rounded flex items-center gap-1.5"
                      >
                        <FolderSync className="w-3.5 h-3.5" /> Watch Folder
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          setShowMobileToolsPopover(false);
                          setShowBackupModal(true);
                        }}
                        className="px-2.5 py-2 text-left font-semibold bg-slate-50 text-slate-900 border border-slate-200 rounded flex items-center gap-1.5"
                      >
                        <DatabaseBackup className="w-3.5 h-3.5" /> Backup / Trim
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          setShowMobileToolsPopover(false);
                          setShowBrandStampModal(true);
                        }}
                        className="px-2.5 py-2 text-left font-semibold bg-indigo-50 text-indigo-900 border border-indigo-200 rounded flex items-center gap-1.5"
                      >
                        <Stamp className="w-3.5 h-3.5" /> Stamp / Brand
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          setShowMobileToolsPopover(false);
                          setShowThemeModal(true);
                        }}
                        className="px-2.5 py-2 text-left font-semibold bg-slate-50 text-slate-900 border border-slate-200 rounded flex items-center gap-1.5"
                      >
                        <Palette className="w-3.5 h-3.5" /> Theme / Size
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          setShowMobileToolsPopover(false);
                          setShowAdminModal(true);
                        }}
                        className="px-2.5 py-2 text-left font-semibold bg-purple-50 text-purple-900 border border-purple-200 rounded flex items-center gap-1.5"
                      >
                        <ShieldAlert className="w-3.5 h-3.5" /> Admin
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          setShowMobileToolsPopover(false);
                          toggleSapWorkspaceMode();
                        }}
                        className="px-2.5 py-2 text-left font-bold bg-[#ebf3ff] text-[#0057c2] border border-[#0070f2]/45 rounded flex items-center gap-1.5"
                      >
                        <Command className="w-3.5 h-3.5 text-[#0070f2]" /> SAP Latest [F8]
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          setShowMobileToolsPopover(false);
                          toggleExcelWorkspaceMode();
                        }}
                        className="px-2.5 py-2 text-left font-bold bg-[#eaf4ee] text-[#145331] border border-[#217346]/50 rounded flex items-center gap-1.5"
                      >
                        <FileSpreadsheet className="w-3.5 h-3.5 text-[#217346]" /> Excel View
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          setShowMobileToolsPopover(false);
                          activateOsEdition('apple_os');
                        }}
                        className="px-2.5 py-2 text-left font-bold bg-[#007aff] text-white border border-[#0062cc] rounded flex items-center gap-1.5"
                      >
                        <LayoutGrid className="w-3.5 h-3.5 text-white" /> Apple OS
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          setShowMobileToolsPopover(false);
                          activateOsEdition('color_os');
                        }}
                        className="px-2.5 py-2 text-left font-bold bg-[#00a884] text-white border border-[#008a6c] rounded flex items-center gap-1.5"
                      >
                        <LayoutGrid className="w-3.5 h-3.5 text-white" /> ColorOS
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          setShowMobileToolsPopover(false);
                          activateOsEdition('windows_os');
                        }}
                        className="px-2.5 py-2 text-left font-bold bg-[#0078d4] text-white border border-[#005a9e] rounded flex items-center gap-1.5"
                      >
                        <LayoutGrid className="w-3.5 h-3.5 text-white" /> Win 11 Pro
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          setShowMobileToolsPopover(false);
                          setShowUserGuideModal(true);
                        }}
                        className="px-2.5 py-2 text-left font-semibold bg-amber-50 text-amber-900 border border-amber-200 rounded flex items-center gap-1.5"
                      >
                        <BookOpen className="w-3.5 h-3.5" /> Guide PDF
                      </button>
                    </div>
                  </div>
                )}
              </div>
              {!cleanWorkMode && (
                <>
                  <button
                    type="button"
                    onClick={() => setShowAdminModal(true)}
                    title="Admin Console, Desk Lock & App Health Check"
                    className={`gd-action-btn hidden md:inline-flex items-center gap-1 px-2 py-1.5 text-xs font-semibold border rounded-md transition-colors whitespace-nowrap shrink-0 ${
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
                    className="gd-action-btn hidden md:inline-flex items-center gap-1 px-2 py-1.5 text-xs font-semibold text-blue-900 bg-blue-50 border border-blue-300 hover:bg-blue-100 rounded-md transition-colors whitespace-nowrap shrink-0"
                  >
                    <FileText className="w-3.5 h-3.5 text-blue-700" />
                    <span className="hidden md:inline">Challan / Bill</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => setShowBrandStampModal(true)}
                    title="App Name, Firm Profile, Digital Stamp & Signature Setup"
                    className="gd-action-btn hidden md:inline-flex items-center gap-1 px-2 py-1.5 text-xs font-semibold text-indigo-900 bg-indigo-50 border border-indigo-300 hover:bg-indigo-100 rounded-md transition-colors whitespace-nowrap shrink-0"
                  >
                    <Stamp className="w-3.5 h-3.5 text-indigo-700" />
                    <span className="hidden xl:inline">Stamp / Brand</span>
                  </button>
                  <div className="hidden md:inline-flex items-center gap-1.5">
                    <SoundControlsPopover />
                    <OfflineIndicator />
                  </div>
                </>
              )}
              {watchNeedsPermissionResume && watchConfig.folderLabel && (
                <button
                  type="button"
                  onClick={() => {
                    void handleResumeBrowserWatchPermission();
                  }}
                  title={`Browser refresh ke baad "${watchConfig.folderLabel}" folder ko 1-click me dobara permission dein`}
                  className="gd-action-btn inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-semibold text-amber-950 bg-amber-100 border border-amber-400 hover:bg-amber-200 rounded-md transition-colors whitespace-nowrap shrink-0"
                >
                  <FolderSync className="w-3.5 h-3.5 text-amber-800" />
                  <span>Resume Watch</span>
                </button>
              )}
              {!cleanWorkMode && (
                <button
                  type="button"
                  onClick={() => setShowWatchFolderModal(true)}
                  title="SAP Fiori PC Watch Folder Auto-Sync"
                  className={`gd-action-btn hidden md:inline-flex items-center gap-1 px-2 py-1.5 text-xs font-semibold border rounded-md transition-colors whitespace-nowrap shrink-0 ${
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
              )}
              {lastSapRecoSnapshot && (
                <button
                  type="button"
                  onClick={() =>
                    openSapBillingWithTab(
                      lastSapRecoSnapshot.result.mismatches.length > 0
                        ? 'mismatches'
                        : 'date_summary'
                    )
                  }
                  title={`Saved / Background VL06O Match Result (${lastSapRecoSnapshot.parsedPayload.fileName}) — bina Excel re-upload kiye result kholein`}
                  className={`gd-action-btn inline-flex items-center gap-1 px-2 py-1.5 text-xs font-semibold border rounded-md transition-colors whitespace-nowrap shrink-0 ${
                    lastSapRecoSnapshot.result.mismatches.length > 0
                      ? 'text-red-950 bg-red-50 border-red-300 hover:bg-red-100'
                      : 'text-emerald-950 bg-emerald-50 border-emerald-300 hover:bg-emerald-100'
                  }`}
                >
                  <FileSpreadsheet className="w-3.5 h-3.5" />
                  <span className="hidden sm:inline">VL06O Result</span>
                  {lastSapRecoSnapshot.result.mismatches.length > 0 && (
                    <span className="font-mono-num text-[10px] px-1 rounded bg-red-200 text-red-950">
                      {lastSapRecoSnapshot.result.mismatches.length}
                    </span>
                  )}
                </button>
              )}
              {!cleanWorkMode && (
                <>
                  <div className="hidden md:inline-flex">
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
                  </div>
                  <button
                    type="button"
                    onClick={() => setShowSkippedOrdersModal(true)}
                    title="Fast Skipped Orders Quick Add Drawer [Ctrl+Alt+S]"
                    className="gd-action-btn hidden md:inline-flex items-center gap-1 px-2 py-1.5 text-xs font-semibold text-amber-950 bg-amber-50 border border-amber-300 hover:bg-amber-100 rounded-md transition-colors whitespace-nowrap shrink-0"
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
                    className="gd-action-btn hidden md:inline-flex items-center gap-1 px-2 py-1.5 text-xs font-medium text-sky-900 bg-sky-50 border border-sky-300 hover:bg-sky-100 rounded-md transition-colors whitespace-nowrap shrink-0"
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
                    className="gd-action-btn hidden md:inline-flex items-center gap-1 px-2 py-1.5 text-xs font-medium text-amber-900 bg-amber-50 border border-amber-300 hover:bg-amber-100 rounded-md transition-colors whitespace-nowrap shrink-0"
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
                    className="gd-action-btn hidden md:inline-flex items-center gap-1 px-2 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md transition-colors whitespace-nowrap shrink-0"
                  >
                    <Keyboard className="w-3.5 h-3.5 text-blue-700" />
                    <span className="hidden sm:inline">Shortcuts</span>
                    <kbd className="hidden lg:inline px-1 py-0.2 text-[9px] font-mono-num bg-slate-100 text-slate-600 border border-slate-300 rounded">
                      F1
                    </kbd>
                  </button>
                </>
              )}
              {undoSnapshots.length > 0 && (
                <div ref={undoPopoverRef} className="relative shrink-0">
                  <div className="inline-flex items-center">
                    <button
                      type="button"
                      onClick={() => handleRestoreUndoSnapshot(undoSnapshots[0].id)}
                      title={`1-Click Undo: ${undoSnapshots[0].label} (${undoSnapshots[0].detail})`}
                      className="gd-action-btn inline-flex items-center gap-1 px-2 py-1.5 text-xs font-semibold text-amber-950 bg-amber-100 border border-amber-400 hover:bg-amber-200 rounded-l-md transition-colors whitespace-nowrap"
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
                      className="gd-action-btn inline-flex items-center px-1.5 py-1.5 text-xs font-semibold text-amber-950 bg-amber-100 border border-l-0 border-amber-400 hover:bg-amber-200 rounded-r-md transition-colors"
                    >
                      <History className="w-3.5 h-3.5 text-amber-800" />
                    </button>
                  </div>

                  {showUndoPopover && (
                    <div className="fixed inset-x-2.5 top-14 max-h-[82vh] overflow-y-auto md:inset-x-auto md:right-4 md:top-16 md:w-80 bg-white border border-slate-200 rounded-lg shadow-2xl p-3 z-50 text-xs space-y-2">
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
                  className={`gd-action-btn inline-flex items-center gap-1 px-2 py-1.5 text-xs font-medium border rounded-md transition-colors whitespace-nowrap shrink-0 ${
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
                  <div className="fixed inset-x-2.5 top-14 max-h-[82vh] overflow-y-auto md:inset-x-auto md:right-4 md:top-16 md:w-96 bg-white border border-slate-200 rounded-lg shadow-2xl p-3.5 z-50 text-xs space-y-3">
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

                    {/* All Screen Elements & Tab Groups Quick Size Controls */}
                    <div className="space-y-1.5 pt-1 border-t border-slate-100">
                      <div className="flex items-center justify-between gap-1">
                        <span className="font-semibold text-slate-700">
                          Screen &amp; Tab Groups Size
                        </span>
                        <span className="font-mono-num text-[10px] text-slate-500">
                          9 groups · live
                        </span>
                      </div>
                      <DisplayElementCustomizer
                        displaySize={displaySize}
                        onChangeDisplaySize={handleChangeDisplaySize}
                        activeGroup={activeTabGroupTab}
                        onChangeActiveGroup={setActiveTabGroupTab}
                        showScopeToggle
                      />
                    </div>

                    {/* Default, Apply & Reset Actual Size Footer */}
                    <div className="pt-2 border-t border-slate-200 flex flex-wrap items-center justify-between gap-1.5">
                      <div className="flex flex-wrap items-center gap-1.5">
                        <button
                          type="button"
                          onClick={handleApplyDefaultDisplaySize}
                          disabled={isDefaultDisplaySizeMatch}
                          title="Revert all display changes back to your saved default"
                          className="px-2 py-1 text-[11px] font-medium text-slate-700 bg-slate-100 hover:bg-slate-200 rounded disabled:opacity-45 whitespace-nowrap"
                        >
                          Restore Default
                        </button>
                        <button
                          type="button"
                          onClick={handleApplyMobileFit}
                          title="Mobile Phone Fit (85% UI Zoom, Compact Tables & Fullscreen Modals)"
                          className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold text-emerald-900 bg-emerald-50 border border-emerald-300 hover:bg-emerald-100 rounded whitespace-nowrap"
                        >
                          <Smartphone className="w-3 h-3" />
                          Mobile 85%
                        </button>
                        <button
                          type="button"
                          onClick={handleApplyLaptopComfort}
                          title="Laptop Comfort Fit (1366px / 1440px comfortable table & button spacing) [Ctrl+Alt+7]"
                          className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold text-[#0057c2] bg-[#ebf3ff] border border-[#0070f2]/40 hover:bg-[#dbeafe] rounded whitespace-nowrap"
                        >
                          <Monitor className="w-3 h-3" />
                          Laptop Fit
                        </button>
                        <button
                          type="button"
                          onClick={handleResetActualSize}
                          disabled={isActualNativeDisplaySize}
                          title="Reset to 100% Actual Size [Ctrl+Alt+0]"
                          className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold text-slate-700 bg-white border border-slate-300 hover:bg-slate-100 rounded disabled:opacity-45 whitespace-nowrap"
                        >
                          <Minimize2 className="w-3 h-3" />
                          Reset 100%
                        </button>
                      </div>
                      <div className="flex flex-wrap items-center gap-1.5">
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
                          onClick={handleApplyDisplaySizeAndClose}
                          className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold text-white bg-emerald-700 hover:bg-emerald-800 rounded whitespace-nowrap"
                        >
                          <CheckCircle2 className="w-3 h-3" />
                          Apply &amp; Close
                        </button>
                      </div>
                    </div>
                  </div>
                )}
              </div>
              {!focusMode && displaySize.tabBarLayout === 'hidden' && (
                <button
                  type="button"
                  onClick={() =>
                    handleChangeDisplaySize({ ...displaySize, tabBarLayout: 'scroll' })
                  }
                  title="Show Adjustable Top Tab Button Bar"
                  className="gd-action-btn inline-flex items-center gap-1 px-2 py-1.5 text-xs font-semibold text-blue-900 bg-blue-50 border border-blue-300 hover:bg-blue-100 rounded-md transition-colors whitespace-nowrap shrink-0"
                >
                  <LayoutGrid className="w-3.5 h-3.5 text-blue-700" />
                  <span className="hidden sm:inline">Show Tabs</span>
                </button>
              )}
              {!cleanWorkMode && (
                <>
                  <button
                    type="button"
                    onClick={() => {
                      setSpotlightTCodeHint(true);
                      setShowSpotlight(true);
                    }}
                    title="Universal SAP T-Code, Sheet & Command Search [/ or Ctrl+Space or F9]"
                    className="gd-action-btn hidden md:inline-flex items-center gap-1 px-2 py-1.5 text-xs font-semibold text-indigo-900 bg-indigo-50 border border-indigo-300 hover:bg-indigo-100 rounded-md transition-colors whitespace-nowrap shrink-0"
                  >
                    <Command className="w-3.5 h-3.5 text-indigo-700" />
                    <span className="hidden sm:inline">T-Code / Search</span>
                    <kbd className="hidden xl:inline px-1 py-0.2 text-[9px] font-mono-num bg-white/80 text-indigo-900 border border-indigo-200 rounded">
                      /
                    </kbd>
                  </button>
                  <button
                    type="button"
                    onClick={() => setShowSapStrip((v) => !v)}
                    title="Mini Floating SAP Quick-Punch Strip (Next SO + VL01N Items + Mark OBD)"
                    className={`gd-action-btn hidden md:inline-flex items-center gap-1 px-2 py-1.5 text-xs font-medium border rounded-md transition-colors whitespace-nowrap shrink-0 ${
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
                    className={`gd-action-btn hidden md:inline-flex items-center gap-1 px-2 py-1.5 text-xs font-medium border rounded-md transition-colors whitespace-nowrap shrink-0 ${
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
                    className={`gd-action-btn hidden md:inline-flex items-center gap-1 px-2 py-1.5 text-xs font-medium border rounded-md transition-colors whitespace-nowrap shrink-0 ${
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
                    className="gd-action-btn hidden md:inline-flex items-center gap-1 px-2 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md transition-colors whitespace-nowrap shrink-0"
                  >
                    <Palette className="w-3.5 h-3.5" />
                    <span className="hidden sm:inline">Theme</span>
                  </button>
                </>
              )}
              {cleanWorkMode && (
                <div ref={desktopToolsPopoverRef} className="relative hidden md:inline-flex shrink-0">
                  <button
                    type="button"
                    onClick={() => setShowDesktopToolsPopover((v) => !v)}
                    title="Baaki sabhi Dispatch & System Tools yahan 1 click me kholein (Admin, Challan/Bill, Stamp, Watch Folder, Skipped, QR, Offline App, Spotlight, Calc, Theme)"
                    className={`gd-action-btn inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-semibold border rounded-md transition-colors whitespace-nowrap ${
                      showDesktopToolsPopover
                        ? 'text-slate-900 bg-slate-200 border-slate-400'
                        : 'text-slate-700 bg-slate-50 border-slate-300 hover:bg-slate-100'
                    }`}
                  >
                    <Wrench className="w-3.5 h-3.5 text-slate-700" />
                    <span>Tools</span>
                    <ChevronDown className="w-3 h-3 text-slate-500" />
                  </button>
                  {showDesktopToolsPopover && (
                    <div className="fixed right-4 top-14 w-[410px] max-w-[92vw] max-h-[82vh] overflow-y-auto bg-white border border-slate-200 rounded-lg shadow-2xl p-3 z-50 text-xs space-y-2.5">
                      <div className="flex items-center justify-between border-b border-slate-100 pb-1.5">
                        <span className="font-bold text-slate-900">All Workspace &amp; Print Tools</span>
                        <div className="flex items-center gap-2">
                          <SoundControlsPopover />
                          <OfflineIndicator />
                          <button
                            type="button"
                            onClick={() => setShowDesktopToolsPopover(false)}
                            className="p-0.5 text-slate-400 hover:text-slate-700"
                          >
                            <X className="w-4 h-4" />
                          </button>
                        </div>
                      </div>
                      <div className="grid grid-cols-2 gap-1.5">
                        <button
                          type="button"
                          onClick={() => {
                            setShowDesktopToolsPopover(false);
                            setShowDeliveryBillingModal(true);
                          }}
                          className="px-2.5 py-2 text-left font-semibold bg-blue-50 text-blue-900 border border-blue-200 rounded hover:bg-blue-100 flex items-center gap-1.5"
                        >
                          <FileText className="w-3.5 h-3.5" /> Challan / Bill PDF
                        </button>
                        <button
                          type="button"
                          onClick={() => {
                            setShowDesktopToolsPopover(false);
                            setShowBrandStampModal(true);
                          }}
                          className="px-2.5 py-2 text-left font-semibold bg-indigo-50 text-indigo-900 border border-indigo-200 rounded hover:bg-indigo-100 flex items-center gap-1.5"
                        >
                          <Stamp className="w-3.5 h-3.5" /> Stamp / Brand
                        </button>
                        <button
                          type="button"
                          onClick={() => {
                            setShowDesktopToolsPopover(false);
                            setShowSkippedOrdersModal(true);
                          }}
                          className="px-2.5 py-2 text-left font-semibold bg-amber-50 text-amber-950 border border-amber-200 rounded hover:bg-amber-100 flex items-center gap-1.5"
                        >
                          <ClipboardList className="w-3.5 h-3.5" /> Skipped [Ctrl+Alt+S]
                        </button>
                        <button
                          type="button"
                          onClick={() => {
                            setShowDesktopToolsPopover(false);
                            setShowWatchFolderModal(true);
                          }}
                          className="px-2.5 py-2 text-left font-semibold bg-emerald-50 text-emerald-900 border border-emerald-200 rounded hover:bg-emerald-100 flex items-center gap-1.5"
                        >
                          <FolderSync className="w-3.5 h-3.5" /> {watchActive ? 'Watching Folder' : 'Watch Folder'}
                        </button>
                        <button
                          type="button"
                          onClick={() => {
                            setShowDesktopToolsPopover(false);
                            setShowSpotlight(true);
                          }}
                          className="px-2.5 py-2 text-left font-semibold bg-indigo-50 text-indigo-900 border border-indigo-200 rounded hover:bg-indigo-100 flex items-center gap-1.5"
                        >
                          <Command className="w-3.5 h-3.5" /> Spotlight [Ctrl+Space]
                        </button>
                        <button
                          type="button"
                          onClick={() => {
                            setShowDesktopToolsPopover(false);
                            setShowQrScannerModal(true);
                          }}
                          className="px-2.5 py-2 text-left font-semibold bg-sky-50 text-sky-900 border border-sky-200 rounded hover:bg-sky-100 flex items-center gap-1.5"
                        >
                          <ScanLine className="w-3.5 h-3.5" /> Scan QR [Alt+⇧+Q]
                        </button>
                        <button
                          type="button"
                          onClick={() => {
                            setShowDesktopToolsPopover(false);
                            setShowSapStrip((v) => !v);
                          }}
                          className="px-2.5 py-2 text-left font-semibold bg-sky-50 text-sky-900 border border-sky-200 rounded hover:bg-sky-100 flex items-center gap-1.5"
                        >
                          <ClipboardList className="w-3.5 h-3.5" /> {showSapStrip ? 'Hide SAP Strip' : 'Show SAP Strip'}
                        </button>
                        <button
                          type="button"
                          onClick={() => {
                            setShowDesktopToolsPopover(false);
                            setShowCalcWidget((v) => !v);
                          }}
                          className="px-2.5 py-2 text-left font-semibold bg-amber-50 text-amber-900 border border-amber-200 rounded hover:bg-amber-100 flex items-center gap-1.5"
                        >
                          <Calculator className="w-3.5 h-3.5" /> Freight / MT Calc
                        </button>
                        <button
                          type="button"
                          onClick={() => {
                            setShowDesktopToolsPopover(false);
                            setShowAdminModal(true);
                          }}
                          className="px-2.5 py-2 text-left font-semibold bg-purple-50 text-purple-900 border border-purple-200 rounded hover:bg-purple-100 flex items-center gap-1.5"
                        >
                          <ShieldAlert className="w-3.5 h-3.5" /> Admin &amp; Locks
                        </button>
                        <button
                          type="button"
                          onClick={() => {
                            setShowDesktopToolsPopover(false);
                            setFocusMode((v) => !v);
                          }}
                          className="px-2.5 py-2 text-left font-semibold bg-slate-50 text-slate-900 border border-slate-200 rounded hover:bg-slate-100 flex items-center gap-1.5"
                        >
                          <Focus className="w-3.5 h-3.5" /> {focusMode ? 'Exit Focus Mode' : 'Focus Mode'}
                        </button>
                        <button
                          type="button"
                          onClick={() => {
                            setShowDesktopToolsPopover(false);
                            setShowUserGuideModal(true);
                          }}
                          className="px-2.5 py-2 text-left font-semibold bg-amber-50 text-amber-900 border border-amber-200 rounded hover:bg-amber-100 flex items-center gap-1.5"
                        >
                          <BookOpen className="w-3.5 h-3.5" /> Guide PDF [Alt+J]
                        </button>
                        <button
                          type="button"
                          onClick={() => {
                            setShowDesktopToolsPopover(false);
                            setShowShortcutsModal(true);
                          }}
                          className="px-2.5 py-2 text-left font-semibold bg-slate-50 text-slate-900 border border-slate-200 rounded hover:bg-slate-100 flex items-center gap-1.5"
                        >
                          <Keyboard className="w-3.5 h-3.5" /> Shortcuts [F1]
                        </button>
                        <button
                          type="button"
                          onClick={() => {
                            setShowDesktopToolsPopover(false);
                            setShowThemeModal(true);
                          }}
                          className="px-2.5 py-2 text-left font-semibold bg-slate-50 text-slate-900 border border-slate-200 rounded hover:bg-slate-100 flex items-center gap-1.5"
                        >
                          <Palette className="w-3.5 h-3.5" /> Theme / Display
                        </button>
                        <button
                          type="button"
                          onClick={() => {
                            setShowDesktopToolsPopover(false);
                            handleToggleCleanWorkMode();
                          }}
                          className="px-2.5 py-2 text-left font-semibold bg-slate-900 text-white border border-slate-900 rounded hover:bg-slate-800 flex items-center gap-1.5"
                        >
                          <LayoutGrid className="w-3.5 h-3.5" /> Show Full Top Bar
                        </button>
                      </div>
                      <div className="pt-1.5 border-t border-slate-100 flex items-center justify-between gap-2">
                        <span className="text-[10.5px] font-semibold text-slate-600">
                          Offline App &amp; Desktop Installer:
                        </span>
                        <PWAInstallButton
                          brandName={appBrandTitle}
                          onDownloadOfflineHtml={(includeData) => {
                            setShowDesktopToolsPopover(false);
                            void handleDownloadOfflineHtmlApp(includeData);
                          }}
                          onDownloadWindowsPortableKit={(includeData) => {
                            setShowDesktopToolsPopover(false);
                            void handleDownloadWindowsPortableKit(includeData);
                          }}
                          onDownloadExeBuilderKit={(includeData) => {
                            setShowDesktopToolsPopover(false);
                            void handleDownloadExeBuilderKit(includeData);
                          }}
                        />
                      </div>
                    </div>
                  )}
                </div>
              )}
              <button
                type="button"
                onClick={handleToggleCleanWorkMode}
                title={
                  cleanWorkMode
                    ? 'Clean Top Bar ON hai — Sabhi buttons upar inline dekhne ke liye Full Bar dabaiye'
                    : 'Full Top Bar ON hai — Sirf daily useful buttons rakhne ke liye Clean Bar dabaiye'
                }
                className={`gd-action-btn hidden md:inline-flex items-center gap-1 px-2 py-1.5 text-xs font-semibold border rounded-md transition-colors whitespace-nowrap shrink-0 ${
                  cleanWorkMode
                    ? 'text-slate-700 bg-white border-slate-300 hover:bg-slate-50'
                    : 'text-indigo-900 bg-indigo-50 border-indigo-300 hover:bg-indigo-100'
                }`}
              >
                <span>{cleanWorkMode ? 'Full Bar' : 'Clean Bar'}</span>
              </button>
              <button
                type="button"
                onClick={() => fileInputRef.current?.click()}
                title="Import Pending Order Excel / CSV [Alt+I]"
                className="gd-action-btn gd-primary-btn inline-flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md transition-colors whitespace-nowrap shrink-0"
              >
                <Upload className="w-3.5 h-3.5" />
                <span className="hidden sm:inline">Import Pending File</span>
                <span className="sm:hidden">Import</span>
                <kbd className="hidden lg:inline px-1 py-0.2 text-[9px] font-mono-num bg-blue-900/50 text-white border border-blue-400/50 rounded">
                  Alt+I
                </kbd>
              </button>
            </div>
          </div>

          {(() => {
            const todayIso = localDateIso();
            const savedTodayAuto = backups.find((b) => b.id === `autosafe_${todayIso}`);
            const todayInArchiveCount = getDistinctDemandSummaries(
              archive.filter((r) => normalizeDateIso(r.dateTime) === todayIso)
            ).length;
            const nonTodayArchiveDemands = getDistinctDemandSummaries(
              archive.filter((r) => {
                const iso = normalizeDateIso(r.dateTime);
                return Boolean(iso && iso !== todayIso);
              })
            );
            const activePrimaryDate =
              quickDemandDate || resolvePrimaryArchiveDateIso(archive) || todayIso;
            const isHistoricalWorkspaceActive =
              Boolean(quickDemandDate && quickDemandDate !== todayIso) ||
              nonTodayArchiveDemands.length > 0 ||
              Boolean(savedTodayAuto && todayInArchiveCount === 0);
            if (!isHistoricalWorkspaceActive || focusMode) return null;
            const shiftDate = (deltaDays: number) => {
              const dt = new Date(`${activePrimaryDate}T12:00:00`);
              if (Number.isNaN(dt.getTime())) return;
              dt.setDate(dt.getDate() + deltaDays);
              const nextIso = localDateIso(dt);
              handleLoadDateIntoWorkspace(nextIso);
            };
            return (
              <div className="mt-1.5 rounded-md border border-amber-300 bg-amber-50/90 px-3 py-1.5 flex flex-wrap items-center justify-between gap-2 text-[11px]">
                <div className="flex flex-wrap items-center gap-2 text-amber-950">
                  <span className="px-1.5 py-0.5 rounded bg-amber-200 font-mono-num font-bold uppercase text-[10px]">
                    {activePrimaryDate < todayIso ? 'BACKDATE EDIT & PLAN' : activePrimaryDate > todayIso ? 'NEXT-DAY PLAN' : 'DATE WORKSPACE'}
                  </span>
                  <span className="font-semibold">
                    Active Date: <strong className="font-mono-num">{formatDisplayDate(activePrimaryDate)}</strong> ({distinctDemandCount} demands)
                  </span>
                  {savedTodayAuto && todayInArchiveCount === 0 && (
                    <span className="text-amber-900">
                      · Today Safe Snapshot: <strong className="font-mono-num">{savedTodayAuto.demandCount}</strong> demands surakshit hain
                    </span>
                  )}
                </div>
                <div className="flex flex-wrap items-center gap-1.5">
                  <button
                    type="button"
                    onClick={() => shiftDate(-1)}
                    className="px-1.5 py-0.5 rounded border border-amber-300 bg-white hover:bg-amber-100 text-amber-950 font-semibold"
                  >
                    &lt; Prev Day
                  </button>
                  <input
                    type="date"
                    aria-label="Switch active planning date"
                    value={activePrimaryDate}
                    onChange={(e) => {
                      const v = e.target.value.trim();
                      if (v) handleLoadDateIntoWorkspace(v);
                    }}
                    className="px-1.5 py-0.5 rounded border border-amber-300 bg-white text-slate-900 font-mono-num font-semibold text-[11px]"
                  />
                  <button
                    type="button"
                    onClick={() => shiftDate(1)}
                    className="px-1.5 py-0.5 rounded border border-amber-300 bg-white hover:bg-amber-100 text-amber-950 font-semibold"
                  >
                    Next Day &gt;
                  </button>
                  {savedTodayAuto && todayInArchiveCount === 0 && (
                    <button
                      type="button"
                      onClick={handleMergeTodayAndLoadedBackup}
                      className="px-2 py-0.5 rounded border border-emerald-400 bg-emerald-50 hover:bg-emerald-100 text-emerald-950 font-semibold"
                    >
                      Merge Today + This Date
                    </button>
                  )}
                  <button
                    type="button"
                    onClick={handleSwitchBackToToday}
                    className="px-2.5 py-0.5 rounded bg-slate-900 hover:bg-slate-800 text-white font-semibold"
                  >
                    Wapas Today ({savedTodayAuto?.demandCount ?? todayInArchiveCount})
                  </button>
                </div>
              </div>
            );
          })()}

          {/* Tier 2: Adjustable Full-Screen Tab Button Bar */}
          {!focusMode && displaySize.tabBarLayout !== 'hidden' && (
            <nav
              aria-label="Adjustable Sheet Tab Bar"
              className="gd-tab-bar flex flex-wrap items-center justify-between gap-2 pt-1.5 border-t border-slate-100 max-w-full text-xs font-medium text-slate-600"
            >
              <div
                className={`flex items-center gap-1.5 min-w-0 flex-1 basis-full md:basis-auto ${
                  displaySize.tabBarLayout === 'wrap'
                    ? 'flex-wrap overflow-visible'
                    : 'flex-nowrap overflow-x-auto'
                }`}
              >
                <span className="inline-flex items-center gap-1 text-[10px] font-semibold uppercase tracking-wider text-slate-400 pr-1 shrink-0">
                  <Pin className="w-3 h-3 text-amber-500" />
                  {displaySize.tabBarScope === 'all' ? 'All Tabs' : 'Pinned'}
                </span>
                {(displaySize.tabBarScope === 'all'
                  ? visibleOrderedNavItems
                  : pinnedTabs
                      .map((tabId) => visibleOrderedNavItems.find((item) => item.id === tabId))
                      .filter((item): item is (typeof SHEET_NAV_ITEMS)[number] => Boolean(item))
                ).map((item) => (
                  <button
                    key={item.id}
                    type="button"
                    title={`${item.label} [${item.shortcut}] (Customize / Reorder / Hide in Tabs menu)`}
                    onClick={() => switchTabInstant(item.id)}
                    className={`gd-tab-btn inline-flex items-center gap-1 px-2 py-0.5 rounded border whitespace-nowrap shrink-0 transition-colors ${
                      visualActiveTab === item.id
                        ? 'bg-blue-50 text-blue-900 border-blue-200 font-semibold'
                        : 'bg-transparent text-slate-600 border-transparent hover:bg-slate-100 hover:text-slate-900'
                    }`}
                  >
                    <span
                      className="w-1.5 h-1.5 rounded-full shrink-0"
                      style={{ backgroundColor: SHEET_TAB_COLORS[item.id] }}
                    />
                    <span>{item.label}</span>
                    {!displaySize.headerCompact && (
                      <kbd className="px-1 text-[9px] font-mono-num bg-white/90 text-slate-500 border border-slate-200 rounded">
                        {item.shortcut}
                      </kbd>
                    )}
                  </button>
                ))}
              </div>

              {/* Inline Adjustable Tab Strip Controls */}
              <div className="flex flex-wrap items-center gap-1 max-w-full shrink-0 md:pl-2 md:border-l md:border-slate-200">
                <div ref={customizeTabsPopoverRef} className="relative">
                  <button
                    type="button"
                    onClick={() => setShowCustomizeTabsPopover((v) => !v)}
                    title="Customize All Screen Elements, Tabs, Buttons, Inputs, KPI & Tables"
                    className={`gd-chip-btn px-1.5 py-0.5 text-[10px] font-semibold rounded border transition-colors whitespace-nowrap ${
                      showCustomizeTabsPopover
                        ? 'bg-indigo-700 text-white border-indigo-700'
                        : 'bg-white text-indigo-800 border-indigo-300 hover:bg-indigo-50'
                    }`}
                  >
                    Customize UI &amp; Tabs
                  </button>
                  {showCustomizeTabsPopover && (
                    <div className="fixed inset-x-2.5 top-16 max-h-[80vh] overflow-y-auto md:inset-x-auto md:right-4 md:top-20 md:w-[420px] bg-white border border-slate-200 rounded-lg shadow-2xl p-3 z-50 text-xs space-y-2.5">
                      <div className="flex items-center justify-between border-b border-slate-100 pb-1.5">
                        <span className="font-bold text-slate-900">
                          Customize Screen &amp; Tabs ({visibleOrderedNavItems.length}/{orderedNavItems.length})
                        </span>
                        <div className="flex items-center gap-2">
                          <button
                            type="button"
                            onClick={() =>
                              handleChangeDisplaySize({
                                ...displaySize,
                                tabOrder: [],
                                hiddenTabs: [],
                                ...SCREEN_ACTUAL_PRESET,
                                hideAllKbdBadges: false,
                                showKpiStrip: true,
                                showQueueStrips: true,
                                showOptimizerStrips: true,
                                showVariantFgTable: true,
                                headerCompact: false,
                              })
                            }
                            className="text-[10.5px] font-semibold text-blue-700 hover:underline"
                          >
                            Reset All
                          </button>
                          <button
                            type="button"
                            onClick={() => setShowCustomizeTabsPopover(false)}
                            className="p-0.5 text-slate-400 hover:text-slate-700 rounded"
                          >
                            <X className="w-3.5 h-3.5" />
                          </button>
                        </div>
                      </div>

                      <DisplayElementCustomizer
                        displaySize={displaySize}
                        onChangeDisplaySize={handleChangeDisplaySize}
                        activeGroup={activeTabGroupTab}
                        onChangeActiveGroup={setActiveTabGroupTab}
                        showScopeToggle
                      />

                      <div className="max-h-52 overflow-y-auto divide-y divide-slate-100 border border-slate-200 rounded bg-slate-50/70">
                        {orderedNavItems.map((item, idx) => {
                          const isHidden = (displaySize.hiddenTabs || []).includes(item.id);
                          const isPinned = pinnedTabs.includes(item.id);
                          return (
                            <div
                              key={item.id}
                              className="px-2 py-1.5 flex items-center justify-between gap-1.5 bg-white"
                            >
                              <label className="flex items-center gap-1.5 min-w-0 cursor-pointer">
                                <input
                                  type="checkbox"
                                  checked={!isHidden}
                                  disabled={item.id === 'quick_input'}
                                  onChange={() => handleToggleTabVisibility(item.id)}
                                  className="rounded border-slate-300 text-blue-600"
                                />
                                <span
                                  className={`truncate text-[11px] font-medium ${
                                    isHidden ? 'text-slate-400 line-through' : 'text-slate-800'
                                  }`}
                                >
                                  {item.label}
                                </span>
                              </label>
                              <div className="flex items-center gap-1 shrink-0">
                                <button
                                  type="button"
                                  onClick={() => handleTogglePinTab(item.id)}
                                  title={isPinned ? 'Unpin' : 'Pin'}
                                  className={`px-1 py-0.5 rounded border text-[10px] ${
                                    isPinned
                                      ? 'bg-amber-100 border-amber-300 text-amber-800'
                                      : 'bg-white border-slate-200 text-slate-400 hover:text-slate-700'
                                  }`}
                                >
                                  <Pin className="w-2.5 h-2.5" />
                                </button>
                                <button
                                  type="button"
                                  disabled={idx === 0}
                                  onClick={() => handleMoveTabOrder(item.id, -1)}
                                  title="Move Left / Earlier"
                                  className="px-1.5 py-0.2 text-[10px] border border-slate-200 rounded hover:bg-slate-100 disabled:opacity-30 font-mono-num"
                                >
                                  ←
                                </button>
                                <button
                                  type="button"
                                  disabled={idx === orderedNavItems.length - 1}
                                  onClick={() => handleMoveTabOrder(item.id, 1)}
                                  title="Move Right / Later"
                                  className="px-1.5 py-0.2 text-[10px] border border-slate-200 rounded hover:bg-slate-100 disabled:opacity-30 font-mono-num"
                                >
                                  →
                                </button>
                              </div>
                            </div>
                          );
                        })}
                      </div>

                      <div className="pt-2 border-t border-slate-200 flex flex-wrap items-center justify-between gap-1.5">
                        <button
                          type="button"
                          onClick={handleApplyDefaultDisplaySize}
                          disabled={isDefaultDisplaySizeMatch}
                          className="px-2 py-1 text-[11px] font-medium text-slate-700 bg-slate-100 hover:bg-slate-200 rounded disabled:opacity-45 whitespace-nowrap"
                        >
                          Restore Default
                        </button>
                        <div className="flex flex-wrap items-center gap-1.5">
                          <button
                            type="button"
                            onClick={() => {
                              handleSaveDefaultDisplaySize(displaySize);
                              handleApplyDisplaySizeAndClose();
                            }}
                            className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold text-blue-800 bg-blue-50 border border-blue-200 hover:bg-blue-100 rounded whitespace-nowrap"
                          >
                            <Star className="w-3 h-3" />
                            Save Default
                          </button>
                          <button
                            type="button"
                            onClick={handleApplyDisplaySizeAndClose}
                            className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold text-white bg-emerald-700 hover:bg-emerald-800 rounded whitespace-nowrap"
                          >
                            <CheckCircle2 className="w-3 h-3" />
                            Apply &amp; Close
                          </button>
                        </div>
                      </div>
                    </div>
                  )}
                </div>
                <button
                  type="button"
                  onClick={() =>
                    handleChangeDisplaySize({
                      ...displaySize,
                      tabBarScope: displaySize.tabBarScope === 'all' ? 'pinned' : 'all',
                    })
                  }
                  title="Switch Top Bar between Pinned Tabs and All Workbook Tabs"
                  className={`gd-chip-btn px-1.5 py-0.5 text-[10px] font-semibold rounded border transition-colors whitespace-nowrap ${
                    displaySize.tabBarScope === 'all'
                      ? 'bg-slate-900 text-white border-slate-900'
                      : 'bg-white text-slate-600 border-slate-300 hover:bg-slate-100'
                  }`}
                >
                  {displaySize.tabBarScope === 'all' ? 'All Tabs' : 'Pinned'}
                </button>
                <button
                  type="button"
                  onClick={() =>
                    handleChangeDisplaySize({
                      ...displaySize,
                      tabBarLayout: displaySize.tabBarLayout === 'wrap' ? 'scroll' : 'wrap',
                    })
                  }
                  title="Toggle 1-Row Scroll vs Multi-Row Wrap across screen"
                  className={`gd-chip-btn px-1.5 py-0.5 text-[10px] font-semibold rounded border transition-colors whitespace-nowrap ${
                    displaySize.tabBarLayout === 'wrap'
                      ? 'bg-blue-700 text-white border-blue-700'
                      : 'bg-white text-slate-600 border-slate-300 hover:bg-slate-100'
                  }`}
                >
                  {displaySize.tabBarLayout === 'wrap' ? 'Wrap' : '1-Row'}
                </button>
                <div className="inline-flex items-center rounded border border-slate-300 bg-white overflow-hidden">
                  <button
                    type="button"
                    onClick={() => {
                      const nextH = Math.max(28, displaySize.tabBarHeightPx - 4);
                      handleChangeDisplaySize({
                        ...displaySize,
                        tabBarHeightPx: nextH,
                        tabBarSize: nextH <= 32 ? 'compact' : nextH >= 44 ? 'large' : 'normal',
                      });
                    }}
                    title="Decrease Top Tab Button Area Height & Size"
                    className="gd-chip-btn px-1.5 py-0.5 text-[10px] font-bold text-slate-700 hover:bg-slate-100"
                  >
                    −
                  </button>
                  <span className="px-1 text-[9.5px] font-mono-num text-slate-500 border-x border-slate-200">
                    {displaySize.tabBarSize === 'compact'
                      ? 'S'
                      : displaySize.tabBarSize === 'large'
                      ? 'L'
                      : 'M'}
                  </span>
                  <button
                    type="button"
                    onClick={() => {
                      const nextH = Math.min(64, displaySize.tabBarHeightPx + 4);
                      handleChangeDisplaySize({
                        ...displaySize,
                        tabBarHeightPx: nextH,
                        tabBarSize: nextH <= 32 ? 'compact' : nextH >= 44 ? 'large' : 'normal',
                      });
                    }}
                    title="Increase Top Tab Button Area Height & Size"
                    className="gd-chip-btn px-1.5 py-0.5 text-[10px] font-bold text-slate-700 hover:bg-slate-100"
                  >
                    +
                  </button>
                </div>
                <button
                  type="button"
                  onClick={() =>
                    handleChangeDisplaySize({
                      ...displaySize,
                      workspaceWidth: displaySize.workspaceWidth === 'full' ? 'standard' : 'full',
                    })
                  }
                  title="Toggle 100% Full-Screen Sheet Width vs Standard 1600px"
                  className={`gd-chip-btn px-1.5 py-0.5 text-[10px] font-semibold rounded border transition-colors whitespace-nowrap ${
                    displaySize.workspaceWidth === 'full'
                      ? 'bg-emerald-700 text-white border-emerald-700'
                      : 'bg-white text-slate-600 border-slate-300 hover:bg-slate-100'
                  }`}
                >
                  {displaySize.workspaceWidth === 'full' ? '100% Fit' : 'Full Width'}
                </button>
                <button
                  type="button"
                  onClick={() =>
                    handleChangeDisplaySize({ ...displaySize, tabBarLayout: 'hidden' })
                  }
                  title="Hide Top Tab Bar (Restore anytime via Show Tabs button)"
                  className="gd-chip-btn px-1.5 py-0.5 text-[10px] font-medium text-slate-500 hover:text-slate-900 hover:bg-slate-100 rounded"
                >
                  Hide
                </button>
              </div>
            </nav>
          )}

          {/* Bottom-Edge Drag Resize Grip for Top Tab Button Area */}
          {!focusMode && displaySize.tabBarLayout !== 'hidden' && (
            <div
              onMouseDown={startTabBarResizeDrag}
              onDoubleClick={() =>
                handleChangeDisplaySize({
                  ...displaySize,
                  tabBarHeightPx: 36,
                  tabBarSize: 'normal',
                })
              }
              title="Drag Up/Down to Resize Tab Button Area · Double-click = Reset 36px"
              className="hidden md:block absolute left-0 right-0 bottom-0 h-1 cursor-row-resize hover:bg-blue-500/40 transition-colors"
            />
          )}
        </header>
        )}

        {!focusMode && (
          <LiveBotStatusStrip
            vl01nStatus={vl01nBotStatus}
            billStatus={billBotStatus}
            sapSyncStatus={sapSyncBotStatus}
            todayStats={liveBotTodayStats}
            onOpenVl01nBot={() => {
              setFioriBotInitialMode('vl01n');
              setShowFioriBotGlobal(true);
            }}
            onOpenBillBot={() => {
              setFioriBotInitialMode('billing');
              setShowFioriBotGlobal(true);
            }}
            onOpenSyncBot={() => {
              setFioriBotInitialMode('sap_sync');
              setShowFioriBotGlobal(true);
            }}
            onOpenStockView={() => {
              setOpsHubInitialSubTab('fg_pipeline');
              setActiveTab('fg_pipeline');
            }}
            onRunVl01nBot={handleRunVl01nBot}
            onRunSyncBot={handleRunSapSyncBot}
            onStopVl01nBot={handleStopVl01nBot}
            onStopBillBot={handleStopBillBot}
            watchNeedsResume={watchNeedsPermissionResume}
            watchFolderLabel={watchConfig.folderLabel}
            onResumeWatchPermission={() => {
              void handleResumeBrowserWatchPermission();
            }}
            inAppHudOpen={inAppHudOpen}
            onToggleInAppHud={() => toggleInAppHud()}
            onOpenRemoteControl={() => setShowRemoteBotModal(true)}
            remotePcOnline={Boolean(
              remoteRelayState && Date.now() - (remoteRelayState.pcOnlineAtMs || 0) < 300000
            )}
            remoteBotRunning={Boolean(vl01nBotStatus?.running || remoteRelayState?.botRunning)}
          />
        )}

        {!excelWorkspaceMode && flexToolbarOpen && (
          <StandardGridFlexToolbar
            activeTabLabel={activeNavMeta.label}
            layoutPrefs={excelSheetLayout}
            onChangeLayoutPrefs={handleChangeExcelSheetLayout}
            defaultBoxMaxHeightPx={defaultBoxMaxHeightPx}
            onChangeDefaultBoxMaxHeightPx={setDefaultBoxMaxHeightPx}
            customCountForTab={customCountForActiveTab}
            onResetCurrentTab={handleResetExcelGridSizing}
            onClose={handleToggleFlexToolbar}
          />
        )}

        {/* Active Sheet Viewport */}
        <main
          onClickCapture={excelWorkspaceMode || sapWorkspaceMode ? handleInspectExcelCell : undefined}
          onFocusCapture={excelWorkspaceMode || sapWorkspaceMode ? handleInspectExcelCell : undefined}
          className={`flex-1 min-w-0 gd-main-viewport w-full mx-auto ${
            excelWorkspaceMode
              ? 'p-1.5 sm:p-2'
              : sapWorkspaceMode || osWorkspaceMode
              ? 'p-0'
              : displaySize.workspaceWidth === 'full' || displaySize.headerCompact
              ? 'p-2.5 lg:p-3.5 pb-20 md:pb-3.5'
              : 'p-4 lg:p-5 pb-20 md:pb-5'
          }`}
        >
          {(() => {
            const tabBody = (
              <div key={activeTab} className="gd-tab-enter">
          {activeTab === 'quick_input' && !showQuickInputPopup && (
            <QuickInputView
              {...quickInputViewProps}
              onOpenAsPopup={() => openQuickInputPopup('focus-vehicle')}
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
              onChangeFgDeductionMode={persistFgDeductionMode}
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
              onChangeFgDeductionMode={persistFgDeductionMode}
              onSyncFgBaselineNow={handleSyncFgBaselineNow}
              defaultBagWeightKg={defaultBagWeightKg}
              demandMeta={demandMeta}
              opsConfig={opsConfig}
              vehicleDirectory={opsConfig.vehicleDirectory}
              pendingDiff={pendingDiff}
              fgDiff={fgDiff}
              initialSubTab={opsHubInitialSubTab}
              onUpdateOpsConfig={setOpsConfig}
              onImportOpeningFgFile={(file) => {
                void handleImportFgStockFile(file);
              }}
              onOpenCurrentDemand={() => setActiveTab('demand_view')}
              onToast={(tone, title, msg) => pushToast(tone, title, msg)}
              onLoadQuickInputWithDraft={handleLoadQuickInputWithDraft}
              onCreateMultiplePackTrucks={handleCreateMultiplePackTrucks}
              onOpenRouteForPlanner={(rt) => {
                setSelectedPlannerRoute(rt);
                setActiveTab('route_planner');
              }}
              onOpenEodWizard={() => setShowEodWizard(true)}
              onOpenBulkObdModal={() => setShowBulkObdModal(true)}
              onOpenSapBillingReconciler={() => openSapBillingWithTab()}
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
              onOpenQuickInputPopup={() => openQuickInputPopup('focus-vehicle')}
              onClearAndOpenQuickPopup={() =>
                handleClearQuickInput({ reopenPopup: true, focusTarget: 'focus-vehicle' })
              }
              onExportCurrentSheet={handleExportCurrentSheetSafe}
              onExportWorkbook={handleExportWorkbookSafe}
              onOpenReverseLoading={() => setShowReverseLoadingModal(true)}
              onOpenLoadingSequence={() => setActiveTab('loading_sequence')}
              onOpenA5Challan={() => setShowA5ChallanModal(true)}
              onOpenDeliverySlips={() => setShowDeliverySlipsModal(true)}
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
              onAutoLinkManualSos={handleAutoLinkCurrentDemandManualSos}
              onSyncReducedVa05Impacts={handleSyncReducedVa05Impacts}
              onOpenPasteVa05={() => setShowPasteVa05Modal(true)}
              onOpenBotQueue={(focusDid) => {
                setRemoteBotFocusDemandId(focusDid || null);
                setShowRemoteBotModal(true);
              }}
              onRunDemandRemainingBot={(targetDid) => {
                const arg = buildTargetedBotArg(targetDid);
                if (isPhoneClient) {
                  if (firebaseUser && cloudWorkspace?.workspaceId) {
                    void handleSendRemoteCommand('RUN_AUTO', arg);
                  } else {
                    setRemoteBotFocusDemandId(targetDid);
                    setShowRemoteBotModal(true);
                  }
                  return;
                }
                const target = parseBotTargetArg(arg);
                const trucks = pushFreshQueueToVl01nExtension(true, target);
                if (trucks > 0) {
                  handleRunVl01nBot(true);
                  pushToast(
                    'success',
                    'Bot Started for Demand',
                    `${targetDid} ke non-skipped Pending orders SAP VL01N tab par start kar diye gaye.`
                  );
                } else {
                  pushToast(
                    'warning',
                    'Koi Pending Order Nahi Hai',
                    `${targetDid} me sabhi orders Done ya Skipped hain.`
                  );
                }
              }}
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
              onRunBackToBack={handleRunRowWiseBackToBack}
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
                    onClick={handleToggleDemandPrintColour}
                    title="Demand print aur PDF me Colour OFF (Pure B&W) ya Colour ON rakhein"
                    className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-md border whitespace-nowrap ${
                      demandBwPrint
                        ? 'bg-slate-900 text-white border-slate-900'
                        : 'bg-pink-50 text-pink-900 border-pink-300 hover:bg-pink-100'
                    }`}
                  >
                    <Palette className="w-3.5 h-3.5" />
                    <span>Print Colour: {demandBwPrint ? 'OFF (B&W)' : 'ON'}</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => window.print()}
                    title={`Print ${demandBwPrint ? 'B&W' : 'Colour'} [Ctrl+P]`}
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md whitespace-nowrap"
                  >
                    <Printer className="w-3.5 h-3.5" />
                    <span>Print {demandBwPrint ? 'B&W' : 'Colour'}</span>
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
                    bwPrint={demandBwPrint}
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
                              bwPrint: demandBwPrint,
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
                    onClick={handleToggleDemandPrintColour}
                    title="Demand print aur PDF me Colour OFF (Pure B&W) ya Colour ON rakhein"
                    className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-md border whitespace-nowrap ${
                      demandBwPrint
                        ? 'bg-slate-900 text-white border-slate-900'
                        : 'bg-pink-50 text-pink-900 border-pink-300 hover:bg-pink-100'
                    }`}
                  >
                    <Palette className="w-3.5 h-3.5" />
                    <span>Print Colour: {demandBwPrint ? 'OFF (B&W)' : 'ON'}</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => window.print()}
                    title={`Print All ${demandBwPrint ? 'B&W' : 'Colour'} [Ctrl+P]`}
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md whitespace-nowrap"
                  >
                    <Printer className="w-3.5 h-3.5" />
                    <span>Print All {demandBwPrint ? 'B&W' : 'Colour'}</span>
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
                      className={`gd-individual-card space-y-2 print-demand-page-break print-a4-single-page ${demandHideClasses}`}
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
                        bwPrint={demandBwPrint}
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
              archive={archive}
              cleanedData={cleanedData}
              materialSlocs={opsConfig.materialSlocs}
              onOpenBulkObdModal={() => setShowBulkObdModal(true)}
              onApplyCapturedObds={(pairs) => handleApplyBulkObdMatches(pairs)}
              onOpenSapBillingReconciler={() => openSapBillingWithTab()}
              onExportExcel={() => {
                void exportSapPunchExcel(sapPunchLines, currentMatrix?.demandId || 'Current');
              }}
              onGoToDemandView={() => setActiveTab('demand_view')}
            />
          )}

          {activeTab === 'vl06o_reco' && (
            <SapBillingReconcilerModal
              open
              embedded
              onClose={() => {
                setSapBillingInitialTab(undefined);
                setActiveTab('quick_input');
              }}
              archive={combinedRecoWithBackups.combinedArchive}
              backupDemandIds={combinedRecoWithBackups.backupDemandIds}
              cleanedData={cleanedData}
              partyRouteMaster={opsConfig.partyRouteMaster || []}
              historicalObdNos={historicalObdNos}
              initialSnapshot={lastSapRecoSnapshot}
              initialSubTab={sapBillingInitialTab}
              onPersistSnapshot={(snap) => setLastSapRecoSnapshot(snap)}
              defaultBagWeightKg={defaultBagWeightKg}
              onApplyMatchedObds={handleApplyBulkObdMatches}
              onSyncMismatchPlannedQty={handleSyncSapMismatchQty}
              onCreateDemandsFromSap={handleCreateDemandsFromSap}
              onMergeUnmatchedIntoDemand={handleMergeSapRowsIntoDemand}
              onMarkCarryForwardNextDay={handleMarkUnbilledCarryForward}
              onFixDemandVehicles={handleFixDemandVehiclesFromVl06o}
              onSyncSapPlants={handleSyncSapPlantsFromVl06o}
              onDeleteStaleSapDemands={handleDeleteStaleSapDemands}
              onLoadDemand={handleLoadSingleDemand}
              onOpenFullReco360={() => openOpsRadarWithTab('full_reco_360')}
              watchSyncInfo={{
                active: watchActive,
                needsPermissionResume: watchNeedsPermissionResume,
                folderLabel: watchConfig.folderLabel,
                scanning: watchScanningNow,
                onSyncWatchFolder: () => {
                  void handleSyncWatchVl06o();
                },
                onOpenWatchModal: () => setShowWatchFolderModal(true),
              }}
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
              hasLastSapReco={Boolean(lastSapRecoSnapshot)}
              lastSapRecoMismatches={lastSapRecoSnapshot?.result.mismatches.length || 0}
              onOpenLastSapReco={openSapBillingWithTab}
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

          {activeTab === 'ops_radar' && (
            <OpsRadarReportsView
              cleanedData={cleanedData}
              archive={archive}
              demandMeta={demandMeta}
              fgStock={effectiveFgStock}
              openingFgStock={fgStock}
              productionReceipts={opsConfig.productionReceipts}
              millPipeline={opsConfig.millPipeline}
              vehicleDirectory={opsConfig.vehicleDirectory}
              adjacentRoutePairs={opsConfig.adjacentRoutePairs}
              agencyRules={opsConfig.agencyRules}
              routeRateCards={opsConfig.routeRateCards || []}
              materialSlocs={opsConfig.materialSlocs}
              fgDeductionMode={fgDeductionMode}
              fgBaselineAt={opsConfig.fgBaselineAt || ''}
              defaultBagWeightKg={defaultBagWeightKg}
              branding={activeBranding}
              initialSubTab={opsRadarInitialSubTab}
              partyRouteMaster={opsConfig.partyRouteMaster || []}
              sapRecoSnapshot={lastSapRecoSnapshot}
              onOpenVl06oReco={() => openSapBillingWithTab('detailed_audit')}
              onOpenMasterSheet={() => setActiveTab('master_sheet')}
              onOpenRemainingBalance={() => setActiveTab('remaining_balance')}
              onSyncSapPlants={handleSyncSapPlantsFromVl06o}
              onLoadDemand={handleLoadSingleDemand}
              onLoadQuickInputWithDraft={handleLoadQuickInputWithDraft}
              onGoToQuickInput={() => setActiveTab('quick_input')}
              onToast={(tone, title, msg) => pushToast(tone, title, msg || '')}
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
              routeRateCards={opsConfig.routeRateCards || []}
              defaultBagWeightKg={defaultBagWeightKg}
              onUpdateLogisticsMeta={handleUpdateLogisticsMeta}
              onLoadDemand={handleLoadSingleDemand}
              onGoToQuickInput={() => setActiveTab('quick_input')}
              onOpenCalculatorForDemand={handleOpenCalculatorForDemand}
            />
          )}

          {activeTab === 'demand_archive' && (
            <DemandArchiveView
              archive={archive}
              backups={backups}
              inspectBackupId={inspectBackupId}
              onChangeInspectBackupId={setInspectBackupId}
              ephemeralPeekBackup={ephemeralPeekBackup}
              onClearEphemeralPeek={() => setEphemeralPeekBackup(null)}
              onInspectBackupFileReadOnly={(file) => {
                void handleInspectBackupFileReadOnly(file);
              }}
              onReturnToLivePlanning={() => {
                setInspectBackupId(null);
                setEphemeralPeekBackup(null);
                setActiveTab('quick_input');
              }}
              onLoadDateForEditing={(dateIso, records, label) => {
                handleLoadDateIntoWorkspace(dateIso, records, label);
              }}
              cleanedData={cleanedData}
              demandMeta={demandMeta}
              branding={activeBranding}
              shortNameAliases={shortNameAliases}
              pendingBatches={pendingBatches}
              defaultBagWeightKg={defaultBagWeightKg}
              hasLastSapReco={Boolean(lastSapRecoSnapshot)}
              lastSapRecoMismatches={lastSapRecoSnapshot?.result.mismatches.length || 0}
              onLoadDemand={handleLoadSingleDemand}
              onMarkObdForId={(id) => setMarkObdDefaultId(id)}
              onBulkMarkObd={handleBulkMarkObd}
              onBulkApplyObdPairs={handleBulkApplyObdPairs}
              onMergeDemands={handleMergeMultipleDemands}
              latestUndoSnapshot={
                undoSnapshots[0]
                  ? {
                      id: undoSnapshots[0].id,
                      label: undoSnapshots[0].label,
                      detail: undoSnapshots[0].detail,
                    }
                  : null
              }
              onUndoSnapshot={handleRestoreUndoSnapshot}
              onReassignHoldVehicle={handleReassignHoldVehicle}
              onDeleteDemandId={(id) => setDeleteDefaultId(id)}
              onOpenBackupModal={() => setShowBackupModal(true)}
              onOpenBulkObdModal={() => setShowBulkObdModal(true)}
              onOpenSapBillingReconciler={() => openSapBillingWithTab()}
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
              onOpenDetailedMis={() => openOpsRadarWithTab('detailed_mis')}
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
              routeRateCards={opsConfig.routeRateCards || []}
              onSaveShortNameAliases={handleSaveShortNameAliases}
              onAutoGenerateAliases={handleAutoGenerateAliases}
              onDeleteShortNameAlias={handleDeleteShortNameAlias}
              onSaveVehicleWarnings={handleSaveVehicleWarnings}
              onSaveRouteRateCards={(cards) =>
                setOpsConfig((prev) => ({ ...prev, routeRateCards: cards }))
              }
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
              archive={archive}
              effectiveFgStock={effectiveFgStock}
              opsConfig={opsConfig}
              fgDeductionMode={fgDeductionMode}
              defaultBagWeightKg={defaultBagWeightKg}
              onJumpToRoutePlanner={(rt) => {
                setSelectedPlannerRoute(rt);
                setActiveTab('route_planner');
              }}
              onToast={(tone, title, msg) => pushToast(tone, title, msg ?? '')}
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
              onOpenPasteVa05={() => setShowPasteVa05Modal(true)}
            />
          )}
          </div>
            );
            const hasCustomFlexInStd =
              excelSheetLayout.rowHeightPx !== DEFAULT_EXCEL_SHEET_LAYOUT.rowHeightPx ||
              excelSheetLayout.colPaddingPx !== DEFAULT_EXCEL_SHEET_LAYOUT.colPaddingPx ||
              Math.abs(excelSheetLayout.colFontPx - DEFAULT_EXCEL_SHEET_LAYOUT.colFontPx) > 0.1;

            return excelWorkspaceMode ? (
              <ExcelSheetCanvasFrame
                activeCellRef={excelFocusedCell.ref}
                activeTab={activeTab}
                layoutPrefs={excelSheetLayout}
                onChangeLayoutPrefs={handleChangeExcelSheetLayout}
                tableColWidths={excelTableColWidths}
                onUpdateTableColWidths={handleChangeExcelTableColWidths}
                tableBoxHeights={tableBoxHeights}
                onUpdateTableBoxHeights={handleChangeTableBoxHeights}
                defaultBoxMaxHeightPx={defaultBoxMaxHeightPx}
                onResetAllGridSizing={handleResetExcelGridSizing}
              >
                {tabBody}
              </ExcelSheetCanvasFrame>
            ) : sapWorkspaceMode ? (
              <SapSheetCanvasFrame
                activeTab={activeTab}
                layoutPrefs={excelSheetLayout}
                onChangeLayoutPrefs={handleChangeExcelSheetLayout}
                tableColWidths={excelTableColWidths}
                onUpdateTableColWidths={handleChangeExcelTableColWidths}
                tableBoxHeights={tableBoxHeights}
                onUpdateTableBoxHeights={handleChangeTableBoxHeights}
                defaultBoxMaxHeightPx={defaultBoxMaxHeightPx}
              >
                {tabBody}
              </SapSheetCanvasFrame>
            ) : osWorkspaceMode ? (
              <OsDesktopCanvasFrame
                activeTab={visualActiveTab}
                activeSheetMeta={activeNavMeta}
                navItems={excelVisibleNavItems}
                pinnedTabs={pinnedTabs}
                onTogglePinTab={handleTogglePinTab}
                onSelectTab={switchTabInstant}
                getTabCountLabel={(id) => getTabCountLabel(id) || ''}
                osEdition={osEdition}
                onChangeOsEdition={handleChangeOsEdition}
                wallpaperId={osWallpaperId}
                desktopMinimized={osDesktopMinimized}
                onSetDesktopMinimized={setOsDesktopMinimized}
                windowMaximized={osWindowMaximized}
                onToggleWindowMaximized={() => setOsWindowMaximized((v) => !v)}
                flexToolbarOpen={flexToolbarOpen}
                onToggleFlexToolbar={handleToggleFlexToolbar}
                onOpenQuickPopup={() => {
                  if (showQuickInputPopup) setShowQuickInputPopup(false);
                  else openQuickInputPopup('focus-vehicle');
                }}
                onOpenSpotlight={() => {
                  setSpotlightTCodeHint(false);
                  setShowSpotlight(true);
                }}
                onOpenStartMenu={() => setOsStartMenuOpen((v) => !v)}
                onImportPending={() => fileInputRef.current?.click()}
                onOpenDailyAudit={() => setShowDailyAuditModal(true)}
                onOpenCloudModal={() => setShowCloudModal(true)}
                onQuickSendAndCopyQueue={() => void handleQuickSendAndCopyQueue()}
                quickQueueCopied={quickQueueCopied}
                onOpenVl01nDemo={() => setShowVl01nDemoModal(true)}
                onOpenMultiSapDrop={() => setShowMultiSapDropModal(true)}
                onOpenAuthModal={() => {
                  setAuthModalTab(firebaseUser ? 'profile' : 'login');
                  setShowAuthModal(true);
                }}
                userDisplayName={
                  firebaseUser ? firebaseUser.displayName || firebaseUser.email || 'Account' : null
                }
                userRoleLabel={(userProfile?.role || 'USER').toUpperCase()}
                isCurrentUserAdmin={isCurrentUserAdmin}
                onOpenDeliveryBilling={() => setShowDeliveryBillingModal(true)}
                onOpenSkippedOrders={() => setShowSkippedOrdersModal(true)}
                onOpenWatchFolder={() => setShowWatchFolderModal(true)}
                onOpenBackupModal={() => setShowBackupModal(true)}
                onOpenBrandStamp={() => setShowBrandStampModal(true)}
                onOpenThemeModal={() => setShowThemeModal(true)}
                onOpenAdminModal={() => setShowAdminModal(true)}
                onOpenQrScanner={() => setShowQrScannerModal(true)}
                onOpenEodWizard={() => setShowEodWizard(true)}
                hasActiveDemand={Boolean(currentMatrix)}
                onSaveDemand={handleSaveEditedDemand}
                layoutPrefs={excelSheetLayout}
                onChangeLayoutPrefs={handleChangeExcelSheetLayout}
                tableColWidths={excelTableColWidths}
                onUpdateTableColWidths={handleChangeExcelTableColWidths}
                tableBoxHeights={tableBoxHeights}
                onUpdateTableBoxHeights={handleChangeTableBoxHeights}
                defaultBoxMaxHeightPx={defaultBoxMaxHeightPx}
                distinctDemandCount={distinctDemandCount}
                pendingRowCount={cleanedData.length}
                archiveRowCount={archive.length}
                auditIssueCount={dailyAuditIssues.length}
                hasAuditError={dailyAuditIssues.some((i) => i.severity === 'error')}
                onLockOsScreen={() => setOsLocked(true)}
                advanceSettings={osAdvanceSettings}
                onChangeAdvanceSettings={handleChangeOsAdvanceSettings}
                onOpenClipboardHistory={() => setOsClipboardOpen(true)}
                onOpenShiftNotes={() => setOsShiftNotesOpen(true)}
                shiftNotesCount={osShiftNotes.length}
                onCopyShiftBrief={handleCopyOsShiftBrief}
                onOpenOsSettings={() => setOsSettingsOpen(true)}
                canGoBack={canGoBack}
                onGoBack={() => {
                  void handleGoBackStep();
                }}
                onOpenRemoteBot={() => setShowRemoteBotModal(true)}
                remoteBotRunning={Boolean(vl01nBotStatus?.running || remoteRelayState?.botRunning)}
                remotePcOnline={Boolean(
                  remoteRelayState && Date.now() - (remoteRelayState.pcOnlineAtMs || 0) < 300000
                )}
                companionPendingRows={cleanedData}
              >
                {tabBody}
              </OsDesktopCanvasFrame>
            ) : (
              <UniversalGridFlexSurface
                activeTab={activeTab}
                excelMode={false}
                layoutPrefs={excelSheetLayout}
                hasCustomRowStyle={hasCustomFlexInStd}
                onChangeLayoutPrefs={handleChangeExcelSheetLayout}
                tableColWidths={excelTableColWidths}
                onUpdateTableColWidths={handleChangeExcelTableColWidths}
                tableBoxHeights={tableBoxHeights}
                onUpdateTableBoxHeights={handleChangeTableBoxHeights}
                defaultBoxMaxHeightPx={defaultBoxMaxHeightPx}
              >
                {tabBody}
              </UniversalGridFlexSurface>
            );
          })()}
        </main>

        {excelWorkspaceMode && !focusMode && (
          <ExcelBottomSheetBar
            navItems={excelVisibleNavItems}
            activeTab={visualActiveTab}
            activeSheetMeta={activeNavMeta}
            onSelectTab={switchTabInstant}
            getTabCountLabel={(id) => getTabCountLabel(id) || ''}
            onOpenQuickPopup={() => {
              if (showQuickInputPopup) setShowQuickInputPopup(false);
              else openQuickInputPopup('focus-vehicle');
            }}
            deskMode={deskMode}
            distinctDemandCount={distinctDemandCount}
            pendingRowCount={cleanedData.length}
            focusedCell={excelFocusedCell}
            tableDensity={tableDensity}
            onToggleDensity={() => {
              const next = tableDensity === 'compact' ? 'comfortable' : 'compact';
              setTableDensity(next);
              saveTableDensity(next);
            }}
            uiScalePct={displaySize.uiScalePct}
            onAdjustZoom={(delta) =>
              handleChangeDisplaySize({
                ...displaySize,
                uiScalePct: Math.min(115, Math.max(85, displaySize.uiScalePct + delta)),
              })
            }
            onResetZoom100={handleResetActualSize}
            onExitExcelMode={toggleExcelWorkspaceMode}
            onSwitchToSapMode={toggleSapWorkspaceMode}
            onSwitchToOsMode={toggleOsWorkspaceMode}
            onSwitchToAppleOsMode={() => activateOsEdition('apple_os')}
            onSwitchToColorOsMode={() => activateOsEdition('color_os')}
            onSwitchToWindowsOsMode={() => activateOsEdition('windows_os')}
          />
        )}

        {sapWorkspaceMode && !focusMode && (
          <SapBottomStatusBar
            navItems={excelVisibleNavItems}
            activeTab={visualActiveTab}
            activeSheetMeta={activeNavMeta}
            onSelectTab={switchTabInstant}
            getTabCountLabel={(id) => getTabCountLabel(id) || ''}
            onOpenQuickPopup={() => {
              if (showQuickInputPopup) setShowQuickInputPopup(false);
              else openQuickInputPopup('focus-vehicle');
            }}
            deskMode={deskMode}
            distinctDemandCount={distinctDemandCount}
            pendingRowCount={cleanedData.length}
            tableDensity={tableDensity}
            onToggleDensity={() => {
              const next = tableDensity === 'compact' ? 'comfortable' : 'compact';
              setTableDensity(next);
              saveTableDensity(next);
            }}
            uiScalePct={displaySize.uiScalePct}
            onAdjustZoom={(delta) =>
              handleChangeDisplaySize({
                ...displaySize,
                uiScalePct: Math.min(115, Math.max(85, displaySize.uiScalePct + delta)),
              })
            }
            onResetZoom100={handleResetActualSize}
            onApplyLaptopComfort={handleApplyLaptopComfort}
            onSwitchToExcelMode={toggleExcelWorkspaceMode}
            onSwitchToOsMode={toggleOsWorkspaceMode}
            onSwitchToAppleOsMode={() => activateOsEdition('apple_os')}
            onSwitchToColorOsMode={() => activateOsEdition('color_os')}
            onSwitchToWindowsOsMode={() => activateOsEdition('windows_os')}
            onExitSapMode={toggleSapWorkspaceMode}
          />
        )}

        {osWorkspaceMode && !focusMode && (
          <OsBottomDock
            navItems={excelVisibleNavItems}
            pinnedTabs={pinnedTabs}
            activeTab={visualActiveTab}
            onSelectTab={(tabId) => {
              switchTabInstant(tabId);
              setOsDesktopMinimized(false);
              setOsStartMenuOpen(false);
            }}
            getTabCountLabel={(id) => getTabCountLabel(id) || ''}
            osEdition={osEdition}
            onChangeOsEdition={handleChangeOsEdition}
            wallpaperId={osWallpaperId}
            onChangeWallpaper={handleChangeOsWallpaper}
            desktopMinimized={osDesktopMinimized}
            onToggleDesktopMinimized={() => {
              setOsDesktopMinimized((v) => !v);
              setOsStartMenuOpen(false);
            }}
            startMenuOpen={osStartMenuOpen}
            onToggleStartMenu={() => setOsStartMenuOpen((v) => !v)}
            onOpenQuickPopup={() => {
              if (showQuickInputPopup) setShowQuickInputPopup(false);
              else openQuickInputPopup('focus-vehicle');
            }}
            onOpenDailyAudit={() => setShowDailyAuditModal(true)}
            auditIssueCount={dailyAuditIssues.length}
            onOpenCloudModal={() => setShowCloudModal(true)}
            onOpenOsSettings={() => setOsSettingsOpen(true)}
            onOpenPowerMenu={() => setOsPowerMenuOpen(true)}
            onSwitchToSapMode={toggleSapWorkspaceMode}
            onSwitchToExcelMode={toggleExcelWorkspaceMode}
            onExitOsMode={toggleOsWorkspaceMode}
            canGoBack={canGoBack}
            onGoBack={() => {
              void handleGoBackStep();
            }}
            onOpenRemoteBot={() => setShowRemoteBotModal(true)}
            remoteBotRunning={Boolean(vl01nBotStatus?.running || remoteRelayState?.botRunning)}
            remotePcOnline={Boolean(
              remoteRelayState && Date.now() - (remoteRelayState.pcOnlineAtMs || 0) < 300000
            )}
          />
        )}

        {osWorkspaceMode && (
          <>
            <OsSettingsModal
              open={osSettingsOpen}
              onClose={() => setOsSettingsOpen(false)}
              appBrandTitle={appBrandTitle}
              osEdition={osEdition}
              onChangeOsEdition={handleChangeOsEdition}
              wallpaperId={osWallpaperId}
              onChangeWallpaper={handleChangeOsWallpaper}
              motionEnabled={osMotionEnabled}
              onToggleMotion={handleToggleOsMotion}
              advanceSettings={osAdvanceSettings}
              onChangeAdvanceSettings={handleChangeOsAdvanceSettings}
              clipboardCount={osClipboardHistory.length}
              onOpenClipboardHistory={() => setOsClipboardOpen(true)}
              deskMode={deskMode}
              onSelectDeskMode={(modeId) => {
                setDeskMode(modeId);
                setShowAllDeskTabs(false);
                const allowed = DESK_MODE_TABS[modeId];
                if (allowed && !allowed.includes(activeTab)) setActiveTab(allowed[0]);
              }}
              userRolePreset={userRolePreset}
              onSelectRolePreset={(preset) => {
                setUserRolePreset(preset);
                setShowAllDeskTabs(false);
                const allowed = ROLE_PRESET_TABS[preset];
                if (allowed && !allowed.includes(activeTab)) setActiveTab(allowed[0]);
              }}
              rolePresetLabels={ROLE_PRESET_LABELS}
              showAllDeskTabs={showAllDeskTabs}
              onToggleShowAllDeskTabs={() => setShowAllDeskTabs((v) => !v)}
              tableDensity={tableDensity}
              onToggleDensity={() => {
                const next = tableDensity === 'compact' ? 'comfortable' : 'compact';
                setTableDensity(next);
                saveTableDensity(next);
              }}
              uiScalePct={displaySize.uiScalePct}
              onAdjustZoom={(delta) =>
                handleChangeDisplaySize({
                  ...displaySize,
                  uiScalePct: Math.min(115, Math.max(85, displaySize.uiScalePct + delta)),
                })
              }
              onResetZoom100={handleResetActualSize}
              onApplyLaptopComfort={handleApplyLaptopComfort}
              showSapStrip={showSapStrip}
              onToggleSapStrip={() => setShowSapStrip((v) => !v)}
              showCalcWidget={showCalcWidget}
              onToggleCalcWidget={() => setShowCalcWidget((v) => !v)}
              flexToolbarOpen={flexToolbarOpen}
              onToggleFlexToolbar={handleToggleFlexToolbar}
              onToggleFocusMode={() => setFocusMode((v) => !v)}
              onOpenThemeModal={() => setShowThemeModal(true)}
              onOpenSupervisorPin={() => setSupervisorPinModalMode('manage')}
              hasActiveSupervisorPin={hasActiveSupervisorPin}
              osLockPin={osLockPin}
              onChangeOsLockPin={handleChangeOsLockPin}
              onTriggerLock={() => setOsLocked(true)}
              onTriggerRestart={handleTriggerOsRestart}
              onTriggerPowerOff={handleTriggerOsPowerOff}
              onSwitchToSapMode={toggleSapWorkspaceMode}
              onSwitchToExcelMode={toggleExcelWorkspaceMode}
              onExitOsMode={toggleOsWorkspaceMode}
            />
            <OsPowerMenuModal
              open={osPowerMenuOpen}
              onClose={() => setOsPowerMenuOpen(false)}
              osEdition={osEdition}
              wallpaperId={osWallpaperId}
              onLock={() => setOsLocked(true)}
              onRestart={handleTriggerOsRestart}
              onPowerOff={handleTriggerOsPowerOff}
              onOpenSettings={() => setOsSettingsOpen(true)}
            />
            <OsLockScreenOverlay
              open={osLocked && osPowerPhase === 'active'}
              appBrandTitle={appBrandTitle}
              osEdition={osEdition}
              userDisplayName={
                firebaseUser ? firebaseUser.displayName || firebaseUser.email || 'Operator' : null
              }
              deskMode={deskMode}
              distinctDemandCount={distinctDemandCount}
              pendingRowCount={cleanedData.length}
              osLockPin={osLockPin}
              autoLockMinutes={osAdvanceSettings.autoLockMinutes}
              colorOsAodClock={osAdvanceSettings.colorOsAodClock}
              colorOsPerformanceMode={osAdvanceSettings.colorOsPerformanceMode}
              onUnlock={() => setOsLocked(false)}
              onResetForgottenPin={() => {
                handleChangeOsLockPin('');
                setOsLocked(false);
              }}
              onPowerOff={handleTriggerOsPowerOff}
            />
            <OsClipboardDrawer
              open={osClipboardOpen}
              onClose={() => setOsClipboardOpen(false)}
              osEdition={osEdition}
              wallpaperId={osWallpaperId}
              items={osClipboardHistory}
              onCopyItem={(txt) => {
                if (typeof navigator !== 'undefined' && navigator.clipboard?.writeText) {
                  void navigator.clipboard.writeText(txt).catch(() => {});
                }
              }}
              onTogglePin={(id) =>
                saveClipboardList(
                  osClipboardHistory.map((item) =>
                    item.id === id ? { ...item, pinned: !item.pinned } : item
                  )
                )
              }
              onRemoveItem={(id) =>
                saveClipboardList(osClipboardHistory.filter((item) => item.id !== id))
              }
              onClearAll={() =>
                saveClipboardList(osClipboardHistory.filter((item) => Boolean(item.pinned)))
              }
            />
            <OsShiftNotesDrawer
              open={osShiftNotesOpen}
              onClose={() => setOsShiftNotesOpen(false)}
              osEdition={osEdition}
              wallpaperId={osWallpaperId}
              notes={osShiftNotes}
              onAddNote={handleAddOsShiftNote}
              onRemoveNote={handleRemoveOsShiftNote}
              onCopyNote={(txt) => {
                pushOsClipboardEntry(txt);
                if (typeof navigator !== 'undefined' && navigator.clipboard?.writeText) {
                  void navigator.clipboard.writeText(txt).catch(() => {});
                }
              }}
            />
            <OsNightLightFilter
              nightLight={osAdvanceSettings.nightLight}
              powerSaver={
                osEdition === 'color_os' && osAdvanceSettings.colorOsPerformanceMode === 'power_saver'
              }
            />
            <OsPowerTransitionOverlay
              phase={osPowerPhase}
              osEdition={osEdition}
              appBrandTitle={appBrandTitle}
              onPowerOn={handleTriggerOsPowerOn}
            />
          </>
        )}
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
          onLoadBackupSafe={handleLoadBackupSafe}
          onMergeBackup={handleMergeBackup}
          onInspectBackup={(snap) => {
            setInspectBackupId(snap.id);
            setActiveTab('demand_archive');
          }}
          onInspectBackupFileReadOnly={() => readonlyPeekFileInputRef.current?.click()}
          onDownloadBackupExcel={(snap) => {
            void exportArchiveBackupExcel(snap.records, snap.name.replace(/^Bkp_/, ''));
          }}
          onStartNewDay={handleStartNewDay}
          onClearPastDatesOnly={handleClearPastDatesOnly}
          onMonthEndPruneArchive={handleMonthEndPruneArchive}
          onHardResetAll={handleHardResetEverything}
        />
      )}

      {showExcelMacroModal && (
        <ExcelMacroExportModal
          onClose={() => setShowExcelMacroModal(false)}
          onExportWorkbook={handleExportWorkbookSafe}
          onDownloadOfflineExcelSoftwareZip={handleExportOfflineExcelSoftwareZip}
          onDownloadExactOfflineHtml={() => handleDownloadOfflineHtmlApp(true)}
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
          onOpenPasteVa05={() => setShowPasteVa05Modal(true)}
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

      {showPasteVa05Modal && (
        <PasteVa05RowsModal
          open={showPasteVa05Modal}
          onClose={() => setShowPasteVa05Modal(false)}
          cleanedData={cleanedData}
          archive={archive}
          partyRouteMaster={opsConfig.partyRouteMaster || []}
          accuracyOptions={{
            allowedPlants: parseWhitelistCsv(watchConfig.allowedPlantsCsv),
            excludeBlockedOrders: watchConfig.excludeBlockedPendingOrders,
            autoConvertMtToBags: watchConfig.autoConvertMtToBags,
          }}
          onConfirmMerge={handleConfirmPasteVa05Rows}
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
          onPullNow={() => handlePullCloudNow({ silent: false })}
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

      {showDeliverySlipsModal && (
        <DeliveryProofSlipsModal
          open={showDeliverySlipsModal}
          onClose={() => setShowDeliverySlipsModal(false)}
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

      {showHardCopyScannerModal && (
        <HardCopyDemandModal
          open={showHardCopyScannerModal}
          onClose={() => setShowHardCopyScannerModal(false)}
          cleanedData={cleanedData}
          archive={archive}
          vehicleDirectory={opsConfig.vehicleDirectory}
          shortNameAliases={shortNameAliases}
          partyRouteMaster={opsConfig.partyRouteMaster || []}
          defaultBagWeightKg={defaultBagWeightKg}
          onApplyDraft={handleLoadQuickInputWithDraft}
          onBatchMultiTruckGenerate={handleBatchMultiTruckGenerate}
          onSendToBulkBatchPad={(batchText) => {
            setPrefillBatchPadRequest({ nonce: Date.now(), text: batchText });
            setActiveTab('quick_input');
          }}
        />
      )}

      {showSapBillingModal && (
        <SapBillingReconcilerModal
          open={showSapBillingModal}
          onClose={() => {
            setShowSapBillingModal(false);
            setSapBillingInitialTab(undefined);
          }}
          archive={combinedRecoWithBackups.combinedArchive}
          backupDemandIds={combinedRecoWithBackups.backupDemandIds}
          cleanedData={cleanedData}
          partyRouteMaster={opsConfig.partyRouteMaster || []}
          historicalObdNos={historicalObdNos}
          initialSnapshot={lastSapRecoSnapshot}
          initialSubTab={sapBillingInitialTab}
          onPersistSnapshot={(snap) => setLastSapRecoSnapshot(snap)}
          defaultBagWeightKg={defaultBagWeightKg}
          onApplyMatchedObds={handleApplyBulkObdMatches}
          onSyncMismatchPlannedQty={handleSyncSapMismatchQty}
          onCreateDemandsFromSap={handleCreateDemandsFromSap}
          onMergeUnmatchedIntoDemand={handleMergeSapRowsIntoDemand}
          onMarkCarryForwardNextDay={handleMarkUnbilledCarryForward}
          onFixDemandVehicles={handleFixDemandVehiclesFromVl06o}
          onSyncSapPlants={handleSyncSapPlantsFromVl06o}
          onDeleteStaleSapDemands={handleDeleteStaleSapDemands}
          onLoadDemand={handleLoadSingleDemand}
          onOpenFullReco360={() => openOpsRadarWithTab('full_reco_360')}
          watchSyncInfo={{
            active: watchActive,
            needsPermissionResume: watchNeedsPermissionResume,
            folderLabel: watchConfig.folderLabel,
            scanning: watchScanningNow,
            onSyncWatchFolder: () => {
              void handleSyncWatchVl06o();
            },
            onOpenWatchModal: () => {
              setShowSapBillingModal(false);
              setShowWatchFolderModal(true);
            },
          }}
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
          onOpenMarkObd={(demandId) => setMarkObdDefaultId(demandId ?? '')}
          onOpenSapReconciler={() => openSapBillingWithTab()}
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
            const linkedAfterSelective = applyManualToRealSoAutoLink(
              updatedArchive,
              updatedCleaned,
              'VA05 Selective Reconcile'
            );
            cleanedRef.current = linkedAfterSelective.updatedCleaned;
            archiveRef.current = linkedAfterSelective.updatedArchive;
            setCleanedData(linkedAfterSelective.updatedCleaned);
            setArchive(linkedAfterSelective.updatedArchive);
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
            const linkedAfterSkip = applyManualToRealSoAutoLink(
              nextArchive,
              target.rows,
              'VA05 Skip Reconcile'
            );
            cleanedRef.current = linkedAfterSkip.updatedCleaned;
            archiveRef.current = linkedAfterSkip.updatedArchive;
            setCleanedData(linkedAfterSkip.updatedCleaned);
            setArchive(linkedAfterSkip.updatedArchive);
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
          navTabs={SHEET_NAV_ITEMS.map((item) => ({ id: item.id, label: item.label }))}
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

      {showUserGuideModal && (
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
      )}

      {(supervisorPinModalMode !== null || pinVerifyRequest !== null) && (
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
      )}

      {showShortcutsModal && (
        <ShortcutsHelpModal
          open={showShortcutsModal}
          onClose={() => setShowShortcutsModal(false)}
        />
      )}

      {showOfflinePortableModal && (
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
          onDownloadAndroidApkBuilderKit={(includeData) => {
            void handleDownloadAndroidApkBuilderKit(includeData);
          }}
          onDownloadOfflineExcelSoftwareZip={() => {
            void handleExportOfflineExcelSoftwareZip();
          }}
        />
      )}

      {showWatchFolderModal && (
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
          lastSapRecoSnapshot={lastSapRecoSnapshot}
          cloudConnected={Boolean(firebaseUser && cloudWorkspace)}
          cloudWorkspaceName={cloudWorkspace?.name || ''}
          syncBusy={syncBusy}
          onPullCloudNow={() => {
            void handlePullCloudNow({ silent: false });
          }}
          onOpenCloudSync={() => {
            setShowWatchFolderModal(false);
            setShowCloudModal(true);
          }}
          onOpenMultiSapDrop={() => {
            setShowWatchFolderModal(false);
            setShowMultiSapDropModal(true);
          }}
          onImportAndroidDirectoryFiles={async (files) => {
            const list = Array.from(files).filter(
              (f) => /\.(xlsx|xls|xlsm|csv)$/i.test(f.name) && !f.name.startsWith('~$')
            );
            if (list.length === 0) {
              pushToast(
                'warning',
                'No Excel Files Found',
                'Selected phone folder me koi .xlsx/.xls/.csv SAP file nahi mili.'
              );
              return;
            }
            const classified = await Promise.all(
              list.map(async (file) => {
                const det = await classifyWatchedSpreadsheet(file, watchConfigRef.current);
                const mapped: 'fg_stock' | 'pending_orders' | 'billing_obd' =
                  det === 'fg_stock'
                    ? 'fg_stock'
                    : det === 'billing_obd'
                    ? 'billing_obd'
                    : 'pending_orders';
                return { file, type: mapped };
              })
            );
            const orderWeight: Record<'fg_stock' | 'pending_orders' | 'billing_obd', number> = {
              fg_stock: 1,
              pending_orders: 2,
              billing_obd: 3,
            };
            classified.sort((a, b) => orderWeight[a.type] - orderWeight[b.type]);
            await handleSyncMultiSapFiles(classified);
            setShowWatchFolderModal(false);
          }}
          onOpenLastSapReco={openSapBillingWithTab}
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
      )}

      {sapSummaryModalTab !== null && (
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
      )}

      {(showAuthModal || showStartupAuthGate) && (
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
      )}

      {showAdminModal && (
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

      {showResetDataModal && (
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
      )}

      {/* Spotlight Command Palette, 2-Truck Balancer, Party History Drawer, Floating Calculator & 80mm Thermal Slip */}
      {showSpotlight && (
        <SpotlightCommandModal
          open={showSpotlight}
          onClose={() => {
            setShowSpotlight(false);
            setSpotlightTCodeHint(false);
          }}
          navTargets={SHEET_NAV_ITEMS.map((item) => ({
            id: item.id,
            label: item.label,
            shortcut: item.shortcut,
          }))}
          demandSummaries={getDistinctDemandSummaries(archive)}
          cleanedData={cleanedData}
          archive={archive}
          tcodeFocusHint={spotlightTCodeHint}
          tcodeItems={SAP_TCODE_CATALOG.map(
            (entry): SpotlightTCodeItem => ({
              tcode: entry.tcode,
              label: entry.label,
              module: entry.module,
              shortcut: entry.shortcut,
              run: () => {
                if (entry.tabId) {
                  setActiveTab(entry.tabId);
                  return;
                }
                switch (entry.actionId) {
                  case 'import_pending':
                    fileInputRef.current?.click();
                    break;
                  case 'export_workbook':
                    void handleExportWorkbookSafe();
                    break;
                  case 'quick_popup':
                    openQuickInputPopup('focus-vehicle');
                    break;
                  case 'backup_modal':
                    setShowBackupModal(true);
                    break;
                  case 'daily_audit':
                    setShowDailyAuditModal(true);
                    break;
                  case 'skipped_orders':
                    setShowSkippedOrdersModal(true);
                    break;
                  case 'laptop_comfort':
                    handleApplyLaptopComfort();
                    break;
                  case 'excel_mode':
                    setExcelWorkspaceMode(true);
                    setSapWorkspaceMode(false);
                    setOsWorkspaceMode(false);
                    try {
                      localStorage.setItem('gaadidispatch_v23_excel_workspace_mode', '1');
                      localStorage.setItem('gaadidispatch_v26_sap_workspace_mode', '0');
                      localStorage.setItem('gaadidispatch_v27_os_workspace_mode', '0');
                    } catch {
                      // ignore storage error
                    }
                    break;
                  case 'standard_mode':
                    setSapWorkspaceMode(false);
                    setExcelWorkspaceMode(false);
                    setOsWorkspaceMode(false);
                    try {
                      localStorage.setItem('gaadidispatch_v26_sap_workspace_mode', '0');
                      localStorage.setItem('gaadidispatch_v23_excel_workspace_mode', '0');
                      localStorage.setItem('gaadidispatch_v27_os_workspace_mode', '0');
                    } catch {
                      // ignore storage error
                    }
                    break;
                  case 'sap_mode':
                    activateSapWorkspaceMode();
                    break;
                  case 'os_mode':
                    activateOsWorkspaceMode();
                    break;
                  case 'apple_os_mode':
                    activateOsEdition('apple_os');
                    break;
                  case 'color_os_mode':
                    activateOsEdition('color_os');
                    break;
                  case 'windows_os_mode':
                    activateOsEdition('windows_os');
                    break;
                  case 'shortcuts_help':
                    setShowShortcutsModal(true);
                    break;
                  default:
                    break;
                }
              },
            })
          )}
          actions={
            [
              {
                id: 'switch_apple_os',
                label: 'Switch to Apple OS Look (macOS View)',
                hint: 'Traffic lights, frosted menu bar, SF-glass cards & floating dock',
                keywords: 'apple macos os view glass traffic lights dock',
                icon: 'theme',
                run: () => activateOsEdition('apple_os'),
              },
              {
                id: 'switch_color_os',
                label: 'Switch to ColorOS Look (Aquamorphic View)',
                hint: 'Fluid Cloud capsule, aqua-teal gradients, pill buttons & smart dock',
                keywords: 'coloros color os oppo aqua teal fluid cloud view',
                icon: 'theme',
                run: () => activateOsEdition('color_os'),
              },
              {
                id: 'switch_windows_os',
                label: 'Switch to Windows 11 Pro Look (Fluent Mica)',
                hint: 'Centered Start taskbar, Snap Split 2-pane & Fluent acrylic tiles',
                keywords: 'windows 11 win11 win 11 fluent mica taskbar snap view',
                icon: 'theme',
                run: () => activateOsEdition('windows_os'),
              },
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
      )}

      {showTruckBalancer && (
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
      )}

      {partyHistoryTarget !== null && (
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
      )}

      {showCalcWidget && (
        <FloatingCalculatorWidget
          open={showCalcWidget}
          onClose={() => setShowCalcWidget(false)}
          defaultBagWeightKg={defaultBagWeightKg}
          currentMatrix={currentMatrix}
          archive={archive}
          demandMeta={demandMeta}
          vehicleDirectory={opsConfig.vehicleDirectory}
          initialRequest={calcLoadRequest}
        />
      )}

      {showSapStrip && (
        <FloatingSapPunchStrip
          open={showSapStrip}
          onClose={() => setShowSapStrip(false)}
          matrix={currentMatrix}
          archive={archive}
          cleanedData={cleanedData}
          materialSlocs={opsConfig.materialSlocs}
          onOpenMarkObd={(targetDemandId) =>
            setMarkObdDefaultId(
              targetDemandId ||
                (currentMatrix && !currentMatrix.isMultiDemand ? currentMatrix.demandId : '')
            )
          }
          onOpenFioriBot={() => {
            setFioriBotInitialMode('vl01n');
            setShowFioriBotGlobal(true);
          }}
          onOpenDemandView={() => setActiveTab('demand_view')}
          onLoadDemand={handleLoadSingleDemand}
          onOpenSapPunchSheet={handleExportSapPunch}
        />
      )}

      {showFioriBotGlobal && (
        <FioriVl01nBotModal
          open={showFioriBotGlobal}
          onClose={() => setShowFioriBotGlobal(false)}
          initialMode={fioriBotInitialMode}
          currentMatrix={currentMatrix}
          archive={archive}
          cleanedData={cleanedData}
          materialSlocs={opsConfig.materialSlocs}
          demandMeta={demandMeta}
          externalSkuLedger={liveBotSkuLedger}
          onSkuLedgerChange={(nextLedger) => {
            setLiveBotSkuLedger(nextLedger);
            try {
              localStorage.setItem(SKU_LEDGER_MIRROR_KEY, JSON.stringify(nextLedger));
            } catch {
              // ignore
            }
          }}
          externalReObdDemands={liveBotReObdDemands}
          onReObdDemandsChange={(nextMap) => {
            setLiveBotReObdDemands(nextMap);
            try {
              localStorage.setItem(REOBD_DEMANDS_MIRROR_KEY, JSON.stringify(nextMap));
            } catch {
              // ignore
            }
          }}
          externalNewOrderAlerts={liveBotNewOrderAlerts}
          externalDc10SeparateSkus={liveDc10SeparateSkus}
          onDc10SeparateSkusChange={(nextSkus) => {
            const cleaned = nextSkus.length > 0 ? nextSkus : DEFAULT_DC10_SEPARATE_OBD_SKUS;
            setLiveDc10SeparateSkus(cleaned);
          }}
          onSetOrderSkip={handleSetBotOrderSkip}
          onMarkTrucksDone={handleMarkBotTrucksDone}
          onMarkOrderDone={handleMarkBotOrderDone}
          onRunTargetedOrder={(did, so) => {
            const arg = buildTargetedBotArg(did, so);
            const target = parseBotTargetArg(arg);
            const trucks = pushFreshQueueToVl01nExtension(true, target);
            if (trucks > 0) {
              handleRunVl01nBot(true);
              pushToast(
                'success',
                so ? `Running SO ${so}` : `Running ${did}`,
                'SAP Fiori VL01N tab par auto-run start ho gaya.'
              );
            } else {
              pushToast(
                'warning',
                'No Pending Orders',
                'Selected gaadi/order me abhi koi non-skipped pending item nahi hai.'
              );
            }
          }}
          cloudConnected={Boolean(firebaseUser && cloudWorkspace)}
          syncBusy={syncBusy}
          onPullCloudNow={() => {
            void handlePullCloudNow({ silent: false });
          }}
          onOpenMultiSapDrop={() => {
            setShowFioriBotGlobal(false);
            setShowMultiSapDropModal(true);
          }}
          onOpenAndroidSyncCenter={() => {
            setShowFioriBotGlobal(false);
            setShowWatchFolderModal(true);
          }}
          onApplyCapturedObds={(pairs) => handleApplyBulkObdMatches(pairs)}
          onApplyPrintedBills={(entries) => handleApplyPrintedBills(entries)}
          onOpenBulkObdModal={() => {
            setShowFioriBotGlobal(false);
            setShowBulkObdModal(true);
          }}
          onOpenDemo={() => {
            setShowFioriBotGlobal(false);
            setShowVl01nDemoModal(true);
          }}
        />
      )}

      {inAppHudOpen && !focusMode && (
        <InAppBotHudWidget
          open={inAppHudOpen && !focusMode}
          onClose={() => toggleInAppHud(false)}
          activeTab={inAppHudTab}
          onChangeTab={handleChangeInAppHudTab}
          vl01nStatus={vl01nBotStatus}
          billStatus={billBotStatus}
          sapSyncStatus={sapSyncBotStatus}
          todayStats={liveBotTodayStats}
          currentMatrix={currentMatrix}
          archive={archive}
          cleanedData={cleanedData}
          fgStock={effectiveFgStock}
          materialSlocs={opsConfig.materialSlocs}
          demandMeta={demandMeta}
          onRunVl01nBot={handleRunVl01nBot}
          onStopVl01nBot={handleStopVl01nBot}
          onStopBillBot={handleStopBillBot}
          onOpenSetupModal={(mode) => {
            setFioriBotInitialMode(mode);
            setShowFioriBotGlobal(true);
          }}
          onOpenBulkObdModal={() => setShowBulkObdModal(true)}
          onOpenVl06oReco={() => setActiveTab('vl06o_reco')}
        />
      )}

      {showVl01nDemoModal && (
        <SapVl01nDemoModal
          open={showVl01nDemoModal}
          onClose={() => setShowVl01nDemoModal(false)}
          onPublishedQueue={(msg) => pushToast('success', 'Demo Queue Sent', msg)}
        />
      )}

      {showThermalModal && (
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
      )}

      {showBrandStampModal && (
        <BrandStampSignatureModal
          open={showBrandStampModal}
          onClose={() => setShowBrandStampModal(false)}
          branding={activeBranding}
          onSaveBranding={handleSaveBranding}
          notify={(tone, title, detail) => pushToast(tone, title, detail || '')}
        />
      )}

      {showDeliveryBillingModal && (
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
      )}

      {showMultiSapDropModal && (
        <MultiFileSapDropModal
          open={showMultiSapDropModal}
          onClose={() => setShowMultiSapDropModal(false)}
          watchConfig={watchConfig}
          onSyncFiles={handleSyncMultiSapFiles}
        />
      )}

      {showDailyAuditModal && (
        <DailyAuditModal
          open={showDailyAuditModal}
          onClose={() => setShowDailyAuditModal(false)}
          issues={dailyAuditIssues}
          dateLabel={localDateIso()}
          onJumpToTab={(tabId, targetDemandId) => {
            setShowDailyAuditModal(false);
            if (targetDemandId && tabId === 'demand_view') {
              handleLoadSingleDemand(targetDemandId);
            } else {
              setActiveTab(tabId as SheetTabId);
            }
          }}
        />
      )}

      {/* Quick Input Popup Window (All Functions · Minimize / Maximize / Restore · Ctrl+Enter = Create & Close) */}
      {showQuickInputPopup && quickPopupWindowMode === 'minimized' && (
        <div
          className="no-print fixed bottom-3 right-3 bg-gradient-to-r from-indigo-900 via-slate-900 to-blue-900 text-white border border-indigo-400/50 rounded-lg shadow-2xl px-3 py-2 flex items-center gap-2.5 max-w-[95vw]"
          style={{ zIndex: 48 }}
          role="dialog"
          aria-label="Quick Input Popup Window (Minimized)"
        >
          <button
            type="button"
            onClick={() => setQuickPopupWindowMode('normal')}
            className="inline-flex items-center gap-1.5 text-xs font-bold hover:text-indigo-200 transition-colors"
            title="Popup wapas Normal size me kholein"
          >
            <Layers className="w-3.5 h-3.5 text-indigo-300 shrink-0" />
            <span>Quick Input Popup</span>
          </button>
          {vehicleNo.trim() && (
            <span className="px-1.5 py-0.5 rounded bg-emerald-500/25 border border-emerald-400/40 text-[10px] font-mono-num font-bold text-emerald-100">
              {vehicleNo.trim()}
            </span>
          )}
          <div className="flex items-center gap-1 ml-1">
            <button
              type="button"
              onClick={() => setQuickPopupWindowMode('normal')}
              title="Restore Window (Normal Size)"
              className="inline-flex items-center gap-1 px-2 py-1 rounded bg-white/15 hover:bg-white/25 text-white text-[11px] font-semibold transition-colors"
            >
              <Maximize2 className="w-3 h-3" />
              <span>Restore</span>
            </button>
            <button
              type="button"
              onClick={() => setQuickPopupWindowMode('maximized')}
              title="Maximize Fullscreen"
              className="inline-flex items-center gap-1 px-2 py-1 rounded bg-indigo-600 hover:bg-indigo-500 text-white text-[11px] font-semibold transition-colors"
            >
              <Maximize2 className="w-3 h-3" />
              <span>Max</span>
            </button>
            <button
              type="button"
              onClick={() => setShowQuickInputPopup(false)}
              title="Close Popup"
              aria-label="Close Quick Input Popup"
              className="p-1 rounded bg-rose-600 hover:bg-rose-700 text-white transition-colors"
            >
              <X className="w-3.5 h-3.5" />
            </button>
          </div>
        </div>
      )}

      {showQuickInputPopup && quickPopupWindowMode !== 'minimized' && (
        <div
          className={`no-print fixed inset-0 bg-slate-950/60 backdrop-blur-[1px] flex items-center justify-center ${
            quickPopupWindowMode === 'maximized' ? 'p-0' : 'p-0 sm:p-4'
          }`}
          style={{ zIndex: 48 }}
          role="dialog"
          aria-modal="true"
          aria-label="Quick Input Popup Window"
        >
          <div
            className={`bg-slate-50 border-slate-300 shadow-2xl w-full flex flex-col overflow-hidden transition-all ${
              quickPopupWindowMode === 'maximized'
                ? 'h-full max-w-none max-h-none rounded-none border-0'
                : 'border-0 sm:border rounded-none sm:rounded-xl max-w-[1440px] h-[100dvh] sm:h-auto sm:max-h-[94vh]'
            }`}
          >
            <div
              onDoubleClick={() =>
                setQuickPopupWindowMode((m) => (m === 'maximized' ? 'normal' : 'maximized'))
              }
              title="Double-click header to Maximize / Restore"
              className="px-3 sm:px-4 py-2.5 bg-gradient-to-r from-indigo-900 via-slate-900 to-blue-900 text-white flex flex-wrap items-center justify-between gap-2 shrink-0 select-none"
            >
              <div className="flex flex-wrap items-center gap-2 min-w-0">
                <button
                  type="button"
                  onClick={() => setShowQuickInputPopup(false)}
                  className="inline-flex items-center gap-1 px-2 py-1 rounded bg-white/15 hover:bg-white/25 text-white text-xs font-bold whitespace-nowrap"
                  title="Popup band karke pichhli screen par jayein"
                >
                  <ArrowLeft className="w-3.5 h-3.5" />
                  <span>Back</span>
                </button>
                <span className="inline-flex items-center gap-1.5 text-sm font-bold whitespace-nowrap">
                  <Layers className="w-4 h-4 text-indigo-300" />
                  Quick Input Popup
                </span>
                <span className="hidden sm:inline px-2 py-0.5 rounded bg-white/15 text-[11px] font-medium text-indigo-100 whitespace-nowrap">
                  Saare Functions Enabled
                </span>
                {vehicleNo.trim() && (
                  <span className="px-2 py-0.5 rounded bg-emerald-500/25 border border-emerald-400/40 text-[11px] font-mono-num font-bold text-emerald-100 whitespace-nowrap">
                    {vehicleNo.trim()}
                  </span>
                )}
              </div>
              <div className="flex flex-wrap items-center gap-1.5 text-[11px]">
                <span className="hidden lg:inline-flex items-center gap-1 px-2 py-0.5 rounded bg-white/10 text-slate-200">
                  <kbd className="px-1 bg-black/30 rounded font-mono-num">Ctrl+Enter</kbd>
                  <span>= Create &amp; Close</span>
                </span>
                <span className="hidden lg:inline-flex items-center gap-1 px-2 py-0.5 rounded bg-white/10 text-slate-200">
                  <kbd className="px-1 bg-black/30 rounded font-mono-num">Alt+⇧+⌫</kbd>
                  <span>= Clear &amp; Re-open</span>
                </span>
                <button
                  type="button"
                  onClick={() =>
                    handleClearQuickInput({ reopenPopup: true, focusTarget: 'focus-vehicle' })
                  }
                  title="Sabhi fields clear karein aur next Gaadi ke liye popup ready rakhein [Alt+Shift+Backspace]"
                  className="inline-flex items-center gap-1 px-2.5 py-1 rounded bg-white/15 hover:bg-white/25 text-white font-semibold transition-colors whitespace-nowrap"
                >
                  <RotateCcw className="w-3.5 h-3.5" />
                  <span>Clear</span>
                </button>
                <button
                  type="button"
                  onClick={() => setQuickPopupWindowMode('minimized')}
                  title="Popup Minimize karein (niche floating bar me chhota ho jayega taaki piche sheet dekh sakein)"
                  aria-label="Minimize Quick Input Popup"
                  className="inline-flex items-center gap-1 px-2 py-1 rounded bg-white/15 hover:bg-white/25 text-white font-semibold transition-colors whitespace-nowrap"
                >
                  <Minus className="w-3.5 h-3.5" />
                  <span className="hidden sm:inline">Min</span>
                </button>
                <button
                  type="button"
                  onClick={() =>
                    setQuickPopupWindowMode((m) => (m === 'maximized' ? 'normal' : 'maximized'))
                  }
                  title={
                    quickPopupWindowMode === 'maximized'
                      ? 'Normal Size me wapas layein (Restore)'
                      : 'Fullscreen Maximize karein'
                  }
                  aria-label={
                    quickPopupWindowMode === 'maximized'
                      ? 'Restore Quick Input Popup Size'
                      : 'Maximize Quick Input Popup'
                  }
                  className="inline-flex items-center gap-1 px-2 py-1 rounded bg-white/15 hover:bg-white/25 text-white font-semibold transition-colors whitespace-nowrap"
                >
                  {quickPopupWindowMode === 'maximized' ? (
                    <>
                      <Minimize2 className="w-3.5 h-3.5" />
                      <span className="hidden sm:inline">Normal</span>
                    </>
                  ) : (
                    <>
                      <Maximize2 className="w-3.5 h-3.5" />
                      <span className="hidden sm:inline">Max</span>
                    </>
                  )}
                </button>
                <button
                  type="button"
                  onClick={() => setShowQuickInputPopup(false)}
                  title="Popup band karein (Esc) — Clear dabane par phir khulega"
                  className="inline-flex items-center gap-1 px-2.5 py-1 rounded bg-rose-600 hover:bg-rose-700 text-white font-semibold transition-colors whitespace-nowrap"
                >
                  <X className="w-3.5 h-3.5" />
                  <span>Close</span>
                </button>
              </div>
            </div>
            <div className="flex-1 overflow-y-auto p-3 sm:p-4">
              <QuickInputView {...quickInputViewProps} isPopupMode />
            </div>
          </div>
        </div>
      )}

      {showRemoteBotModal && (
        <RemoteBotControlModal
          open={showRemoteBotModal}
          onClose={() => {
            setShowRemoteBotModal(false);
            setRemoteBotFocusDemandId(null);
          }}
          isMobileRuntime={isPhoneClient}
          isCloudConnected={Boolean(firebaseUser && cloudWorkspace?.workspaceId)}
          cloudWorkspace={cloudWorkspace}
          onOpenCloudSetup={() => {
            setShowRemoteBotModal(false);
            setShowCloudModal(true);
          }}
          relayState={remoteRelayState}
          relayError={remoteRelayError}
          authEmail={firebaseUser?.email ?? null}
          authEmailVerified={Boolean(firebaseUser?.emailVerified)}
          onRefreshRelay={handleRefreshRelay}
          onPullCloudNow={(opts) => handlePullCloudNow({ silent: Boolean(opts?.silent) })}
          syncBusy={syncBusy}
          pcReceiverEnabled={pcReceiverEnabled}
          onTogglePcReceiver={handleTogglePcReceiver}
          localVl01nStatus={vl01nBotStatus}
          currentMatrix={currentMatrix}
          archive={archive}
          cleanedData={cleanedData}
          materialSlocs={opsConfig.materialSlocs}
          demandMeta={demandMeta}
          skuLedger={liveBotSkuLedger}
          reObdDemands={liveBotReObdDemands}
          newOrderAlerts={liveBotNewOrderAlerts}
          dc10SeparateSkus={liveDc10SeparateSkus}
          initialFocusDemandId={remoteBotFocusDemandId}
          onSetOrderSkip={handleSetBotOrderSkip}
          onResetDemandMemory={handleResetBotDemandMemory}
          onMarkTrucksDone={handleMarkBotTrucksDone}
          onMarkOrderDone={handleMarkBotOrderDone}
          onRequestExtSync={() => {
            if (!isPhoneClient) requestVl01nSyncFromExtension();
          }}
          sendingCmd={remoteCmdSending}
          onSendRemoteCommand={handleSendRemoteCommand}
          onLocalRunVl01n={(arg) => {
            const target = parseBotTargetArg(arg);
            const trucks = pushFreshQueueToVl01nExtension(true, target);
            if (trucks > 0) {
              handleRunVl01nBot(true);
            } else {
              pushToast(
                'warning',
                'No Pending Orders',
                'Selected gaadi me koi non-skipped pending order nahi hai.'
              );
            }
          }}
          onLocalStopVl01n={handleStopVl01nBot}
          onLocalSyncQueue={(arg) => {
            const target = parseBotTargetArg(arg);
            const trucks = pushFreshQueueToVl01nExtension(true, target);
            pushToast(
              trucks > 0 ? 'success' : 'warning',
              trucks > 0 ? 'Queue Synced to SAP Extension' : 'No Pending Demands',
              trucks > 0
                ? `${trucks} truck(s) queue SAP extension ko bhej diya.`
                : 'Pending queue khaali hai (ya skipped hai).'
            );
          }}
          onOpenFullVl01nModal={() => {
            setShowRemoteBotModal(false);
            setFioriBotInitialMode('vl01n');
            setShowFioriBotGlobal(true);
          }}
        />
      )}

      {/* Mobile Bottom Thumb Navigation Bar (Phone / Android APK) */}
      {!focusMode && !excelWorkspaceMode && !sapWorkspaceMode && !osWorkspaceMode && !showStartupAuthGate && (
        <nav
          aria-label="Mobile quick navigation"
          className="no-print md:hidden fixed bottom-0 left-0 right-0 z-30 bg-white/95 backdrop-blur border-t border-slate-200 shadow-[0_-4px_16px_rgba(15,23,42,0.08)] grid grid-cols-5 h-14 px-1"
        >
          <button
            type="button"
            disabled={!canGoBack}
            onClick={() => {
              void handleGoBackStep();
            }}
            className="flex flex-col items-center justify-center gap-0.5 text-[10px] font-bold text-slate-700 disabled:text-slate-300 active:bg-slate-100 rounded-md"
          >
            <ArrowLeft className="w-4 h-4" />
            <span>Back</span>
          </button>
          <button
            type="button"
            onClick={() => {
              if (showQuickInputPopup) setShowQuickInputPopup(false);
              switchTabInstant('quick_input');
            }}
            className={`flex flex-col items-center justify-center gap-0.5 text-[10px] font-bold rounded-md ${
              activeTab === 'quick_input' && !showQuickInputPopup
                ? 'text-blue-700 bg-blue-50/80'
                : 'text-slate-700 active:bg-slate-100'
            }`}
          >
            <LayoutGrid className="w-4 h-4" />
            <span>Quick</span>
          </button>
          <button
            type="button"
            onClick={() => {
              if (showQuickInputPopup) setShowQuickInputPopup(false);
              switchTabInstant('demand_view');
            }}
            className={`flex flex-col items-center justify-center gap-0.5 text-[10px] font-bold rounded-md ${
              activeTab === 'demand_view'
                ? 'text-blue-700 bg-blue-50/80'
                : 'text-slate-700 active:bg-slate-100'
            }`}
          >
            <Table2 className="w-4 h-4" />
            <span>Demand</span>
          </button>
          <button
            type="button"
            onClick={() => setShowRemoteBotModal(true)}
            className={`relative flex flex-col items-center justify-center gap-0.5 text-[10px] font-bold rounded-md ${
              vl01nBotStatus?.running || remoteRelayState?.botRunning
                ? 'text-emerald-800 bg-emerald-50'
                : showRemoteBotModal
                ? 'text-indigo-700 bg-indigo-50'
                : 'text-slate-700 active:bg-slate-100'
            }`}
          >
            <span className="relative inline-flex">
              <Bot className="w-4 h-4" />
              {(vl01nBotStatus?.running || remoteRelayState?.botRunning) && (
                <span className="absolute -top-0.5 -right-1 w-2 h-2 rounded-full bg-emerald-500 animate-ping" />
              )}
            </span>
            <span>Bot</span>
          </button>
          <button
            type="button"
            onMouseDown={(e) => e.stopPropagation()}
            onClick={() => setShowMobileToolsPopover((v) => !v)}
            className={`flex flex-col items-center justify-center gap-0.5 text-[10px] font-bold rounded-md ${
              showMobileToolsPopover
                ? 'text-indigo-700 bg-indigo-50'
                : 'text-slate-700 active:bg-slate-100'
            }`}
          >
            <Wrench className="w-4 h-4" />
            <span>Tools</span>
          </button>
        </nav>
      )}

      {/* Toast Notification Stack */}
      {toasts.length > 0 && (
        <div className="no-print fixed bottom-16 md:bottom-4 right-3 sm:right-4 z-50 flex flex-col gap-2 max-w-[calc(100vw-24px)] sm:max-w-sm w-full pointer-events-none">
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
