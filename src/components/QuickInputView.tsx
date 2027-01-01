import React, { useDeferredValue, useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  Archive,
  ArrowDown,
  ArrowLeft,
  ArrowUp,
  Calendar,
  Camera,
  Check,
  CheckCircle2,
  ClipboardList,
  ClipboardPaste,
  Clock,
  Code2,
  Copy,
  DatabaseBackup,
  Download,
  Eye,
  FilePlus2,
  FileSpreadsheet,
  FolderSearch,
  History,
  IndianRupee,
  Layers,
  ListPlus,
  MessageSquare,
  Mic,
  MicOff,
  MinusCircle,
  Package,
  Pin,
  Play,
  Plus,
  RefreshCw,
  RotateCcw,
  Route as RouteIcon,
  Save,
  Scale,
  Search,
  ShieldAlert,
  SlidersHorizontal,
  Sparkles,
  Trash2,
  Truck,
  Upload,
  X,
  Zap,
} from 'lucide-react';
import * as XLSX from 'xlsx';
import {
  buildDemandPlantStyleMap,
  getDistributionChannelStyle,
  getPlantCodeStyle,
  normalizeBadgePlantCode,
} from '../utils/colorEngine';
import { TruckCostOptimizerCard } from './TruckCostOptimizerCard';
import { AnimatedNumber, TruckLoadGauge } from './VisualEffects';
import { playSoundFx } from '../utils/soundFx';
import { getSpreadsheetFileAccept } from '../utils/watchFolderSync';
import {
  AdjacentRoutePair,
  AgencyRule,
  ArchiveRecord,
  CleanedOrderRow,
  DemandLogisticsMeta,
  DemandMatrixData,
  DuplicatePendingGroup,
  FgDeductionMode,
  FgProductionReceipt,
  FgStockItem,
  GateQueueEntry,
  MilkRunTemplate,
  MillPipelineBatch,
  MultiTruckBatchLine,
  PartyRouteMasterEntry,
  PersistedSapBillingRecoSnapshot,
  PreDemandLineOverride,
  QuickInputPreviewOrderLine,
  QuickInputTokenDiagnostic,
  QuickInputTokenOrderDateGroup,
  QuickPlanMode,
  RouteFreightRateCard,
  ShortNameAliases,
  SkuSubstituteRule,
  VehicleDirectoryEntry,
  VehicleWarningEntry,
} from '../types/demand';
import { ACTUAL_NATIVE_DISPLAY_SIZE, DisplaySizeSettings } from '../utils/appThemes';
import {
  autoPackPendingIntoBatchRows,
  detectDuplicatePendingOrders,
  expandAliasTokensInInput,
  getMaterialShortLabel,
  getPartyShortLabel,
  getVehicleWarning,
  nextHoldPlaceholderVehicle,
  parseMultiTruckBatchText,
  simulateMultiTruckBatch,
} from '../utils/dispatchExtras';
import {
  buildCommittedFgBySku,
  buildOrderPlanKey,
  buildPlannedQtyMap,
  collectAvailableOrderDatesForInput,
  collectTokenOrderDateGroups,
  computeOrderAgeDays,
  diagnoseQuickInputTokens,
  extractAgency,
  formatDisplayDate,
  isPosOrderRow,
  localDateIso,
  lookupSearchTermStatusInPending,
  normalizeDateIso,
  normalizeSkuKey,
  parseUnitWeightKg,
  pickFifoPartiesForCapacity,
  previewQuickInputDemand,
  routeMatches,
  tokenizeInSequence,
} from '../utils/demandEngine';
import { copyTextToClipboard } from '../utils/clipboard';
import {
  buildCreditAlertLookup,
  buildLiveFgBalanceRows,
  buildTransporterDispatchMemo,
  computePastFreightComparison,
  CreditAlertInfo,
  detectSameDayDoubleLoads,
  enrichVariantShortagesWithPipeline,
  evaluateRouteFreightRate,
  findLastTripForVehicle,
  findSmallBagMergers,
  findStockSubstitutes,
  getVehicleComplianceAlerts,
  suggestUnderLoadTopupParties,
} from '../utils/opsEngine';
import {
  buildKnownPartySuggestions,
  buildKnownVehicleSuggestions,
  filterPartySuggestions,
  filterVehicleSuggestions,
} from '../utils/partyVehicleCatalog';

interface QuickInputViewProps {
  vehicleNo: string;
  rawParties: string;
  routeFilter: string;
  planMode: QuickPlanMode;
  posCode: string;
  selectedOrderDates: string[];
  tokenOrderDates?: Record<string, string[]>;
  quickDemandDate?: string;
  preDemandOverrides?: Record<string, PreDemandLineOverride>;
  quickFreightMode: '' | 'FIXED' | 'PER_BAG' | 'PER_MT';
  quickFreightRate: string;
  quickDriverContact?: string;
  defaultQuickFreightMode?: '' | 'FIXED' | 'PER_BAG' | 'PER_MT';
  recentFreightPresets?: Array<{ mode: 'FIXED' | 'PER_BAG' | 'PER_MT'; rate: number }>;
  lastUnmatchedTokens: string[];
  onChangeVehicleNo: (val: string) => void;
  onChangeRawParties: (val: string) => void;
  onChangeRouteFilter: (val: string) => void;
  onChangePlanMode: (mode: QuickPlanMode) => void;
  onChangePosCode: (val: string) => void;
  onChangeSelectedOrderDates: (dates: string[]) => void;
  onChangeTokenOrderDates?: (datesByToken: Record<string, string[]>) => void;
  onChangeQuickDemandDate?: (dateIso: string) => void;
  onChangePreDemandOverrides?: React.Dispatch<
    React.SetStateAction<Record<string, PreDemandLineOverride>>
  >;
  onChangeQuickFreightMode: (mode: '' | 'FIXED' | 'PER_BAG' | 'PER_MT') => void;
  onChangeQuickFreightRate: (val: string) => void;
  onChangeQuickDriverContact?: (val: string) => void;
  onChangeDefaultQuickFreightMode?: (mode: '' | 'FIXED' | 'PER_BAG' | 'PER_MT') => void;
  onRemoveRecentFreightPreset?: (idx: number) => void;
  onOpenManualDemand: (prefillDr?: string) => void;
  onOpenManualExcelUpload: () => void;
  onOpenPasteVa05?: () => void;
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  currentMatrix: DemandMatrixData | null;
  hasUnsavedEdits: boolean;
  onGenerateDemand: (afterActionOverride?: 'open_demand' | 'stay_draft') => void;
  mainQuickAfterCreateAction?: 'open_demand' | 'stay_draft';
  onChangeMainQuickAfterCreateAction?: (mode: 'open_demand' | 'stay_draft') => void;
  onSaveEditedDemand: () => void;
  onOpenPreviewModal: () => void;
  onExportSapPunch: () => void;
  onOpenBackupModal: () => void;
  onDeductArchived: () => void;
  onOpenDeleteModal: () => void;
  onOpenDailySummary: () => void;
  onOpenMarkObdModal: () => void;
  onOpenRemainingBalance: () => void;
  onTriggerImportFile: () => void;
  onApplyAllAndSync: () => void;
  onClearQuickInput: () => void;
  onExportWorkbook: () => void;
  onOpenExcelMacroModal: () => void;
  onOpenRoutePlanner?: () => void;
  onOpenPipelineHub?: () => void;
  onOpenWhatsAppParser?: () => void;
  onOpenHardCopyScanner?: () => void;
  fgStock?: FgStockItem[];
  openingFgStock?: FgStockItem[];
  productionReceipts?: FgProductionReceipt[];
  millPipeline?: MillPipelineBatch[];
  agencyRules?: Record<string, AgencyRule>;
  vehicleDirectory?: VehicleDirectoryEntry[];
  adjacentRoutePairs?: AdjacentRoutePair[];
  skuSubstitutes?: SkuSubstituteRule[];
  materialSlocs?: Record<string, string>;
  fgDeductionMode?: FgDeductionMode;
  onChangeFgDeductionMode?: (mode: FgDeductionMode) => void;
  onSyncFgBaselineNow?: () => void;
  fgBaselineAt?: string;
  defaultBagWeightKg?: number;
  gateQueue?: GateQueueEntry[];
  onAssignGateQueueVehicle?: (entry: GateQueueEntry) => void;
  partyRouteMaster?: PartyRouteMasterEntry[];
  milkRunTemplates?: MilkRunTemplate[];
  onApplyMilkRunTemplate?: (tpl: MilkRunTemplate) => void;
  onOpenMasterSheet?: () => void;
  onOpenSkippedDrawer?: () => void;
  onOpenPartyHistory?: (target: { drCode?: string; agNo?: string; partyName?: string }) => void;
  onManualCleanSalesOrders?: () => void;
  onOpenSapSummary?: (tab: 'routes' | 'summary' | 'mapping') => void;
  isDemoData: boolean;
  onRemoveDemoData: () => void;
  shortNameAliases?: ShortNameAliases;
  vehicleWarnings?: Record<string, VehicleWarningEntry>;
  restoredAutoDraftAt?: string | null;
  onDismissAutoDraftBanner?: () => void;
  onBatchMultiTruckGenerate?: (
    lines: MultiTruckBatchLine[]
  ) => { createdCount: number; failedTokens: string[] };
  rapidNextTruckMode?: boolean;
  onToggleRapidNextTruckMode?: () => void;
  lastRapidCreated?: {
    demandId: string;
    vehicleNo: string;
    colorCode: string;
    bags: number;
    mt: number;
  } | null;
  onOpenDemandView?: () => void;
  prefillBatchPadRequest?: { nonce: number; text: string } | null;
  onLoadBatchRowInQuickInput?: (draft: {
    tokensText: string;
    vehicleNo?: string;
    routeFilter?: string;
  }) => void;
  yesterdayCarryForwardItems?: Array<{
    demandId: string;
    vehicleNo: string;
    colorCode: string;
    dateIso: string;
    bags: number;
    kind: 'POSTPONED' | 'SHORT_CUT';
    drTokens: string[];
    reason?: string;
  }>;
  onLoadCarryForwardDemand?: (demandId: string) => void;
  lastSapRecoSnapshot?: PersistedSapBillingRecoSnapshot | null;
  onOpenLastSapReco?: (
    subTab?: 'matches' | 'mismatches' | 'unmatched' | 'date_summary' | 'detailed_audit'
  ) => void;
  backupsCount?: number;
  onPeekLatestBackup?: () => void;
  onOpenFreightSearch?: () => void;
  onOpenVl06oReco?: () => void;
  routeRateCards?: RouteFreightRateCard[];
  demandMeta?: Record<string, DemandLogisticsMeta>;
  onOpenMultiSapDrop?: () => void;
  onOpenDailyAudit?: () => void;
  dailyAuditCount?: number;
  displaySize?: DisplaySizeSettings;
  isPopupMode?: boolean;
  onOpenAsPopup?: () => void;
  excelMode?: boolean;
  draftTabs?: Array<{
    id: string;
    label: string;
    vehicleNo: string;
    rawParties: string;
    posCode?: string;
    bags?: number;
    mt?: number;
    hasShortFg?: boolean;
    isReady?: boolean;
  }>;
  activeDraftTabId?: string;
  onSwitchDraftTab?: (id: string) => void;
  onAddDraftTab?: () => void;
  onCloseDraftTab?: (id: string) => void;
  onMovePartyToDraft?: (params: {
    token: string;
    seqIdx: number;
    targetDraftId: string;
    lineIds: string[];
    drCode?: string;
    agNo?: string;
    posCode?: string;
  }) => void;
  onGenerateAllDrafts?: () => void;
  onBack?: () => void;
  backLabel?: string;
}

type SpeechRecognitionResultEventLike = {
  results?: ArrayLike<ArrayLike<{ transcript?: string }>>;
};
type SpeechRecognitionInstanceLike = {
  lang: string;
  interimResults: boolean;
  maxAlternatives: number;
  onresult: ((ev: SpeechRecognitionResultEventLike) => void) | null;
  onerror: (() => void) | null;
  onend: (() => void) | null;
  start: () => void;
  stop: () => void;
};
type SpeechRecognitionCtorLike = new () => SpeechRecognitionInstanceLike;

const DR_GROUP_PALETTES = [
  {
    dotCls: 'bg-blue-600',
    badgeCls: 'bg-blue-700 text-white',
    groupHeaderCls: 'bg-blue-50/95 border-blue-200 text-blue-950',
    leftBorderCls: 'border-l-4 border-l-blue-600',
    rowTintCls: 'bg-blue-50/20 hover:bg-blue-50/50',
    pillActiveCls: 'bg-blue-700 text-white border-blue-700 shadow-xs',
    pillIdleCls: 'bg-blue-50/80 text-blue-950 border-blue-200 hover:bg-blue-100',
    qtyTextCls: 'text-blue-800',
  },
  {
    dotCls: 'bg-emerald-600',
    badgeCls: 'bg-emerald-700 text-white',
    groupHeaderCls: 'bg-emerald-50/95 border-emerald-200 text-emerald-950',
    leftBorderCls: 'border-l-4 border-l-emerald-600',
    rowTintCls: 'bg-emerald-50/20 hover:bg-emerald-50/50',
    pillActiveCls: 'bg-emerald-700 text-white border-emerald-700 shadow-xs',
    pillIdleCls: 'bg-emerald-50/80 text-emerald-950 border-emerald-200 hover:bg-emerald-100',
    qtyTextCls: 'text-emerald-800',
  },
  {
    dotCls: 'bg-indigo-600',
    badgeCls: 'bg-indigo-700 text-white',
    groupHeaderCls: 'bg-indigo-50/95 border-indigo-200 text-indigo-950',
    leftBorderCls: 'border-l-4 border-l-indigo-600',
    rowTintCls: 'bg-indigo-50/20 hover:bg-indigo-50/50',
    pillActiveCls: 'bg-indigo-700 text-white border-indigo-700 shadow-xs',
    pillIdleCls: 'bg-indigo-50/80 text-indigo-950 border-indigo-200 hover:bg-indigo-100',
    qtyTextCls: 'text-indigo-800',
  },
  {
    dotCls: 'bg-amber-600',
    badgeCls: 'bg-amber-700 text-white',
    groupHeaderCls: 'bg-amber-50/95 border-amber-200 text-amber-950',
    leftBorderCls: 'border-l-4 border-l-amber-600',
    rowTintCls: 'bg-amber-50/20 hover:bg-amber-50/50',
    pillActiveCls: 'bg-amber-700 text-white border-amber-700 shadow-xs',
    pillIdleCls: 'bg-amber-50/80 text-amber-950 border-amber-200 hover:bg-amber-100',
    qtyTextCls: 'text-amber-800',
  },
  {
    dotCls: 'bg-purple-600',
    badgeCls: 'bg-purple-700 text-white',
    groupHeaderCls: 'bg-purple-50/95 border-purple-200 text-purple-950',
    leftBorderCls: 'border-l-4 border-l-purple-600',
    rowTintCls: 'bg-purple-50/20 hover:bg-purple-50/50',
    pillActiveCls: 'bg-purple-700 text-white border-purple-700 shadow-xs',
    pillIdleCls: 'bg-purple-50/80 text-purple-950 border-purple-200 hover:bg-purple-100',
    qtyTextCls: 'text-purple-800',
  },
  {
    dotCls: 'bg-teal-600',
    badgeCls: 'bg-teal-700 text-white',
    groupHeaderCls: 'bg-teal-50/95 border-teal-200 text-teal-950',
    leftBorderCls: 'border-l-4 border-l-teal-600',
    rowTintCls: 'bg-teal-50/20 hover:bg-teal-50/50',
    pillActiveCls: 'bg-teal-700 text-white border-teal-700 shadow-xs',
    pillIdleCls: 'bg-teal-50/80 text-teal-950 border-teal-200 hover:bg-teal-100',
    qtyTextCls: 'text-teal-800',
  },
  {
    dotCls: 'bg-rose-600',
    badgeCls: 'bg-rose-700 text-white',
    groupHeaderCls: 'bg-rose-50/95 border-rose-200 text-rose-950',
    leftBorderCls: 'border-l-4 border-l-rose-600',
    rowTintCls: 'bg-rose-50/20 hover:bg-rose-50/50',
    pillActiveCls: 'bg-rose-700 text-white border-rose-700 shadow-xs',
    pillIdleCls: 'bg-rose-50/80 text-rose-950 border-rose-200 hover:bg-rose-100',
    qtyTextCls: 'text-rose-800',
  },
  {
    dotCls: 'bg-cyan-600',
    badgeCls: 'bg-cyan-700 text-white',
    groupHeaderCls: 'bg-cyan-50/95 border-cyan-200 text-cyan-950',
    leftBorderCls: 'border-l-4 border-l-cyan-600',
    rowTintCls: 'bg-cyan-50/20 hover:bg-cyan-50/50',
    pillActiveCls: 'bg-cyan-700 text-white border-cyan-700 shadow-xs',
    pillIdleCls: 'bg-cyan-50/80 text-cyan-950 border-cyan-200 hover:bg-cyan-100',
    qtyTextCls: 'text-cyan-800',
  },
] as const;

function getDrGroupPalette(seqIdx: number) {
  const idx = Math.max(0, (Number(seqIdx) || 1) - 1) % DR_GROUP_PALETTES.length;
  return DR_GROUP_PALETTES[idx];
}

export const QuickInputView: React.FC<QuickInputViewProps> = React.memo(({
  vehicleNo,
  rawParties,
  routeFilter,
  planMode,
  posCode,
  selectedOrderDates,
  tokenOrderDates = {},
  quickDemandDate = '',
  preDemandOverrides: externalPreDemandOverrides,
  quickFreightMode,
  quickFreightRate,
  quickDriverContact = '',
  defaultQuickFreightMode = '',
  recentFreightPresets = [],
  lastUnmatchedTokens,
  onChangeVehicleNo,
  onChangeRawParties,
  onChangeRouteFilter,
  onChangePlanMode,
  onChangePosCode,
  onChangeSelectedOrderDates,
  onChangeTokenOrderDates,
  onChangeQuickDemandDate,
  onChangePreDemandOverrides,
  onChangeQuickFreightMode,
  onChangeQuickFreightRate,
  onChangeQuickDriverContact,
  onChangeDefaultQuickFreightMode,
  onRemoveRecentFreightPreset,
  onOpenManualDemand,
  onOpenManualExcelUpload,
  onOpenPasteVa05,
  cleanedData,
  archive,
  currentMatrix,
  hasUnsavedEdits,
  onGenerateDemand,
  onSaveEditedDemand,
  onOpenPreviewModal,
  onExportSapPunch,
  onOpenBackupModal,
  onDeductArchived,
  onOpenDeleteModal,
  onOpenDailySummary,
  onOpenMarkObdModal,
  onOpenRemainingBalance,
  onTriggerImportFile,
  onApplyAllAndSync,
  onClearQuickInput,
  onExportWorkbook,
  onOpenExcelMacroModal,
  onOpenRoutePlanner,
  onOpenPipelineHub,
  onOpenWhatsAppParser,
  onOpenHardCopyScanner,
  fgStock = [],
  openingFgStock,
  productionReceipts = [],
  millPipeline = [],
  agencyRules = {},
  vehicleDirectory = [],
  adjacentRoutePairs = [],
  skuSubstitutes = [],
  materialSlocs = {},
  fgDeductionMode = 'UNPUNCHED',
  onChangeFgDeductionMode,
  onSyncFgBaselineNow,
  fgBaselineAt = '',
  defaultBagWeightKg = 50,
  gateQueue = [],
  onAssignGateQueueVehicle,
  partyRouteMaster = [],
  milkRunTemplates = [],
  onApplyMilkRunTemplate,
  onOpenMasterSheet,
  onOpenSkippedDrawer,
  onOpenPartyHistory,
  onManualCleanSalesOrders,
  onOpenSapSummary,
  isDemoData,
  onRemoveDemoData,
  shortNameAliases,
  vehicleWarnings = {},
  restoredAutoDraftAt = null,
  onDismissAutoDraftBanner,
  onBatchMultiTruckGenerate,
  rapidNextTruckMode = false,
  onToggleRapidNextTruckMode,
  mainQuickAfterCreateAction = rapidNextTruckMode ? 'stay_draft' : 'open_demand',
  onChangeMainQuickAfterCreateAction,
  lastRapidCreated = null,
  onOpenDemandView,
  prefillBatchPadRequest = null,
  onLoadBatchRowInQuickInput,
  yesterdayCarryForwardItems = [],
  onLoadCarryForwardDemand,
  lastSapRecoSnapshot = null,
  onOpenLastSapReco,
  backupsCount = 0,
  onPeekLatestBackup,
  onOpenFreightSearch,
  onOpenVl06oReco,
  routeRateCards = [],
  demandMeta = {},
  onOpenMultiSapDrop,
  onOpenDailyAudit,
  dailyAuditCount = 0,
  displaySize = ACTUAL_NATIVE_DISPLAY_SIZE,
  isPopupMode = false,
  onOpenAsPopup,
  excelMode = false,
  draftTabs,
  activeDraftTabId,
  onSwitchDraftTab,
  onAddDraftTab,
  onCloseDraftTab,
  onMovePartyToDraft,
  onGenerateAllDrafts,
  onBack,
  backLabel,
}) => {
  const [independentSplitScroll, setIndependentSplitScroll] = useState<boolean>(() => {
    try {
      const saved = localStorage.getItem('gd_qi_split_scroll_v1');
      return saved === null ? true : saved === 'true';
    } catch {
      return true;
    }
  });
  const toggleIndependentSplitScroll = () => {
    setIndependentSplitScroll((prev) => {
      const next = !prev;
      try {
        localStorage.setItem('gd_qi_split_scroll_v1', String(next));
      } catch {
        // ignore storage errors
      }
      return next;
    });
  };
  const [partyPickerSearch, setPartyPickerSearch] = useState('');
  const [sortByOldest, setSortByOldest] = useState(false);
  const [ageFilter, setAgeFilter] = useState<'ALL' | 'FRESH' | 'AGING' | 'URGENT'>('ALL');
  const [showAllVariantsPreview, setShowAllVariantsPreview] = useState(false);
  const [agencyShortFilterGroupKey, setAgencyShortFilterGroupKey] = useState<string>('ALL');
  const [showAllAgencyShortVariants, setShowAllAgencyShortVariants] = useState(false);
  const [quickCapMt, setQuickCapMt] = useState<number>(16);
  const [quickMaxBags, setQuickMaxBags] = useState<number>(0);
  const [selectedPartyOrder, setSelectedPartyOrder] = useState<string[]>([]);
  const [expressLineInput, setExpressLineInput] = useState('');
  const [voiceField, setVoiceField] = useState<
    'vehicle' | 'rate' | 'parties' | 'express' | null
  >(null);
  const [showMultiTruckModal, setShowMultiTruckModal] = useState(false);
  const [multiTruckPadTab, setMultiTruckPadTab] = useState<'grid' | 'text'>('grid');
  const [multiTruckRawText, setMultiTruckRawText] = useState('');
  const [autoPackTargetMt, setAutoPackTargetMt] = useState<number>(16);
  const [batchPartyQuickSearch, setBatchPartyQuickSearch] = useState('');
  const [batchGridRows, setBatchGridRows] = useState<
    Array<{ id: string; vehicleNo: string; partiesText: string; freightText: string }>
  >(() =>
    Array.from({ length: 10 }, (_, idx) => ({
      id: `brow_init_${idx}`,
      vehicleNo: '',
      partiesText: '',
      freightText: '',
    }))
  );
  const [multiTruckResultNote, setMultiTruckResultNote] = useState<string | null>(null);
  const [copiedTransporterMemo, setCopiedTransporterMemo] = useState(false);
  const [orderDatePopupEnabled, setOrderDatePopupEnabled] = useState<boolean>(() => {
    try {
      const saved = localStorage.getItem('gd_order_date_popup_enabled');
      return saved === null ? true : saved === 'true';
    } catch {
      return true;
    }
  });
  const [orderSkuInspectorEnabled, setOrderSkuInspectorEnabled] = useState<boolean>(() => {
    try {
      const saved = localStorage.getItem('gd_quick_sku_inspector_enabled');
      return saved === null ? true : saved === 'true';
    } catch {
      return true;
    }
  });
  const [skuInspectorViewMode, setSkuInspectorViewMode] = useState<
    'SIMPLE' | 'MATRIX' | 'DETAILED'
  >(() => {
    try {
      const saved = localStorage.getItem('gd_quick_sku_view_mode_v2');
      return saved === 'SIMPLE' || saved === 'MATRIX' || saved === 'DETAILED'
        ? saved
        : 'SIMPLE';
    } catch {
      return 'SIMPLE';
    }
  });
  const [skipRateOnEnter, setSkipRateOnEnter] = useState<boolean>(() => {
    try {
      return localStorage.getItem('gd_skip_rate_on_enter') === 'true';
    } catch {
      return false;
    }
  });
  const [skipContactOnEnter, setSkipContactOnEnter] = useState<boolean>(() => {
    try {
      const saved = localStorage.getItem('gd_skip_contact_on_enter');
      return saved === null ? true : saved === 'true';
    } catch {
      return true;
    }
  });
  const [activeBatchGridRowIdx, setActiveBatchGridRowIdx] = useState<number>(0);
  const [skuInspectorSearch, setSkuInspectorSearch] = useState('');
  const [skuInspectorFilter, setSkuInspectorFilter] = useState<'ALL' | 'MODIFIED' | 'SHORT_FG'>(
    'ALL'
  );
  const [skuInspectorSelectedGroupKey, setSkuInspectorSelectedGroupKey] = useState<string | null>(
    null
  );
  const [matrixTargetBags, setMatrixTargetBags] = useState<string>('');
  const [localPreDemandOverrides, setLocalPreDemandOverrides] = useState<
    Record<string, PreDemandLineOverride>
  >({});
  const preDemandOverrides = externalPreDemandOverrides ?? localPreDemandOverrides;
  const setPreDemandOverrides = onChangePreDemandOverrides ?? setLocalPreDemandOverrides;
  const [dispatchOpsCollapsed, setDispatchOpsCollapsed] = useState<boolean>(false);
  const [qiAdjust, setQiAdjust] = useState<{
    topLeftPct: number;
    bottomLeftPct: number;
    formLabelColPx: number;
    formHintColPx: number;
    partiesBoxHeightPx: number;
    skuTableHeightPx: number;
    unplannedTableHeightPx: number;
  }>(() => {
    const def = {
      topLeftPct: 58,
      bottomLeftPct: 58,
      formLabelColPx: 124,
      formHintColPx: 92,
      partiesBoxHeightPx: 84,
      skuTableHeightPx: 240,
      unplannedTableHeightPx: 224,
    };
    try {
      const raw = localStorage.getItem('gd_qi_sheet_adjust_v1');
      if (!raw) return def;
      const p = JSON.parse(raw) as Partial<typeof def>;
      return {
        topLeftPct: Math.min(75, Math.max(36, Number(p.topLeftPct) || 58)),
        bottomLeftPct: Math.min(75, Math.max(36, Number(p.bottomLeftPct) || 58)),
        formLabelColPx: Math.min(220, Math.max(84, Number(p.formLabelColPx) || 124)),
        formHintColPx: Math.min(150, Math.max(62, Number(p.formHintColPx) || 92)),
        partiesBoxHeightPx: Math.min(320, Math.max(54, Number(p.partiesBoxHeightPx) || 84)),
        skuTableHeightPx: Math.min(620, Math.max(130, Number(p.skuTableHeightPx) || 240)),
        unplannedTableHeightPx: Math.min(580, Math.max(130, Number(p.unplannedTableHeightPx) || 224)),
      };
    } catch {
      return def;
    }
  });
  const [showQiAdjustBar, setShowQiAdjustBar] = useState<boolean>(false);
  const topSplitContainerRef = useRef<HTMLDivElement | null>(null);
  const bottomSplitContainerRef = useRef<HTMLDivElement | null>(null);
  const updateQiAdjust = (patch: Partial<typeof qiAdjust>) => {
    setQiAdjust((prev) => {
      const next = { ...prev, ...patch };
      try {
        localStorage.setItem('gd_qi_sheet_adjust_v1', JSON.stringify(next));
      } catch {
        // ignore storage errors
      }
      return next;
    });
  };
  const resetQiAdjust = () => {
    updateQiAdjust({
      topLeftPct: 58,
      bottomLeftPct: 58,
      formLabelColPx: 124,
      formHintColPx: 92,
      partiesBoxHeightPx: 84,
      skuTableHeightPx: 240,
      unplannedTableHeightPx: 224,
    });
  };
  const startVerticalDrag = (
    startY: number,
    initialVal: number,
    minVal: number,
    maxVal: number,
    field: 'partiesBoxHeightPx' | 'skuTableHeightPx' | 'unplannedTableHeightPx'
  ) => {
    const onMove = (ev: MouseEvent) => {
      const nextVal = Math.min(maxVal, Math.max(minVal, Math.round(initialVal + (ev.clientY - startY))));
      updateQiAdjust({ [field]: nextVal });
    };
    const onUp = () => {
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
    };
    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
  };
  const startHorizontalColDrag = (
    startX: number,
    initialVal: number,
    minVal: number,
    maxVal: number,
    field: 'formLabelColPx' | 'formHintColPx',
    invert = false
  ) => {
    const onMove = (ev: MouseEvent) => {
      const dx = invert ? startX - ev.clientX : ev.clientX - startX;
      const nextVal = Math.min(maxVal, Math.max(minVal, Math.round(initialVal + dx)));
      updateQiAdjust({ [field]: nextVal });
    };
    const onUp = () => {
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
    };
    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
  };
  const startPaneSplitDrag = (
    containerRef: React.RefObject<HTMLDivElement | null>,
    field: 'topLeftPct' | 'bottomLeftPct'
  ) => {
    const rect = containerRef.current?.getBoundingClientRect();
    if (!rect || rect.width <= 0) return;
    const onMove = (ev: MouseEvent) => {
      const pct = Math.min(75, Math.max(36, Math.round(((ev.clientX - rect.left) / rect.width) * 100)));
      updateQiAdjust({ [field]: pct });
    };
    const onUp = () => {
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
    };
    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
  };
  const [showOrderDatePopup, setShowOrderDatePopup] = useState(false);
  const [popupDraftDates, setPopupDraftDates] = useState<string[]>([]);
  const [popupDraftTokenDates, setPopupDraftTokenDates] = useState<Record<string, string[]>>({});
  const lastAutoDatePopupSigRef = useRef<string>('');
  const todayIso = localDateIso();
  const yesterdayIso = useMemo(() => {
    const d = new Date();
    d.setDate(d.getDate() - 1);
    return localDateIso(d);
  }, []);
  const tomorrowIso = useMemo(() => {
    const d = new Date();
    d.setDate(d.getDate() + 1);
    return localDateIso(d);
  }, []);
  const activePlanDateIso = (quickDemandDate || '').trim() || todayIso;
  const vehicleInputRef = useRef<HTMLInputElement | null>(null);
  const driverContactInputRef = useRef<HTMLInputElement | null>(null);
  const expressLineInputRef = useRef<HTMLInputElement | null>(null);
  const expressCreatedSourceRef = useRef<boolean>(false);
  const freightRateInputRef = useRef<HTMLInputElement | null>(null);
  const partiesInputRef = useRef<HTMLTextAreaElement | null>(null);
  const batchExcelInputRef = useRef<HTMLInputElement | null>(null);
  const voiceRecRef = useRef<SpeechRecognitionInstanceLike | null>(null);
  const deferredRawParties = useDeferredValue(rawParties);
  const deferredPartySearch = useDeferredValue(partyPickerSearch);
  const speechSupported =
    typeof window !== 'undefined' &&
    Boolean(
      (window as unknown as { SpeechRecognition?: unknown; webkitSpeechRecognition?: unknown })
        .SpeechRecognition ||
        (window as unknown as { webkitSpeechRecognition?: unknown }).webkitSpeechRecognition
    );

  const routesAvailable = useMemo(() => {
    const set = new Set<string>();
    cleanedData.forEach((r) => {
      if (r.route.trim()) set.add(r.route.trim());
    });
    return Array.from(set).sort();
  }, [cleanedData]);

  const unplannedAgencies = useMemo(() => {
    const plannedMap = buildPlannedQtyMap(archive);
    const agencySummary = new Map<
      string,
      {
        token: string;
        agNo: string;
        drCode: string;
        posCode: string;
        isPos: boolean;
        partyName: string;
        route: string;
        availQty: number;
        availMt: number;
        soCount: Set<string>;
        oldestAgeDays: number | null;
      }
    >();

    for (const row of cleanedData) {
      if (row.openQuantity <= 0) continue;
      if (!routeMatches(row.route, routeFilter)) continue;

      const rowIsPos = isPosOrderRow(row);
      if (
        (planMode === 'STANDARD' || planMode === 'OPEN_MARKET' || planMode === 'SELF_PICKUP') &&
        rowIsPos
      ) {
        continue;
      }

      const dr = row.drCode.trim().toUpperCase();
      const so = row.salesOrder.trim().toUpperCase();
      const mat = row.productCode.trim().toUpperCase();
      const pos = (row.posCode || '').trim().toUpperCase();
      const planKey = buildOrderPlanKey(dr, so, mat, row.agency, pos, row.partyName);
      const already = planKey ? plannedMap.get(planKey) || 0 : 0;
      let avail = 0;
      if (already >= row.openQuantity) {
        if (planKey) plannedMap.set(planKey, already - row.openQuantity);
      } else {
        avail = row.openQuantity - already;
        if (planKey) plannedMap.set(planKey, 0);
      }

      if (avail <= 0) continue;

      const unitKg = parseUnitWeightKg(row.productDescription, defaultBagWeightKg).kg;
      const rowMt = (avail * unitKg) / 1000;
      const ag = extractAgency(row.agency, row.partyName);
      const token = rowIsPos
        ? pos || (dr.startsWith('POS') ? dr : '') || ag || dr
        : ag || dr || pos;
      const key = `${rowIsPos ? 'POS' : 'RET'}||${token}||${dr}||${pos}`;
      const rowAge = computeOrderAgeDays(row.orderDate);
      const existing = agencySummary.get(key);
      if (!existing) {
        agencySummary.set(key, {
          token,
          agNo: ag,
          drCode: dr,
          posCode: pos,
          isPos: rowIsPos,
          partyName: row.partyName,
          route: row.route,
          availQty: avail,
          availMt: rowMt,
          soCount: new Set(so ? [so] : []),
          oldestAgeDays: rowAge,
        });
      } else {
        existing.availQty += avail;
        existing.availMt += rowMt;
        if (so) existing.soCount.add(so);
        if (
          rowAge !== null &&
          (existing.oldestAgeDays === null || rowAge > existing.oldestAgeDays)
        ) {
          existing.oldestAgeDays = rowAge;
        }
      }
    }

    const arr = Array.from(agencySummary.values());
    return arr.sort((a, b) => {
      if (planMode === 'POS' && a.isPos !== b.isPos) {
        return a.isPos ? -1 : 1;
      }
      if (sortByOldest) {
        const aa = a.oldestAgeDays ?? -1;
        const ab = b.oldestAgeDays ?? -1;
        if (ab !== aa) return ab - aa;
      }
      const ra = agencyRules[a.drCode]?.status;
      const rb = agencyRules[b.drCode]?.status;
      if (ra === 'PRIORITY' && rb !== 'PRIORITY') return -1;
      if (rb === 'PRIORITY' && ra !== 'PRIORITY') return 1;
      if (!sortByOldest) {
        const aa = a.oldestAgeDays ?? -1;
        const ab = b.oldestAgeDays ?? -1;
        if (ab !== aa) return ab - aa;
      }
      return 0;
    });
  }, [cleanedData, archive, routeFilter, planMode, agencyRules, sortByOldest, defaultBagWeightKg]);

  const typedTokens = useMemo(() => tokenizeInSequence(rawParties), [rawParties]);
  const typedSet = useMemo(
    () => new Set(typedTokens.map((t) => t.toUpperCase())),
    [typedTokens]
  );

  const expandedRawParties = useMemo(
    () => (shortNameAliases ? expandAliasTokensInInput(rawParties, shortNameAliases) : rawParties),
    [rawParties, shortNameAliases]
  );
  const expandedDeferredParties = useMemo(
    () =>
      shortNameAliases
        ? expandAliasTokensInInput(deferredRawParties, shortNameAliases)
        : deferredRawParties,
    [deferredRawParties, shortNameAliases]
  );
  const expandedTypedTokens = useMemo(
    () => tokenizeInSequence(expandedRawParties),
    [expandedRawParties]
  );
  const expandedTypedSet = useMemo(
    () => new Set(expandedTypedTokens.map((t) => t.toUpperCase())),
    [expandedTypedTokens]
  );

  const availableOrderDates = useMemo(
    () =>
      collectAvailableOrderDatesForInput({
        rawParties: expandedDeferredParties,
        routeFilter,
        cleanedData,
        archive,
        planMode,
        posCodeInput: posCode,
        defaultBagWeightKg,
        preDemandOverrides,
      }),
    [
      expandedDeferredParties,
      routeFilter,
      cleanedData,
      archive,
      planMode,
      posCode,
      defaultBagWeightKg,
      preDemandOverrides,
    ]
  );

  const tokenOrderDateGroups = useMemo<QuickInputTokenOrderDateGroup[]>(
    () =>
      collectTokenOrderDateGroups({
        rawParties: expandedDeferredParties,
        routeFilter,
        cleanedData,
        archive,
        planMode,
        posCodeInput: posCode,
        defaultBagWeightKg,
        preDemandOverrides,
      }),
    [
      expandedDeferredParties,
      routeFilter,
      cleanedData,
      archive,
      planMode,
      posCode,
      defaultBagWeightKg,
      preDemandOverrides,
    ]
  );

  const isPerPartyDateMode = tokenOrderDateGroups.length >= 2;
  const activeTokenDateFilterCount = useMemo(
    () => Object.values(tokenOrderDates).filter((arr) => arr.length > 0).length,
    [tokenOrderDates]
  );

  useEffect(() => {
    try {
      localStorage.setItem('gd_order_date_popup_enabled', String(orderDatePopupEnabled));
    } catch {
      // ignore storage errors
    }
  }, [orderDatePopupEnabled]);

  useEffect(() => {
    try {
      localStorage.setItem('gd_quick_sku_inspector_enabled', String(orderSkuInspectorEnabled));
    } catch {
      // ignore storage errors
    }
  }, [orderSkuInspectorEnabled]);

  useEffect(() => {
    try {
      localStorage.setItem('gd_quick_sku_view_mode_v2', skuInspectorViewMode);
    } catch {
      // ignore storage errors
    }
  }, [skuInspectorViewMode]);

  useEffect(() => {
    try {
      localStorage.setItem('gd_skip_rate_on_enter', String(skipRateOnEnter));
    } catch {
      // ignore storage errors
    }
  }, [skipRateOnEnter]);

  useEffect(() => {
    try {
      localStorage.setItem('gd_skip_contact_on_enter', String(skipContactOnEnter));
    } catch {
      // ignore storage errors
    }
  }, [skipContactOnEnter]);

  useEffect(() => {
    if (!rawParties.trim() && !posCode.trim()) {
      setSkuInspectorSearch('');
      setSkuInspectorFilter('ALL');
      setSkuInspectorSelectedGroupKey(null);
    }
  }, [rawParties, posCode]);

  useEffect(() => {
    if (selectedOrderDates.length === 0) return;
    const valid = new Set(availableOrderDates.map((d) => d.dateIso));
    const filtered = selectedOrderDates.filter((d) => valid.has(d));
    if (filtered.length !== selectedOrderDates.length) {
      onChangeSelectedOrderDates(filtered);
    }
  }, [availableOrderDates, selectedOrderDates, onChangeSelectedOrderDates]);

  useEffect(() => {
    if (!onChangeTokenOrderDates) return;
    const keys = Object.keys(tokenOrderDates);
    if (keys.length === 0) return;
    const groupByKey = new Map(tokenOrderDateGroups.map((g) => [g.tokenKey, g]));
    let changed = false;
    const next: Record<string, string[]> = {};
    for (const k of keys) {
      const grp = groupByKey.get(k);
      if (!grp) {
        changed = true;
        continue;
      }
      const validSet = new Set(grp.dates.map((d) => d.dateIso));
      const filtered = (tokenOrderDates[k] || []).filter((d) => validSet.has(d));
      if (filtered.length !== (tokenOrderDates[k] || []).length) {
        changed = true;
      }
      if (filtered.length > 0) {
        next[k] = filtered;
      }
    }
    if (changed) {
      onChangeTokenOrderDates(next);
    }
  }, [tokenOrderDateGroups, tokenOrderDates, onChangeTokenOrderDates]);

  const handleToggleTokenDate = (tokenKey: string, dateIso: string) => {
    if (!onChangeTokenOrderDates) return;
    if (selectedOrderDates.length > 0) {
      onChangeSelectedOrderDates([]);
    }
    const cur = tokenOrderDates[tokenKey] || [];
    const nextArr = cur.includes(dateIso)
      ? cur.filter((x) => x !== dateIso)
      : [...cur, dateIso];
    const nextMap = { ...tokenOrderDates };
    if (nextArr.length > 0) {
      nextMap[tokenKey] = nextArr;
    } else {
      delete nextMap[tokenKey];
    }
    onChangeTokenOrderDates(nextMap);
  };

  const hasAnyMultiDates =
    availableOrderDates.length >= 2 || tokenOrderDateGroups.some((g) => g.dates.length >= 2);

  const multiDatePopupSignature = useMemo(() => {
    if (!hasAnyMultiDates) return '';
    return [
      expandedDeferredParties.trim().toUpperCase(),
      posCode.trim().toUpperCase(),
      routeFilter.trim().toUpperCase(),
      planMode,
      tokenOrderDateGroups
        .map(
          (g) =>
            `${g.tokenKey}:${g.dates.map((d) => `${d.dateIso}=${d.rawTotalBags ?? d.totalBags}`).join(',')}`
        )
        .join(';'),
    ].join('|');
  }, [hasAnyMultiDates, expandedDeferredParties, posCode, routeFilter, planMode, tokenOrderDateGroups]);

  useEffect(() => {
    if (!multiDatePopupSignature) {
      lastAutoDatePopupSigRef.current = '';
      setShowOrderDatePopup(false);
      return;
    }
    if (!orderDatePopupEnabled) return;
    if (lastAutoDatePopupSigRef.current === multiDatePopupSignature) return;
    const timer = window.setTimeout(() => {
      lastAutoDatePopupSigRef.current = multiDatePopupSignature;
      setPopupDraftDates(selectedOrderDates);
      setPopupDraftTokenDates(tokenOrderDates);
      setShowOrderDatePopup(true);
    }, 650);
    return () => window.clearTimeout(timer);
  }, [multiDatePopupSignature, orderDatePopupEnabled, selectedOrderDates, tokenOrderDates]);

  useEffect(() => {
    if (!showOrderDatePopup) return;
    const onEsc = (ev: KeyboardEvent) => {
      if (ev.key === 'Escape') {
        ev.stopPropagation();
        setShowOrderDatePopup(false);
      }
    };
    window.addEventListener('keydown', onEsc, true);
    return () => window.removeEventListener('keydown', onEsc, true);
  }, [showOrderDatePopup]);

  useEffect(() => {
    if (!showMultiTruckModal) return;
    const onEsc = (ev: KeyboardEvent) => {
      if (ev.key === 'Escape') {
        ev.stopPropagation();
        setShowMultiTruckModal(false);
      }
    };
    window.addEventListener('keydown', onEsc, true);
    return () => window.removeEventListener('keydown', onEsc, true);
  }, [showMultiTruckModal]);

  const openOrderDatePopupNow = () => {
    if (availableOrderDates.length === 0 && tokenOrderDateGroups.length === 0) return;
    if (multiDatePopupSignature) {
      lastAutoDatePopupSigRef.current = multiDatePopupSignature;
    }
    setPopupDraftDates(selectedOrderDates);
    setPopupDraftTokenDates(tokenOrderDates);
    setShowOrderDatePopup(true);
  };

  const livePreview = useMemo(() => {
    const base = previewQuickInputDemand({
      rawParties: expandedDeferredParties,
      routeFilter,
      cleanedData,
      archive,
      fgStock,
      fgDeductionMode,
      fgBaselineAt,
      planMode,
      posCodeInput: posCode,
      orderDateFilter: selectedOrderDates,
      tokenOrderDates,
      defaultBagWeightKg,
      preDemandOverrides,
    });
    if (base.variantBreakdown.length === 0) return base;
    return {
      ...base,
      variantBreakdown: enrichVariantShortagesWithPipeline({
        variants: base.variantBreakdown,
        openingFgStock: openingFgStock || fgStock,
        productionReceipts,
        millPipeline,
      }),
    };
  }, [
    expandedDeferredParties,
    routeFilter,
    cleanedData,
    archive,
    fgStock,
    openingFgStock,
    productionReceipts,
    millPipeline,
    fgDeductionMode,
    fgBaselineAt,
    planMode,
    posCode,
    selectedOrderDates,
    tokenOrderDates,
    defaultBagWeightKg,
    preDemandOverrides,
  ]);

  const activeOrderLines = useMemo(
    () => (livePreview.orderLines || []).filter((ln) => !ln.deleted),
    [livePreview.orderLines]
  );

  const deletedOrderLines = useMemo(
    () => (livePreview.orderLines || []).filter((ln) => Boolean(ln.deleted)),
    [livePreview.orderLines]
  );

  const previewPartyGroups = useMemo(() => {
    const lines = activeOrderLines;
    if (lines.length === 0) return [];
    const groups: Array<{
      groupKey: string;
      seqIdx: number;
      token: string;
      drCode: string;
      agNo: string;
      posCode?: string;
      partyName: string;
      route: string;
      lines: QuickInputPreviewOrderLine[];
      selectedQty: number;
      totalAvailQty: number;
      selectedCount: number;
    }> = [];
    const map = new Map<string, (typeof groups)[number]>();
    for (const ln of lines) {
      const gk = `${ln.seqIdx}||${ln.drCode || ln.agNo || ln.partyName}||${ln.posCode || ''}`;
      let grp = map.get(gk);
      if (!grp) {
        grp = {
          groupKey: gk,
          seqIdx: ln.seqIdx,
          token: ln.token,
          drCode: ln.drCode,
          agNo: ln.agNo,
          posCode: ln.posCode,
          partyName: ln.partyName,
          route: ln.route,
          lines: [],
          selectedQty: 0,
          totalAvailQty: 0,
          selectedCount: 0,
        };
        map.set(gk, grp);
        groups.push(grp);
      }
      grp.lines.push(ln);
      grp.totalAvailQty += ln.maxAvailQty;
      if (ln.included && ln.effectiveQty > 0) {
        grp.selectedQty += ln.effectiveQty;
        grp.selectedCount += 1;
      }
    }
    return groups;
  }, [activeOrderLines]);

  const activeOverrideCount = useMemo(() => {
    const lines = livePreview.orderLines || [];
    let count = 0;
    for (const ln of lines) {
      if (ln.deleted || !ln.included || ln.effectiveQty !== ln.maxAvailQty) count += 1;
    }
    return count;
  }, [livePreview.orderLines]);

  const handleTogglePreviewLine = (line: QuickInputPreviewOrderLine) => {
    setPreDemandOverrides((prev) => {
      const cur = prev[line.lineId];
      const wasIncluded = cur ? !cur.deleted && cur.included : true;
      const nextIncluded = !wasIncluded;
      const next = { ...prev };
      if (nextIncluded && (cur?.qty === undefined || cur.qty === line.maxAvailQty)) {
        delete next[line.lineId];
      } else {
        next[line.lineId] = {
          included: nextIncluded,
          qty: nextIncluded
            ? cur?.qty && cur.qty > 0
              ? cur.qty
              : line.maxAvailQty
            : cur?.qty ?? line.maxAvailQty,
          deleted: false,
        };
      }
      return next;
    });
  };

  const handleChangePreviewLineQty = (line: QuickInputPreviewOrderLine, nextQtyRaw: number) => {
    const nextQty = Math.max(0, Math.round(Number(nextQtyRaw) || 0));
    setPreDemandOverrides((prev) => {
      const next = { ...prev };
      if (nextQty === line.maxAvailQty) {
        delete next[line.lineId];
      } else if (nextQty === 0) {
        next[line.lineId] = { included: false, qty: 0, deleted: false };
      } else {
        next[line.lineId] = { included: true, qty: nextQty, deleted: false };
      }
      return next;
    });
  };

  const handleChangeMatrixCellQty = (
    cellLines: QuickInputPreviewOrderLine[],
    nextQtyRaw: number
  ) => {
    if (cellLines.length === 0) return;
    if (cellLines.length === 1) {
      handleChangePreviewLineQty(cellLines[0], nextQtyRaw);
      return;
    }
    const nextTotal = Math.max(0, Math.round(Number(nextQtyRaw) || 0));
    setPreDemandOverrides((prev) => {
      const next = { ...prev };
      let remaining = nextTotal;
      cellLines.forEach((ln, idx) => {
        const isLast = idx === cellLines.length - 1;
        const assigned = isLast ? remaining : Math.min(ln.maxAvailQty, remaining);
        remaining = Math.max(0, remaining - assigned);
        if (assigned === ln.maxAvailQty) {
          delete next[ln.lineId];
        } else if (assigned === 0) {
          next[ln.lineId] = { included: false, qty: 0, deleted: false };
        } else {
          next[ln.lineId] = { included: true, qty: assigned, deleted: false };
        }
      });
      return next;
    });
  };

  const handleMatrixScaleGroup = (
    groupLines: QuickInputPreviewOrderLine[],
    mode: 'HALF' | 'FULL' | 'ZERO'
  ) => {
    if (groupLines.length === 0) return;
    setPreDemandOverrides((prev) => {
      const next = { ...prev };
      for (const ln of groupLines) {
        if (mode === 'FULL') {
          delete next[ln.lineId];
        } else if (mode === 'ZERO') {
          next[ln.lineId] = { included: false, qty: 0, deleted: false };
        } else {
          const halfQty = Math.max(1, Math.round(ln.maxAvailQty / 2));
          if (halfQty >= ln.maxAvailQty) {
            delete next[ln.lineId];
          } else {
            next[ln.lineId] = { included: true, qty: halfQty, deleted: false };
          }
        }
      }
      return next;
    });
  };

  const handleMatrixFitTargetBags = (targetBagsRaw: number) => {
    const lines = visiblePreviewPartyGroups.flatMap((g) => g.lines);
    if (lines.length === 0) return;
    const totalMax = lines.reduce((s, l) => s + l.maxAvailQty, 0);
    const target = Math.max(0, Math.min(totalMax, Math.round(Number(targetBagsRaw) || 0)));
    if (target >= totalMax) {
      setPreDemandOverrides((prev) => {
        const next = { ...prev };
        for (const l of lines) delete next[l.lineId];
        return next;
      });
      return;
    }
    const baseWeights = lines.map((l) => (l.included && l.effectiveQty > 0 ? l.effectiveQty : l.maxAvailQty));
    const baseSum = baseWeights.reduce((s, w) => s + w, 0) || totalMax || 1;
    const floors = lines.map((l, idx) => {
      const exact = (baseWeights[idx] / baseSum) * target;
      const floored = Math.min(l.maxAvailQty, Math.floor(exact));
      return { idx, floored, rem: exact - floored, max: l.maxAvailQty };
    });
    let diff = target - floors.reduce((s, f) => s + f.floored, 0);
    const order = [...floors].sort((a, b) => b.rem - a.rem);
    for (let pass = 0; pass < 2 && diff > 0; pass++) {
      for (const item of order) {
        if (diff <= 0) break;
        if (floors[item.idx].floored < item.max) {
          floors[item.idx].floored += 1;
          diff -= 1;
        }
      }
    }
    setPreDemandOverrides((prev) => {
      const next = { ...prev };
      lines.forEach((ln, idx) => {
        const q = floors[idx].floored;
        if (q === ln.maxAvailQty) {
          delete next[ln.lineId];
        } else if (q <= 0) {
          next[ln.lineId] = { included: false, qty: 0, deleted: false };
        } else {
          next[ln.lineId] = { included: true, qty: q, deleted: false };
        }
      });
      return next;
    });
  };

  const handleMatrixTrimShortFg = () => {
    if (skuMatrixRows.length === 0) return;
    setPreDemandOverrides((prev) => {
      const next = { ...prev };
      for (const row of skuMatrixRows) {
        const fgInfo = getPreviewLineFgInfo(row.sampleLine);
        if (!fgInfo || !fgInfo.isShort) continue;
        const cap = Math.max(0, Math.round(fgInfo.readyQty));
        const rowLines = Array.from(row.byGroup.values()).flatMap((c) => c.lines);
        const curSum = rowLines.reduce((s, l) => s + (l.included ? l.effectiveQty : 0), 0);
        if (curSum <= cap) continue;
        const floors = rowLines.map((l) => {
          const cur = l.included ? l.effectiveQty : 0;
          const exact = curSum > 0 ? (cur / curSum) * cap : 0;
          const floored = Math.min(l.maxAvailQty, Math.floor(exact));
          return { l, floored, rem: exact - floored };
        });
        let diff = cap - floors.reduce((s, f) => s + f.floored, 0);
        const sorted = [...floors].sort((a, b) => b.rem - a.rem);
        for (const item of sorted) {
          if (diff <= 0) break;
          if (item.floored < item.l.maxAvailQty) {
            item.floored += 1;
            diff -= 1;
          }
        }
        for (const item of floors) {
          if (item.floored === item.l.maxAvailQty) {
            delete next[item.l.lineId];
          } else if (item.floored <= 0) {
            next[item.l.lineId] = { included: false, qty: 0, deleted: false };
          } else {
            next[item.l.lineId] = { included: true, qty: item.floored, deleted: false };
          }
        }
      }
      return next;
    });
  };

  const handleResetPreviewLine = (lineId: string) => {
    setPreDemandOverrides((prev) => {
      if (!(lineId in prev)) return prev;
      const next = { ...prev };
      delete next[lineId];
      return next;
    });
  };

  const handleDeletePreviewLine = (line: QuickInputPreviewOrderLine) => {
    setPreDemandOverrides((prev) => ({
      ...prev,
      [line.lineId]: {
        included: false,
        qty: line.effectiveQty > 0 ? line.effectiveQty : line.maxAvailQty,
        deleted: true,
      },
    }));
  };

  const handleDeletePreviewGroup = (lines: QuickInputPreviewOrderLine[]) => {
    if (lines.length === 0) return;
    setPreDemandOverrides((prev) => {
      const next = { ...prev };
      for (const ln of lines) {
        next[ln.lineId] = {
          included: false,
          qty: ln.effectiveQty > 0 ? ln.effectiveQty : ln.maxAvailQty,
          deleted: true,
        };
      }
      return next;
    });
  };

  const handleRestorePreviewLine = (line: QuickInputPreviewOrderLine) => {
    setPreDemandOverrides((prev) => {
      const cur = prev[line.lineId];
      const next = { ...prev };
      const restoredQty = cur?.qty && cur.qty > 0 ? cur.qty : line.maxAvailQty;
      if (restoredQty === line.maxAvailQty) {
        delete next[line.lineId];
      } else {
        next[line.lineId] = {
          included: true,
          qty: restoredQty,
          deleted: false,
        };
      }
      return next;
    });
  };

  const focusSkuQtyInput = (targetLineId?: string) => {
    if (!orderSkuInspectorEnabled) {
      setOrderSkuInspectorEnabled(true);
    }
    requestAnimationFrame(() => {
      const escaped = targetLineId ? CSS.escape(targetLineId) : '';
      const el = targetLineId
        ? document.querySelector<HTMLInputElement>(`[data-qi-sku-line="${escaped}"]`) ||
          document.querySelector<HTMLInputElement>(`[data-qi-det-line="${escaped}"]`)
        : document.querySelector<HTMLInputElement>('[data-qi-sku-line]') ||
          document.querySelector<HTMLInputElement>('[data-qi-det-line]');
      if (el) {
        el.focus();
        el.select();
      }
    });
  };

  const handleSkuQtyKeyDown = (e: React.KeyboardEvent<HTMLInputElement>) => {
    if (e.ctrlKey || e.metaKey || e.altKey) return;
    if (e.key === 'Escape' || (e.key === 'Enter' && e.shiftKey)) {
      e.preventDefault();
      partiesInputRef.current?.focus();
      return;
    }
    const el = e.currentTarget;
    const mtxRow = el.getAttribute('data-qi-mtx-row');
    if (mtxRow && (e.key === 'ArrowLeft' || e.key === 'ArrowRight')) {
      e.preventDefault();
      const rowCells = Array.from(
        document.querySelectorAll<HTMLInputElement>('[data-qi-mtx-row]')
      ).filter((node) => node.getAttribute('data-qi-mtx-row') === mtxRow);
      const idx = rowCells.indexOf(el);
      if (idx < 0) return;
      const nextIdx = idx + (e.key === 'ArrowLeft' ? -1 : 1);
      if (nextIdx >= 0 && nextIdx < rowCells.length) {
        rowCells[nextIdx].focus();
        rowCells[nextIdx].select();
        rowCells[nextIdx].scrollIntoView({ block: 'nearest', inline: 'nearest' });
      }
      return;
    }
    if (e.key === 'Enter' || e.key === 'ArrowDown' || e.key === 'ArrowUp') {
      e.preventDefault();
      const mtxCol = el.getAttribute('data-qi-mtx-col');
      const all = mtxCol
        ? Array.from(document.querySelectorAll<HTMLInputElement>('[data-qi-mtx-col]')).filter(
            (node) => node.getAttribute('data-qi-mtx-col') === mtxCol
          )
        : Array.from(
            document.querySelectorAll<HTMLInputElement>(
              el.hasAttribute('data-qi-sku-line') ? '[data-qi-sku-line]' : '[data-qi-det-line]'
            )
          );
      const idx = all.indexOf(el);
      if (idx < 0) return;
      const delta = e.key === 'ArrowUp' ? -1 : 1;
      const nextIdx = idx + delta;
      if (nextIdx >= 0 && nextIdx < all.length) {
        all[nextIdx].focus();
        all[nextIdx].select();
        all[nextIdx].scrollIntoView({ block: 'nearest', inline: 'nearest' });
      } else if (nextIdx < 0 || e.key === 'Enter') {
        partiesInputRef.current?.focus();
      }
    }
  };

  const handleRestoreAllPreviewLines = () => {
    if (deletedOrderLines.length === 0) return;
    setPreDemandOverrides((prev) => {
      const next = { ...prev };
      for (const ln of deletedOrderLines) {
        const cur = next[ln.lineId];
        const restoredQty = cur?.qty && cur.qty > 0 ? cur.qty : ln.maxAvailQty;
        if (restoredQty === ln.maxAvailQty) {
          delete next[ln.lineId];
        } else {
          next[ln.lineId] = {
            included: true,
            qty: restoredQty,
            deleted: false,
          };
        }
      }
      return next;
    });
  };

  const handleTogglePreviewGroup = (lines: QuickInputPreviewOrderLine[], selectAll: boolean) => {
    setPreDemandOverrides((prev) => {
      const next = { ...prev };
      for (const ln of lines) {
        if (selectAll) {
          const cur = next[ln.lineId];
          if (!cur || cur.qty === undefined || cur.qty === ln.maxAvailQty) {
            delete next[ln.lineId];
          } else {
            next[ln.lineId] = {
              included: true,
              qty: cur.qty > 0 ? cur.qty : ln.maxAvailQty,
              deleted: false,
            };
          }
        } else {
          next[ln.lineId] = {
            included: false,
            qty: ln.effectiveQty > 0 ? ln.effectiveQty : ln.maxAvailQty,
            deleted: false,
          };
        }
      }
      return next;
    });
  };

  const handleSelectAllPreviewLines = (selectAll: boolean) => {
    if (activeOrderLines.length === 0) return;
    if (selectAll) {
      setPreDemandOverrides((prev) => {
        const next = { ...prev };
        for (const ln of activeOrderLines) {
          const cur = next[ln.lineId];
          if (!cur || cur.qty === undefined || cur.qty === ln.maxAvailQty) {
            delete next[ln.lineId];
          } else {
            next[ln.lineId] = {
              included: true,
              qty: cur.qty > 0 ? cur.qty : ln.maxAvailQty,
              deleted: false,
            };
          }
        }
        return next;
      });
    } else {
      setPreDemandOverrides((prev) => {
        const next = { ...prev };
        for (const ln of activeOrderLines) {
          next[ln.lineId] = {
            included: false,
            qty: ln.effectiveQty > 0 ? ln.effectiveQty : ln.maxAvailQty,
            deleted: false,
          };
        }
        return next;
      });
    }
  };

  const handleResetAllPreviewOverrides = () => {
    setPreDemandOverrides({});
  };

  const handleMovePreviewGroup = (seqIdxA: number, seqIdxB: number) => {
    const idxA = seqIdxA - 1;
    const idxB = seqIdxB - 1;
    if (idxA === idxB || idxA < 0 || idxB < 0) return;
    const rawTokens = tokenizeInSequence(rawParties);
    const useRaw = rawTokens.length === expandedTypedTokens.length;
    const baseTokens = useRaw ? [...rawTokens] : [...expandedTypedTokens];
    if (idxA >= baseTokens.length || idxB >= baseTokens.length) return;
    const temp = baseTokens[idxA];
    baseTokens[idxA] = baseTokens[idxB];
    baseTokens[idxB] = temp;
    onChangeRawParties(baseTokens.join(' '));
  };

  const getPrevDistinctSeqIdx = (seqIdx: number): number | null => {
    for (let i = previewPartyGroups.length - 1; i >= 0; i--) {
      if (previewPartyGroups[i].seqIdx < seqIdx) {
        return previewPartyGroups[i].seqIdx;
      }
    }
    return null;
  };

  const getNextDistinctSeqIdx = (seqIdx: number): number | null => {
    for (let i = 0; i < previewPartyGroups.length; i++) {
      if (previewPartyGroups[i].seqIdx > seqIdx) {
        return previewPartyGroups[i].seqIdx;
      }
    }
    return null;
  };

  const liveEstimatedFreight = useMemo(() => {
    const rate = Math.max(0, Number(quickFreightRate) || 0);
    if (rate <= 0 || !quickFreightMode) return 0;
    if (quickFreightMode === 'FIXED') return Math.round(rate);
    const mt = livePreview.totalMt || 0;
    if (mt <= 0) return 0;
    return quickFreightMode === 'PER_MT'
      ? Math.round(rate * mt)
      : Math.round(rate * 20 * mt);
  }, [quickFreightRate, quickFreightMode, livePreview.totalMt]);

  const previewPlantItems = useMemo(() => {
    const list = livePreview.plantBreakdown || [];
    const map = buildDemandPlantStyleMap(list.map((item) => ({ plantCode: item.plantCode })));
    return list
      .map((item, idx) => {
        const key = normalizeBadgePlantCode(item.plantCode);
        const style = map.get(key) || getPlantCodeStyle(item.plantCode, idx);
        return style ? { ...item, style } : null;
      })
      .filter((x): x is { plantCode: string; qty: number; style: NonNullable<ReturnType<typeof getPlantCodeStyle>> } => x !== null);
  }, [livePreview.plantBreakdown]);

  const previewDistItems = useMemo(() => {
    const list = livePreview.distChannelBreakdown || [];
    return list
      .map((item) => {
        const style = getDistributionChannelStyle(item.distChannel);
        return style ? { ...item, style } : null;
      })
      .filter((x): x is { distChannel: string; qty: number; style: NonNullable<ReturnType<typeof getDistributionChannelStyle>> } => x !== null);
  }, [livePreview.distChannelBreakdown]);

  const tokenDiagnostics = useMemo<QuickInputTokenDiagnostic[]>(
    () =>
      diagnoseQuickInputTokens({
        rawParties: expandedDeferredParties,
        routeFilter,
        cleanedData,
        archive,
        planMode,
        posCodeInput: posCode,
      }),
    [expandedDeferredParties, routeFilter, cleanedData, archive, planMode, posCode]
  );

  const blockedDiagnostics = useMemo<QuickInputTokenDiagnostic[]>(
    () => tokenDiagnostics.filter((d) => d.status !== 'READY'),
    [tokenDiagnostics]
  );

  const queuedDrCodes = useMemo(() => {
    const drs: string[] = [];
    for (const ag of unplannedAgencies) {
      if (
        expandedTypedSet.has(ag.token.toUpperCase()) ||
        expandedTypedSet.has(ag.drCode.toUpperCase()) ||
        (ag.posCode && expandedTypedSet.has(ag.posCode.toUpperCase()))
      ) {
        if (ag.drCode) drs.push(ag.drCode);
      }
    }
    return drs;
  }, [unplannedAgencies, expandedTypedSet]);

  const holdHits = useMemo(
    () =>
      queuedDrCodes
        .map((dr) => agencyRules[dr.toUpperCase()])
        .filter((r): r is AgencyRule => Boolean(r && r.status === 'HOLD')),
    [queuedDrCodes, agencyRules]
  );

  const creditAlertMap = useMemo(() => buildCreditAlertLookup(cleanedData), [cleanedData]);

  const creditAlertHits = useMemo(() => {
    const seen = new Set<string>();
    const hits: CreditAlertInfo[] = [];
    const lookupKeys = [
      ...queuedDrCodes.map((d) => d.trim().toUpperCase()),
      ...expandedTypedTokens.map((t) => t.trim().toUpperCase()),
      posCode.trim().toUpperCase(),
    ].filter(Boolean);
    for (const key of lookupKeys) {
      const info = creditAlertMap.get(key);
      if (!info) continue;
      const dedupeKey = (info.drCode || info.partyName).toUpperCase();
      if (!seen.has(dedupeKey)) {
        seen.add(dedupeKey);
        hits.push(info);
      }
    }
    return hits;
  }, [creditAlertMap, queuedDrCodes, expandedTypedTokens, posCode]);

  const waitingGateQueue = useMemo(
    () =>
      gateQueue
        .filter((q) => q.status === 'WAITING')
        .sort((a, b) => a.tokenNo - b.tokenNo),
    [gateQueue]
  );

  const sameDayDoubleHits = useMemo(
    () => detectSameDayDoubleLoads({ drCodesInDraft: queuedDrCodes, archive }),
    [queuedDrCodes, archive]
  );

  const duplicatePendingHits = useMemo<DuplicatePendingGroup[]>(() => {
    const tokensForCheck = [
      ...expandedTypedTokens,
      ...(posCode.trim() ? [posCode.trim()] : []),
    ];
    if (tokensForCheck.length === 0) return [];
    return detectDuplicatePendingOrders(cleanedData, archive, tokensForCheck).slice(0, 4);
  }, [cleanedData, archive, expandedTypedTokens, posCode]);

  const matchedVehicleEntry = useMemo(() => {
    const vehKey = vehicleNo.trim().toUpperCase().replace(/\s+/g, '');
    if (!vehKey) return null;
    return (
      vehicleDirectory.find(
        (v) => v.vehicleNo.trim().toUpperCase().replace(/\s+/g, '') === vehKey
      ) || null
    );
  }, [vehicleDirectory, vehicleNo]);

  const activeVehicleWarning = useMemo(
    () => getVehicleWarning(vehicleNo, vehicleWarnings),
    [vehicleNo, vehicleWarnings]
  );

  const vehicleComplianceAlerts = useMemo(
    () => getVehicleComplianceAlerts(matchedVehicleEntry),
    [matchedVehicleEntry]
  );

  const routeRateCheck = useMemo(() => {
    const rateNum = Math.max(0, Number(quickFreightRate) || 0);
    if (rateNum <= 0 || !quickFreightMode) return null;
    const effectiveRoute = routeFilter.trim();
    if (!effectiveRoute) return null;
    const estBaseFreight =
      quickFreightMode === 'PER_MT'
        ? Math.round(rateNum * Math.max(0, livePreview.totalMt))
        : quickFreightMode === 'PER_BAG'
        ? Math.round(rateNum * Math.max(0, livePreview.totalQty))
        : Math.round(rateNum);
    return evaluateRouteFreightRate(
      effectiveRoute,
      estBaseFreight,
      livePreview.totalQty,
      livePreview.totalMt,
      routeRateCards
    );
  }, [
    quickFreightRate,
    quickFreightMode,
    routeFilter,
    livePreview.totalQty,
    livePreview.totalMt,
    routeRateCards,
  ]);

  const pastFreightComparison = useMemo(
    () =>
      computePastFreightComparison({
        routeFilter,
        vehicleNo,
        archive,
        demandMeta,
        routeRateCards,
        enteredMode: quickFreightMode,
        enteredRate: Math.max(0, Number(quickFreightRate) || 0),
        totalBags: livePreview.totalQty,
        totalMt: livePreview.totalMt,
        defaultBagWeightKg,
        fallbackRoutes: previewPartyGroups.map((g) => g.route).filter(Boolean),
      }),
    [
      routeFilter,
      vehicleNo,
      archive,
      demandMeta,
      routeRateCards,
      quickFreightMode,
      quickFreightRate,
      livePreview.totalQty,
      livePreview.totalMt,
      defaultBagWeightKg,
      previewPartyGroups,
    ]
  );

  const handleCopyQuickTransporterMemo = async () => {
    const inferredRt =
      routeFilter.trim() ||
      pastFreightComparison?.effectiveRoute ||
      previewPartyGroups.find((g) => g.route)?.route ||
      'ALL';
    const memo = buildTransporterDispatchMemo({
      vehicleNo: vehicleNo.trim().toUpperCase(),
      route: inferredRt,
      planDateLabel: formatDisplayDate(activePlanDateIso),
      transporterName: matchedVehicleEntry?.transporterName || '',
      driverName: matchedVehicleEntry?.driverName || '',
      driverMobile: quickDriverContact.trim() || matchedVehicleEntry?.driverMobile || '',
      capacityMt: quickCapMt || matchedVehicleEntry?.defaultCapacityMt || 0,
      freightMode: quickFreightMode,
      freightRate: Math.max(0, Number(quickFreightRate) || 0),
      estimatedFreight: liveEstimatedFreight,
      totalBags: livePreview.totalQty,
      totalMt: livePreview.totalMt,
      parties: previewPartyGroups.map((g, i) => ({
        stopNo: i + 1,
        codeLabel: g.posCode ? g.posCode : g.agNo ? `AG ${g.agNo}` : g.drCode,
        partyName: g.partyName,
        bags: g.selectedQty,
        route: g.route,
      })),
    });
    const ok = await copyTextToClipboard(memo, 'Transporter Dispatch Memo');
    if (ok) {
      setCopiedTransporterMemo(true);
      setTimeout(() => setCopiedTransporterMemo(false), 1800);
    }
  };

  const makeBlankBatchRows = (count: number) =>
    Array.from({ length: count }, (_, i) => ({
      id: `brow_${Date.now()}_${i}_${Math.random().toString(36).slice(2, 6)}`,
      vehicleNo: '',
      partiesText: '',
      freightText: '',
    }));

  const convertTextToGridRows = (text: string) => {
    const parsed = parseMultiTruckBatchText(
      text,
      archive,
      defaultQuickFreightMode,
      vehicleDirectory
    );
    if (parsed.length === 0) return makeBlankBatchRows(10);
    const mapped = parsed.map((ln, idx) => ({
      id: `brow_${Date.now()}_${idx}`,
      vehicleNo: ln.vehicleNo,
      partiesText: ln.partiesText,
      freightText:
        ln.freightRate > 0 && ln.freightMode
          ? `${ln.freightRate} ${
              ln.freightMode === 'PER_BAG' ? 'Bag' : ln.freightMode === 'PER_MT' ? 'MT' : 'Fix'
            }`
          : '',
    }));
    while (mapped.length < 10) {
      mapped.push(...makeBlankBatchRows(1));
    }
    return mapped;
  };

  const convertGridRowsToText = (
    rows: Array<{ vehicleNo: string; partiesText: string; freightText: string }>
  ) =>
    rows
      .filter((r) => r.vehicleNo.trim() || r.partiesText.trim())
      .map((r) => {
        const veh = r.vehicleNo.trim().toUpperCase();
        const pt = r.partiesText.trim();
        const fr = r.freightText.trim();
        return `${veh}${pt ? ` : ${pt}` : ''}${fr ? ` | ${fr}` : ''}`;
      })
      .join('\n');

  const handleImportBatchExcelFile = async (file: File) => {
    try {
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(buf, { type: 'array' });
      const firstSheetName = wb.SheetNames[0];
      if (!firstSheetName) {
        setMultiTruckResultNote('Excel file khali hai — koi sheet nahi mili.');
        return;
      }
      const sheet = wb.Sheets[firstSheetName];
      const rawRows = XLSX.utils.sheet_to_json<unknown[]>(sheet, {
        header: 1,
        raw: false,
        defval: '',
      });
      const tsvLines: string[] = [];
      for (const r of rawRows) {
        if (!Array.isArray(r)) continue;
        const cells = r.map((c) =>
          String(c ?? '')
            .replace(/[\r\n\t]+/g, ' ')
            .trim()
        );
        if (!cells.some(Boolean)) continue;
        const firstNonEmptyIdx = cells.findIndex(Boolean);
        const trimmedCells = cells.slice(firstNonEmptyIdx);
        if (trimmedCells.length >= 2) {
          tsvLines.push(trimmedCells.filter((c, i) => i === 0 || Boolean(c)).join('\t'));
        } else if (trimmedCells[0]) {
          tsvLines.push(trimmedCells[0]);
        }
      }
      const joined = tsvLines.join('\n');
      const parsed = parseMultiTruckBatchText(
        joined,
        archive,
        defaultQuickFreightMode,
        vehicleDirectory
      );
      if (parsed.length === 0) {
        setMultiTruckResultNote(
          'Excel me koi valid Gaadi + DR Code row nahi mili. Col A me Gaadi No aur Col B me saare DR codes rakhein.'
        );
        return;
      }
      setMultiTruckRawText(joined);
      setBatchGridRows(convertTextToGridRows(joined));
      setMultiTruckResultNote(
        `Excel "${file.name}" se ${parsed.length} Gaadi row(s) load ho gayin — Live Match check karke Generate All dabayein.`
      );
    } catch (err) {
      setMultiTruckResultNote(
        err instanceof Error ? `Excel read error: ${err.message}` : 'Excel file read nahi ho payi.'
      );
    }
  };

  const handleDownloadTwoColExcelTemplate = () => {
    const wb = XLSX.utils.book_new();
    const sampleRows = [
      ['Gaadi No', 'DR Codes', 'Freight (Optional)'],
      ['PB04AA1446', '81, 14, 205', '600 MT'],
      ['HR38X9912', '105 108 210', ''],
      ['HOLD', '212, 215', ''],
    ];
    const ws = XLSX.utils.aoa_to_sheet(sampleRows);
    ws['!cols'] = [{ wch: 16 }, { wch: 36 }, { wch: 18 }];
    XLSX.utils.book_append_sheet(wb, ws, '2Col_Bulk_Demand');
    XLSX.writeFile(wb, 'Gaadi_DR_2Column_Template.xlsx');
  };

  const handleBatchGridPaste = (
    e: React.ClipboardEvent<HTMLInputElement>,
    startRowIdx: number,
    col: 'veh' | 'parties'
  ) => {
    const clip = e.clipboardData?.getData('text/plain') || '';
    if (!clip || (!clip.includes('\t') && !clip.includes('\n') && !clip.includes('\r'))) {
      return;
    }

    if (col === 'parties' && !clip.includes('\t')) {
      e.preventDefault();
      const mergedParties = clip
        .split(/\r?\n/)
        .map((s) => s.trim())
        .filter(Boolean)
        .join(' ');
      setBatchGridRows((prev) =>
        prev.map((r, i) =>
          i === startRowIdx
            ? {
                ...r,
                partiesText: r.partiesText.trim()
                  ? `${r.partiesText.trim()} ${mergedParties}`
                  : mergedParties,
              }
            : r
        )
      );
      return;
    }

    if (clip.includes('\t') || /[:=,]|->/.test(clip)) {
      const parsed = parseMultiTruckBatchText(
        clip,
        archive,
        defaultQuickFreightMode,
        vehicleDirectory
      );
      if (parsed.length === 0) return;
      e.preventDefault();
      const pastedGridRows = parsed.map((ln, idx) => ({
        id: `brow_paste_${Date.now()}_${idx}_${Math.random().toString(36).slice(2, 5)}`,
        vehicleNo: ln.vehicleNo,
        partiesText: ln.partiesText,
        freightText:
          ln.freightRate > 0 && ln.freightMode
            ? `${ln.freightRate} ${
                ln.freightMode === 'PER_BAG' ? 'Bag' : ln.freightMode === 'PER_MT' ? 'MT' : 'Fix'
              }`
            : '',
      }));
      setBatchGridRows((prev) => {
        const next = [...prev];
        while (next.length < startRowIdx + pastedGridRows.length) {
          next.push(...makeBlankBatchRows(1));
        }
        for (let i = 0; i < pastedGridRows.length; i += 1) {
          next[startRowIdx + i] = pastedGridRows[i];
        }
        return next;
      });
      setMultiTruckResultNote(`Excel se ${parsed.length} row(s) direct Grid me paste ho gayin!`);
      return;
    }

    if (col === 'veh') {
      const lines = clip
        .split(/\r?\n/)
        .map((s) => s.replace(/\s+/g, '').toUpperCase())
        .filter(Boolean);
      if (lines.length > 1) {
        e.preventDefault();
        setBatchGridRows((prev) => {
          const next = [...prev];
          while (next.length < startRowIdx + lines.length) {
            next.push(...makeBlankBatchRows(1));
          }
          for (let i = 0; i < lines.length; i += 1) {
            const rawV = lines[i];
            const resolved = /^\d{4}$/.test(rawV)
              ? knownVehicles
                  .find((kv) => kv.vehicleNo.toUpperCase().endsWith(rawV))
                  ?.vehicleNo.toUpperCase() || rawV
              : rawV === 'H'
              ? 'HOLD'
              : rawV;
            next[startRowIdx + i] = { ...next[startRowIdx + i], vehicleNo: resolved };
          }
          return next;
        });
      }
    }
  };

  const handleAutoPackPendingToBatch = (targetMt: number) => {
    const candidates = unplannedAgencies.map((ag) => {
      const rule = agencyRules[ag.drCode.toUpperCase()];
      const cr =
        creditAlertMap.get(ag.drCode.toUpperCase()) ||
        creditAlertMap.get(ag.token.toUpperCase());
      const isHardCreditBlock = Boolean(
        cr?.creditBlock && !cr.creditBlock.toLowerCase().startsWith('overdue')
      );
      return {
        token: ag.token,
        drCode: ag.drCode,
        posCode: ag.posCode,
        partyName: ag.partyName,
        route: ag.route,
        availQty: ag.availQty,
        availMt: ag.availMt,
        isBlocked: rule?.status === 'HOLD' || isHardCreditBlock,
      };
    });

    const packed = autoPackPendingIntoBatchRows({
      candidates,
      targetMt,
      routeFilter,
      archive,
      partyRouteMaster,
    });

    if (packed.length === 0) {
      setMultiTruckResultNote(
        'Auto-Pack ke liye koi open (non-HOLD) pending party nahi mili.'
      );
      return;
    }

    const mappedGrid = packed.map((p, idx) => ({
      id: `brow_autopack_${Date.now()}_${idx}`,
      vehicleNo: p.vehicleNo,
      partiesText: p.partiesText,
      freightText: '',
    }));
    while (mappedGrid.length < 10) {
      mappedGrid.push(...makeBlankBatchRows(1));
    }
    const rawLinesText = packed
      .map((p) => `${p.vehicleNo} : ${p.partiesText}`)
      .join('\n');
    setBatchGridRows(mappedGrid);
    setMultiTruckRawText(rawLinesText);
    setMultiTruckPadTab('grid');
    const totalBags = packed.reduce((s, p) => s + p.bags, 0);
    setMultiTruckResultNote(
      `${targetMt}T ke hisab se ${packed.length} Truck rows me ${totalBags.toLocaleString()} Bags auto-pack ho gaye — sirf Gaadi No bhar kar Generate All dabayein!`
    );
  };

  useEffect(() => {
    if (!prefillBatchPadRequest || !prefillBatchPadRequest.text.trim()) return;
    setMultiTruckRawText(prefillBatchPadRequest.text);
    setBatchGridRows(convertTextToGridRows(prefillBatchPadRequest.text));
    setMultiTruckPadTab('grid');
    setMultiTruckResultNote(null);
    setShowMultiTruckModal(true);
  }, [prefillBatchPadRequest?.nonce]);

  const effectiveBatchRawText = useMemo(
    () =>
      multiTruckPadTab === 'grid'
        ? convertGridRowsToText(batchGridRows)
        : multiTruckRawText,
    [multiTruckPadTab, batchGridRows, multiTruckRawText]
  );

  const deferredBatchRawText = useDeferredValue(effectiveBatchRawText);

  const parsedMultiTruckLines = useMemo(
    () =>
      showMultiTruckModal
        ? parseMultiTruckBatchText(
            deferredBatchRawText,
            archive,
            defaultQuickFreightMode,
            vehicleDirectory
          )
        : [],
    [showMultiTruckModal, deferredBatchRawText, archive, defaultQuickFreightMode, vehicleDirectory]
  );

  const batchSimulation = useMemo(
    () =>
      showMultiTruckModal && parsedMultiTruckLines.length > 0
        ? simulateMultiTruckBatch({
            lines: parsedMultiTruckLines,
            cleanedData,
            archive,
            shortNameAliases,
            routeFilter,
            planMode,
            posCodeInput: posCode,
            demandDateIso: quickDemandDate || undefined,
            defaultBagWeightKg,
          })
        : null,
    [
      showMultiTruckModal,
      parsedMultiTruckLines,
      cleanedData,
      archive,
      shortNameAliases,
      routeFilter,
      planMode,
      posCode,
      quickDemandDate,
      defaultBagWeightKg,
    ]
  );

  const batchDiagnosticsByLine = useMemo(() => {
    const map = new Map<number, QuickInputTokenDiagnostic[]>();
    if (!showMultiTruckModal || !batchSimulation) return map;
    parsedMultiTruckLines.forEach((ln, idx) => {
      const simRow = batchSimulation.rows[idx];
      if (!simRow || ln.error) return;
      if (simRow.valid && simRow.unmatchedTokens.length === 0) return;
      const expandedParties = shortNameAliases
        ? expandAliasTokensInInput(ln.partiesText, shortNameAliases)
        : ln.partiesText;
      const diags = diagnoseQuickInputTokens({
        rawParties: expandedParties,
        routeFilter: ln.routeFilter || routeFilter || '',
        cleanedData,
        archive,
        planMode,
        posCodeInput: posCode,
      }).filter((d) => d.status !== 'READY');
      if (diags.length > 0) map.set(idx, diags);
    });
    return map;
  }, [
    showMultiTruckModal,
    batchSimulation,
    parsedMultiTruckLines,
    shortNameAliases,
    routeFilter,
    cleanedData,
    archive,
    planMode,
    posCode,
  ]);

  const aliasExpandPreview = useMemo(() => {
    if (!shortNameAliases || !rawParties.trim()) return null;
    return expandedRawParties !== rawParties ? expandedRawParties : null;
  }, [rawParties, expandedRawParties, shortNameAliases]);

  const smallBagMergers = useMemo(() => {
    if (!routeFilter && expandedTypedTokens.length === 0) return [];
    return findSmallBagMergers({
      routeFilter,
      alreadyTypedTokens: expandedTypedSet,
      cleanedData,
      archive,
      maxBagsThreshold: 20,
    }).slice(0, 5);
  }, [routeFilter, expandedTypedTokens.length, expandedTypedSet, cleanedData, archive]);

  const underLoadTopups = useMemo(() => {
    if (quickCapMt <= 0 || livePreview.totalMt <= 0) return [];
    return suggestUnderLoadTopupParties({
      cleanedData,
      archive,
      excludedDrTokens: [
        ...expandedTypedTokens,
        ...queuedDrCodes,
        posCode.trim(),
      ].filter(Boolean),
      capacityMt: quickCapMt,
      currentMt: livePreview.totalMt,
      routeFilter,
      adjacentRoutePairs,
      defaultBagWeightKg,
      agencyRules,
      maxResults: 5,
    });
  }, [
    quickCapMt,
    livePreview.totalMt,
    cleanedData,
    archive,
    expandedTypedTokens,
    queuedDrCodes,
    posCode,
    routeFilter,
    adjacentRoutePairs,
    defaultBagWeightKg,
    agencyRules,
  ]);

  const liveFgQuickSummary = useMemo(() => {
    if (fgStock.length === 0) return null;
    const committedMap = buildCommittedFgBySku(archive, fgDeductionMode, undefined, {
      fgStock,
      fgBaselineAt,
    });
    const physicalByNorm = new Map<string, number>();
    let physicalTotal = 0;
    for (const item of fgStock) {
      const q = Math.max(0, Number(item.stockQty) || 0);
      physicalTotal += q;
      const norm = normalizeSkuKey(item.materialCode);
      if (norm) physicalByNorm.set(norm, (physicalByNorm.get(norm) || 0) + q);
    }
    let committedTotal = 0;
    let liveReadyTotal = 0;
    physicalByNorm.forEach((physQty, norm) => {
      const comm = committedMap.get(norm) || 0;
      committedTotal += comm;
      liveReadyTotal += Math.max(0, physQty - comm);
    });
    return {
      physicalTotal,
      committedTotal,
      liveReadyTotal,
    };
  }, [fgStock, archive, fgDeductionMode, fgBaselineAt]);

  const hasFgStockData = fgStock.length > 0 || (openingFgStock || []).length > 0;

  const liveFgBalances = useMemo(() => {
    if (!hasFgStockData) return [];
    return buildLiveFgBalanceRows({
      cleanedData,
      archive,
      openingFgStock: openingFgStock || fgStock,
      productionReceipts,
      millPipeline,
      fgDeductionMode,
      fgBaselineAt,
      materialSlocs,
    });
  }, [
    hasFgStockData,
    cleanedData,
    archive,
    openingFgStock,
    fgStock,
    productionReceipts,
    millPipeline,
    fgDeductionMode,
    fgBaselineAt,
    materialSlocs,
  ]);

  const variantFgByNorm = useMemo(() => {
    const map = new Map<string, (typeof livePreview.variantBreakdown)[number]>();
    for (const v of livePreview.variantBreakdown || []) {
      const norm = normalizeSkuKey(v.materialCode);
      if (norm && !map.has(norm)) map.set(norm, v);
    }
    return map;
  }, [livePreview.variantBreakdown]);

  const liveFgByNorm = useMemo(() => {
    const map = new Map<string, (typeof liveFgBalances)[number]>();
    for (const row of liveFgBalances) {
      const norm = normalizeSkuKey(row.materialCode);
      if (norm && !map.has(norm)) map.set(norm, row);
    }
    return map;
  }, [liveFgBalances]);

  const getPreviewLineFgInfo = (ln: QuickInputPreviewOrderLine) => {
    if (!hasFgStockData) return null;
    const norm = normalizeSkuKey(ln.materialCode);
    const vb = variantFgByNorm.get(norm);
    const fb = liveFgByNorm.get(norm);
    const readyQty = vb?.fgAvailableForDemand ?? fb?.readyAvailable ?? 0;
    const pipeQty = vb?.pipelineQty ?? fb?.pipelineExpected ?? 0;
    const lineDemandQty = ln.included ? ln.effectiveQty : 0;
    const isLineShort = lineDemandQty > readyQty;
    const isShort = Boolean(vb?.isShort) || isLineShort;
    const shortQty = vb?.isShort
      ? vb.shortageQty
      : isLineShort
      ? lineDemandQty - readyQty
      : 0;
    const pipeCovered =
      isShort &&
      (vb?.isShort
        ? (vb.trueNetDeficitQty ?? vb.shortageQty) === 0
        : readyQty + pipeQty >= lineDemandQty);
    return {
      readyQty,
      pipeQty,
      isShort,
      shortQty,
      pipeCovered,
    };
  };

  const skuInspectorStats = useMemo(() => {
    let editedCount = 0;
    let shortFgCount = 0;
    for (const ln of activeOrderLines) {
      if (!ln.included || ln.effectiveQty !== ln.maxAvailQty) editedCount += 1;
      if (hasFgStockData) {
        const norm = normalizeSkuKey(ln.materialCode);
        const vb = variantFgByNorm.get(norm);
        const fb = liveFgByNorm.get(norm);
        const readyQty = vb?.fgAvailableForDemand ?? fb?.readyAvailable ?? 0;
        const lineDemandQty = ln.included ? ln.effectiveQty : 0;
        if (Boolean(vb?.isShort) || lineDemandQty > readyQty) shortFgCount += 1;
      }
    }
    return { editedCount, shortFgCount };
  }, [activeOrderLines, hasFgStockData, variantFgByNorm, liveFgByNorm]);

  const filteredActiveOrderLines = useMemo(() => {
    const q = skuInspectorSearch.trim().toLowerCase();
    const effectiveFilter =
      skuInspectorFilter === 'SHORT_FG' && !hasFgStockData ? 'ALL' : skuInspectorFilter;
    return activeOrderLines.filter((ln) => {
      if (effectiveFilter === 'MODIFIED') {
        if (ln.included && ln.effectiveQty === ln.maxAvailQty) return false;
      } else if (effectiveFilter === 'SHORT_FG') {
        const norm = normalizeSkuKey(ln.materialCode);
        const vb = variantFgByNorm.get(norm);
        const fb = liveFgByNorm.get(norm);
        const readyQty = vb?.fgAvailableForDemand ?? fb?.readyAvailable ?? 0;
        const lineDemandQty = ln.included ? ln.effectiveQty : 0;
        if (!vb?.isShort && lineDemandQty <= readyQty) return false;
      }
      if (!q) return true;
      const partyNick = getPartyShortLabel(ln.drCode || ln.token, ln.agNo, shortNameAliases) || '';
      const matShort = getMaterialShortLabel(ln.materialCode, shortNameAliases) || '';
      const hay = [
        ln.partyName,
        ln.drCode,
        ln.agNo,
        ln.posCode || '',
        ln.token,
        partyNick,
        ln.productDescription,
        ln.materialCode,
        matShort,
        ln.salesOrder,
        ln.plantCode || '',
      ]
        .join(' ')
        .toLowerCase();
      return hay.includes(q);
    });
  }, [
    activeOrderLines,
    skuInspectorSearch,
    skuInspectorFilter,
    hasFgStockData,
    variantFgByNorm,
    liveFgByNorm,
    shortNameAliases,
  ]);

  const filteredPreviewPartyGroups = useMemo(() => {
    const allowedIds = new Set(filteredActiveOrderLines.map((ln) => ln.lineId));
    return previewPartyGroups
      .map((grp, unfilteredIdx) => ({
        ...grp,
        unfilteredIdx,
        lines: grp.lines.filter((ln) => allowedIds.has(ln.lineId)),
      }))
      .filter((grp) => grp.lines.length > 0);
  }, [previewPartyGroups, filteredActiveOrderLines]);

  const activeSkuGroupKey =
    skuInspectorSelectedGroupKey &&
    previewPartyGroups.some((g) => g.groupKey === skuInspectorSelectedGroupKey)
      ? skuInspectorSelectedGroupKey
      : null;

  const visiblePreviewPartyGroups = useMemo(
    () =>
      activeSkuGroupKey
        ? filteredPreviewPartyGroups.filter((g) => g.groupKey === activeSkuGroupKey)
        : filteredPreviewPartyGroups,
    [filteredPreviewPartyGroups, activeSkuGroupKey]
  );

  const visibleSimpleSkuCount = useMemo(
    () => visiblePreviewPartyGroups.reduce((s, g) => s + g.lines.length, 0),
    [visiblePreviewPartyGroups]
  );

  const visibleSimpleSummary = useMemo(() => {
    let bags = 0;
    let kg = 0;
    for (const grp of visiblePreviewPartyGroups) {
      for (const ln of grp.lines) {
        if (ln.included && ln.effectiveQty > 0) {
          bags += ln.effectiveQty;
          kg += ln.effectiveQty * (ln.unitWeightKg || defaultBagWeightKg || 50);
        }
      }
    }
    return { bags, mt: Math.round((kg / 1000) * 100) / 100 };
  }, [visiblePreviewPartyGroups, defaultBagWeightKg]);

  const skuMatrixRows = useMemo(() => {
    type CellBucket = {
      lines: QuickInputPreviewOrderLine[];
      effectiveQty: number;
      maxAvailQty: number;
    };
    const rowMap = new Map<
      string,
      {
        skuKey: string;
        materialCode: string;
        productDescription: string;
        totalEffectiveQty: number;
        totalMaxAvailQty: number;
        sampleLine: QuickInputPreviewOrderLine;
        byGroup: Map<string, CellBucket>;
      }
    >();
    for (const grp of visiblePreviewPartyGroups) {
      for (const ln of grp.lines) {
        const skuKey =
          normalizeSkuKey(ln.materialCode) ||
          ln.productDescription.trim().toUpperCase() ||
          ln.lineId;
        let row = rowMap.get(skuKey);
        if (!row) {
          row = {
            skuKey,
            materialCode: ln.materialCode,
            productDescription: ln.productDescription,
            totalEffectiveQty: 0,
            totalMaxAvailQty: 0,
            sampleLine: ln,
            byGroup: new Map(),
          };
          rowMap.set(skuKey, row);
        }
        const eff = ln.included ? ln.effectiveQty : 0;
        row.totalEffectiveQty += eff;
        row.totalMaxAvailQty += ln.maxAvailQty;
        let cell = row.byGroup.get(grp.groupKey);
        if (!cell) {
          cell = { lines: [], effectiveQty: 0, maxAvailQty: 0 };
          row.byGroup.set(grp.groupKey, cell);
        }
        cell.lines.push(ln);
        cell.effectiveQty += eff;
        cell.maxAvailQty += ln.maxAvailQty;
      }
    }
    return Array.from(rowMap.values());
  }, [visiblePreviewPartyGroups]);

  const agencyShortVariantBreakdown = useMemo(() => {
    type AgencyShortRow = {
      id: string;
      groupKey: string;
      seqIdx: number;
      code: string;
      partyName: string;
      partyNick: string | null;
      skuKey: string;
      materialCode: string;
      productDescription: string;
      matShort: string | null;
      needQty: number;
      coveredFg: number;
      shortQty: number;
      pipeCovered: number;
      netDeficit: number;
      readyTotal: number;
      lines: QuickInputPreviewOrderLine[];
    };
    type AgencyShortRollup = {
      groupKey: string;
      seqIdx: number;
      code: string;
      partyName: string;
      partyNick: string | null;
      shortVariantCount: number;
      totalNeedBags: number;
      totalCoveredBags: number;
      totalShortBags: number;
      totalNetDeficit: number;
    };

    if (!hasFgStockData || previewPartyGroups.length === 0) {
      return {
        rows: [] as AgencyShortRow[],
        agencyRollups: [] as AgencyShortRollup[],
        totalShortBags: 0,
        totalNetDeficitBags: 0,
        affectedAgencyCount: 0,
      };
    }

    const remReadyBySku = new Map<string, number>();
    const remPipeBySku = new Map<string, number>();
    const totalReadyBySku = new Map<string, number>();

    const rows: AgencyShortRow[] = [];
    const rollupMap = new Map<string, AgencyShortRollup>();

    for (const grp of previewPartyGroups) {
      const code = grp.posCode
        ? grp.posCode
        : grp.drCode || (grp.agNo ? `AG${grp.agNo}` : grp.token);
      const partyNick = getPartyShortLabel(
        grp.drCode || grp.token,
        grp.agNo,
        shortNameAliases
      );

      const bySku = new Map<
        string,
        {
          skuKey: string;
          materialCode: string;
          productDescription: string;
          needQty: number;
          lines: QuickInputPreviewOrderLine[];
        }
      >();

      for (const ln of grp.lines) {
        if (!ln.included || ln.effectiveQty <= 0) continue;
        const skuKey =
          normalizeSkuKey(ln.materialCode) ||
          ln.productDescription.trim().toUpperCase() ||
          ln.lineId;
        let bucket = bySku.get(skuKey);
        if (!bucket) {
          bucket = {
            skuKey,
            materialCode: ln.materialCode,
            productDescription: ln.productDescription,
            needQty: 0,
            lines: [],
          };
          bySku.set(skuKey, bucket);
        }
        bucket.needQty += ln.effectiveQty;
        bucket.lines.push(ln);
      }

      for (const bucket of bySku.values()) {
        if (!remReadyBySku.has(bucket.skuKey)) {
          const vb = variantFgByNorm.get(bucket.skuKey);
          const fb = liveFgByNorm.get(bucket.skuKey);
          const readyStart = Math.max(
            0,
            vb?.fgAvailableForDemand ?? fb?.readyAvailable ?? 0
          );
          const pipeStart = Math.max(
            0,
            vb?.pipelineQty ?? fb?.pipelineExpected ?? 0
          );
          remReadyBySku.set(bucket.skuKey, readyStart);
          remPipeBySku.set(bucket.skuKey, pipeStart);
          totalReadyBySku.set(bucket.skuKey, readyStart);
        }

        const availReady = remReadyBySku.get(bucket.skuKey) ?? 0;
        const coveredFg = Math.min(availReady, bucket.needQty);
        remReadyBySku.set(bucket.skuKey, Math.max(0, availReady - coveredFg));
        const shortQty = Math.max(0, bucket.needQty - coveredFg);

        if (shortQty > 0) {
          const availPipe = remPipeBySku.get(bucket.skuKey) ?? 0;
          const pipeCovered = Math.min(availPipe, shortQty);
          remPipeBySku.set(bucket.skuKey, Math.max(0, availPipe - pipeCovered));
          const netDeficit = Math.max(0, shortQty - pipeCovered);

          rows.push({
            id: `${grp.groupKey}::${bucket.skuKey}`,
            groupKey: grp.groupKey,
            seqIdx: grp.seqIdx,
            code,
            partyName: grp.partyName,
            partyNick,
            skuKey: bucket.skuKey,
            materialCode: bucket.materialCode,
            productDescription: bucket.productDescription,
            matShort: getMaterialShortLabel(bucket.materialCode, shortNameAliases),
            needQty: bucket.needQty,
            coveredFg,
            shortQty,
            pipeCovered,
            netDeficit,
            readyTotal: totalReadyBySku.get(bucket.skuKey) ?? 0,
            lines: bucket.lines,
          });

          let rollup = rollupMap.get(grp.groupKey);
          if (!rollup) {
            rollup = {
              groupKey: grp.groupKey,
              seqIdx: grp.seqIdx,
              code,
              partyName: grp.partyName,
              partyNick,
              shortVariantCount: 0,
              totalNeedBags: 0,
              totalCoveredBags: 0,
              totalShortBags: 0,
              totalNetDeficit: 0,
            };
            rollupMap.set(grp.groupKey, rollup);
          }
          rollup.shortVariantCount += 1;
          rollup.totalNeedBags += bucket.needQty;
          rollup.totalCoveredBags += coveredFg;
          rollup.totalShortBags += shortQty;
          rollup.totalNetDeficit += netDeficit;
        }
      }
    }

    const agencyRollups = Array.from(rollupMap.values());
    const totalShortBags = rows.reduce((s, r) => s + r.shortQty, 0);
    const totalNetDeficitBags = rows.reduce((s, r) => s + r.netDeficit, 0);

    return {
      rows,
      agencyRollups,
      totalShortBags,
      totalNetDeficitBags,
      affectedAgencyCount: agencyRollups.length,
    };
  }, [
    hasFgStockData,
    previewPartyGroups,
    variantFgByNorm,
    liveFgByNorm,
    shortNameAliases,
  ]);

  const knownVehicles = useMemo(
    () => buildKnownVehicleSuggestions(vehicleDirectory, archive),
    [vehicleDirectory, archive]
  );

  const liveVehicleSuggestions = useMemo(
    () =>
      vehicleNo.trim()
        ? filterVehicleSuggestions(knownVehicles, vehicleNo, 6)
        : knownVehicles.slice(0, 8),
    [knownVehicles, vehicleNo]
  );

  const knownParties = useMemo(
    () => buildKnownPartySuggestions(cleanedData, archive, partyRouteMaster),
    [cleanedData, archive, partyRouteMaster]
  );

  const tailPartyQuery = useMemo(() => {
    const m = rawParties.match(/([^\s,;]+)$/);
    return m ? m[1] : '';
  }, [rawParties]);

  const livePartySuggestions = useMemo(() => {
    if (!tailPartyQuery.trim()) return [];
    return filterPartySuggestions(knownParties, tailPartyQuery, 6, shortNameAliases);
  }, [knownParties, tailPartyQuery, shortNameAliases]);

  const metrics = useMemo(() => {
    const totalSapOpen = cleanedData.reduce((s, r) => s + (Number(r.openQuantity) || 0), 0);
    const totalUnplannedAvail = unplannedAgencies.reduce((s, a) => s + a.availQty, 0);

    const resolveRecDate = (r: ArchiveRecord): string => {
      const dtIso = normalizeDateIso(r.dateTime);
      if (dtIso) return dtIso;
      const m = (r.demandId || '').match(/(\d{4})(\d{2})(\d{2})/);
      if (m) return `${m[1]}-${m[2]}-${m[3]}`;
      return todayIso;
    };

    let selectedDateArchivedQty = 0;
    const selectedDateDemandsSet = new Set<string>();
    const selectedDateVehiclesSet = new Set<string>();
    let todayArchivedQty = 0;
    const todayDemandsSet = new Set<string>();
    let otherDatesArchivedQty = 0;
    const otherDatesDemandsSet = new Set<string>();

    let totalArchivedQty = 0;
    const allDemandsSet = new Set<string>();
    const allVehiclesSet = new Set<string>();

    for (const r of archive) {
      const q = Number(r.qty) || 0;
      const dIso = resolveRecDate(r);
      totalArchivedQty += q;
      allDemandsSet.add(r.demandId);
      if (r.vehicleNo) allVehiclesSet.add(r.vehicleNo);

      if (dIso === todayIso) {
        todayArchivedQty += q;
        todayDemandsSet.add(r.demandId);
      }
      if (dIso === activePlanDateIso) {
        selectedDateArchivedQty += q;
        selectedDateDemandsSet.add(r.demandId);
        if (r.vehicleNo) selectedDateVehiclesSet.add(r.vehicleNo);
      } else {
        otherDatesArchivedQty += q;
        otherDatesDemandsSet.add(r.demandId);
      }
    }

    return {
      totalSapOpen,
      totalArchivedQty,
      uniqueDemands: allDemandsSet.size,
      uniqueVehicles: allVehiclesSet.size,
      totalUnplannedAvail,
      selectedDateArchivedQty,
      selectedDateDemands: selectedDateDemandsSet.size,
      selectedDateVehicles: selectedDateVehiclesSet.size,
      todayArchivedQty,
      todayDemands: todayDemandsSet.size,
      otherDatesArchivedQty,
      otherDatesDemands: otherDatesDemandsSet.size,
    };
  }, [cleanedData, archive, unplannedAgencies, todayIso, activePlanDateIso]);

  const handleAppendToken = (token: string) => {
    const trimmed = rawParties.trim();
    const next = trimmed ? `${trimmed} ${token}` : token;
    onChangeRawParties(next);
  };

  const syncFreightFromDirectory = (hit?: VehicleDirectoryEntry) => {
    if (hit && hit.freightRate > 0) {
      onChangeQuickFreightMode(hit.freightMode || defaultQuickFreightMode);
      onChangeQuickFreightRate(String(hit.freightRate));
    }
  };

  const applyFullVehicle = (
    veh: string,
    capMt?: number,
    maxBags?: number,
    lastRoute?: string
  ) => {
    const upperVeh = veh.trim().toUpperCase().replace(/\s+/g, '');
    onChangeVehicleNo(upperVeh);
    const hit = vehicleDirectory.find(
      (v) => v.vehicleNo.trim().toUpperCase().replace(/\s+/g, '') === upperVeh
    );
    const resolvedCap = capMt && capMt > 0 ? capMt : hit?.defaultCapacityMt || 0;
    const resolvedBags = maxBags && maxBags > 0 ? maxBags : hit?.maxBags || 0;
    if (resolvedCap > 0) setQuickCapMt(resolvedCap);
    if (resolvedBags > 0) setQuickMaxBags(resolvedBags);
    syncFreightFromDirectory(hit);
    if (!routeFilter.trim() && lastRoute) onChangeRouteFilter(lastRoute);
  };

  const suffixVehicleMatch = useMemo(() => {
    const q = vehicleNo.trim().toUpperCase().replace(/\s+/g, '');
    if (q.length < 3) return null;
    const exact = knownVehicles.find(
      (v) => v.vehicleNo.trim().toUpperCase().replace(/\s+/g, '') === q
    );
    if (exact) return null;
    const suffixHits = knownVehicles.filter((v) =>
      v.vehicleNo.trim().toUpperCase().replace(/\s+/g, '').endsWith(q)
    );
    if (suffixHits.length === 1) return suffixHits[0];
    if (liveVehicleSuggestions.length === 1) return liveVehicleSuggestions[0];
    return suffixHits[0] || null;
  }, [vehicleNo, knownVehicles, liveVehicleSuggestions]);

  const routeDefaultVehicle = useMemo(() => {
    if (!partyRouteMaster.length && !knownVehicles.length) return '';
    const normVeh = vehicleNo.trim().toUpperCase();
    for (const m of partyRouteMaster) {
      const veh = (m.defaultVehicleNo || '').trim().toUpperCase();
      if (!veh) continue;
      const dr = (m.drCode || '').trim().toUpperCase();
      const ag = (m.agNo || '').trim().toUpperCase();
      const pos = (m.posCode || '').trim().toUpperCase();
      if ((dr && expandedTypedSet.has(dr)) || (ag && expandedTypedSet.has(ag)) || (pos && expandedTypedSet.has(pos))) {
        return veh === normVeh ? '' : veh;
      }
    }
    if (routeFilter.trim()) {
      const counts = new Map<string, number>();
      for (const m of partyRouteMaster) {
        const veh = (m.defaultVehicleNo || '').trim().toUpperCase();
        if (!veh || !routeMatches(m.route, routeFilter)) continue;
        counts.set(veh, (counts.get(veh) || 0) + 1);
      }
      const topMaster = Array.from(counts.entries()).sort((a, b) => b[1] - a[1])[0]?.[0];
      if (topMaster) return topMaster === normVeh ? '' : topMaster;
      const topArchiveVeh = knownVehicles.find((kv) => routeMatches(kv.lastRoute, routeFilter));
      if (topArchiveVeh) return topArchiveVeh.vehicleNo === normVeh ? '' : topArchiveVeh.vehicleNo;
    }
    return '';
  }, [partyRouteMaster, knownVehicles, expandedTypedSet, routeFilter, vehicleNo]);

  const lastTripMatch = useMemo(() => {
    const cleanVeh = (vehicleNo || '').trim().toUpperCase().replace(/\s+/g, '');
    if (cleanVeh.length < 4 || archive.length === 0) return null;
    return findLastTripForVehicle({
      vehicleNo: cleanVeh,
      archive,
      cleanedData,
      defaultBagWeightKg,
    });
  }, [vehicleNo, archive, cleanedData, defaultBagWeightKg]);

  const handleRepeatLastTrip = () => {
    if (!lastTripMatch || lastTripMatch.matchingTokens.length === 0) return;
    if (!routeFilter.trim() && lastTripMatch.lastRoute) {
      onChangeRouteFilter(lastTripMatch.lastRoute);
    }
    const existingTokens = tokenizeInSequence(rawParties);
    const existingSet = new Set(existingTokens.map((t) => t.toUpperCase()));
    const freshToAdd = lastTripMatch.matchingTokens.filter(
      (t) => !existingSet.has(t.toUpperCase())
    );
    if (freshToAdd.length > 0) {
      const base = rawParties.trim();
      onChangeRawParties(base ? `${base} ${freshToAdd.join(' ')}` : freshToAdd.join(' '));
    }
    playSoundFx('scanner_beep');
    requestAnimationFrame(() => {
      partiesInputRef.current?.focus();
    });
  };

  const togglePartyOrder = (token: string) => {
    const clean = token.trim();
    if (!clean) return;
    setSelectedPartyOrder((prev) =>
      prev.some((t) => t.toUpperCase() === clean.toUpperCase())
        ? prev.filter((t) => t.toUpperCase() !== clean.toUpperCase())
        : [...prev, clean]
    );
  };

  const handleAddSelectedPartiesInOrder = () => {
    if (selectedPartyOrder.length === 0) return;
    const trimmed = rawParties.trim();
    const joined = selectedPartyOrder.join(' ');
    onChangeRawParties(trimmed ? `${trimmed} ${joined}` : joined);
    setSelectedPartyOrder([]);
  };

  const applyExpressLineValue = (rawVal: string) => {
    setExpressLineInput(rawVal);
    const trimmed = rawVal.trim();
    if (!trimmed) {
      onChangeVehicleNo('');
      onChangeRawParties('');
      return;
    }
    const m = trimmed.match(/^([^\s,;:=]+)(?:[\s,;:=]+(.*))?$/);
    const head = (m?.[1] || '').toUpperCase().replace(/\s+/g, '');
    const rest = (m?.[2] || '').trim();

    if (head === 'H' || head === 'HOLD') {
      onChangeVehicleNo('HOLD');
    } else if (/^\d{4}$/.test(head)) {
      const hit = knownVehicles.find((kv) => kv.vehicleNo.toUpperCase().endsWith(head));
      if (hit) {
        applyFullVehicle(hit.vehicleNo, hit.defaultCapacityMt, hit.maxBags, hit.lastRoute);
      } else {
        onChangeVehicleNo(head);
      }
    } else {
      const exactHit = knownVehicles.find((kv) => kv.vehicleNo.toUpperCase() === head);
      if (exactHit) {
        applyFullVehicle(
          exactHit.vehicleNo,
          exactHit.defaultCapacityMt,
          exactHit.maxBags,
          exactHit.lastRoute
        );
      } else {
        onChangeVehicleNo(head);
      }
    }

    onChangeRawParties(rest);
  };

  useEffect(() => {
    if (!vehicleNo.trim() && !rawParties.trim()) {
      setExpressLineInput('');
      if (expressCreatedSourceRef.current) {
        expressCreatedSourceRef.current = false;
        const t = setTimeout(() => {
          expressLineInputRef.current?.focus();
        }, 30);
        return () => clearTimeout(t);
      }
    }
  }, [vehicleNo, rawParties]);

  const handleToggleVoice = (target: 'vehicle' | 'rate' | 'parties' | 'express') => {
    if (voiceField === target) {
      try {
        voiceRecRef.current?.stop();
      } catch {
        // ignore stop error
      }
      setVoiceField(null);
      return;
    }
    if (voiceRecRef.current) {
      try {
        voiceRecRef.current.stop();
      } catch {
        // ignore
      }
    }
    const win = window as unknown as {
      SpeechRecognition?: SpeechRecognitionCtorLike;
      webkitSpeechRecognition?: SpeechRecognitionCtorLike;
    };
    const Ctor = win.SpeechRecognition || win.webkitSpeechRecognition;
    if (!Ctor) return;
    try {
      const rec = new Ctor();
      rec.lang = 'en-IN';
      rec.interimResults = false;
      rec.maxAlternatives = 1;
      rec.onresult = (ev) => {
        const transcript = ev.results?.[0]?.[0]?.transcript?.trim() || '';
        if (!transcript) return;
        if (target === 'express') {
          const normalized = transcript
            .toUpperCase()
            .replace(/\b(?:GAADI|TRUCK|NUMBER|NO|AGENCY|AG)\s+/g, '')
            .replace(/\bDR\s+/g, 'DR')
            .replace(/\bPOS\s+/g, 'POS')
            .replace(/[,;]+/g, ' ')
            .trim();
          if (!normalized) return;
          applyExpressLineValue(normalized);
          playSoundFx('scanner_beep');
          requestAnimationFrame(() => expressLineInputRef.current?.focus());
          return;
        }
        if (target === 'vehicle') {
          const cleaned = transcript.toUpperCase().replace(/[^A-Z0-9]/g, '');
          if (!cleaned) return;
          const suffixHit = knownVehicles.find((v) => v.vehicleNo.toUpperCase().endsWith(cleaned));
          if (suffixHit) {
            applyFullVehicle(
              suffixHit.vehicleNo,
              suffixHit.defaultCapacityMt,
              suffixHit.maxBags,
              suffixHit.lastRoute
            );
          } else {
            onChangeVehicleNo(cleaned);
          }
          playSoundFx('scanner_beep');
        } else if (target === 'rate') {
          const up = transcript.toUpperCase();
          const numMatch = up.match(/(\d+(?:\.\d+)?)/);
          if (numMatch?.[1]) {
            onChangeQuickFreightRate(numMatch[1]);
          }
          if (/\b(BAG|BORI|BAGS)\b/.test(up)) onChangeQuickFreightMode('PER_BAG');
          else if (/\b(MT|TON|TONNE)\b/.test(up)) onChangeQuickFreightMode('PER_MT');
          else if (/\b(FIX|FIXED|LUMP)\b/.test(up)) onChangeQuickFreightMode('FIXED');
          playSoundFx('scanner_beep');
        } else {
          const normalized = transcript
            .toUpperCase()
            .replace(/\b(?:AGENCY|AG)\s+/g, '')
            .replace(/\bDR\s+/g, 'DR')
            .replace(/\bPOS\s+/g, 'POS')
            .replace(/[,;]+/g, ' ')
            .trim();
          if (!normalized) return;
          const trimmed = rawParties.trim();
          onChangeRawParties(trimmed ? `${trimmed} ${normalized}` : normalized);
          playSoundFx('scanner_beep');
        }
      };
      rec.onerror = () => setVoiceField(null);
      rec.onend = () => setVoiceField(null);
      voiceRecRef.current = rec;
      setVoiceField(target);
      rec.start();
    } catch {
      setVoiceField(null);
    }
  };

  useEffect(() => {
    return () => {
      try {
        voiceRecRef.current?.stop();
      } catch {
        // ignore cleanup
      }
    };
  }, []);

  const unplannedAgeCounts = useMemo(() => {
    let fresh = 0;
    let aging = 0;
    let urgent = 0;
    for (const ag of unplannedAgencies) {
      if (ag.oldestAgeDays === null) continue;
      if (ag.oldestAgeDays <= 1) fresh += 1;
      else if (ag.oldestAgeDays <= 3) aging += 1;
      else urgent += 1;
    }
    return { fresh, aging, urgent };
  }, [unplannedAgencies]);

  const visibleUnplannedAgencies = useMemo(() => {
    const q = deferredPartySearch.trim().toLowerCase();
    return unplannedAgencies.filter((ag) => {
      if (ageFilter !== 'ALL') {
        if (ag.oldestAgeDays === null) return false;
        if (ageFilter === 'FRESH' && ag.oldestAgeDays > 1) return false;
        if (ageFilter === 'AGING' && (ag.oldestAgeDays < 2 || ag.oldestAgeDays > 3)) return false;
        if (ageFilter === 'URGENT' && ag.oldestAgeDays < 4) return false;
      }
      if (!q) return true;
      const nick = getPartyShortLabel(ag.drCode || ag.token, ag.agNo, shortNameAliases).toLowerCase();
      return (
        ag.token.toLowerCase().includes(q) ||
        ag.agNo.toLowerCase().includes(q) ||
        ag.drCode.toLowerCase().includes(q) ||
        ag.posCode.toLowerCase().includes(q) ||
        ag.partyName.toLowerCase().includes(q) ||
        ag.route.toLowerCase().includes(q) ||
        (nick && nick.includes(q))
      );
    });
  }, [unplannedAgencies, ageFilter, deferredPartySearch, shortNameAliases]);

  const searchEmptyDiagnostic = useMemo<QuickInputTokenDiagnostic | null>(() => {
    const q = deferredPartySearch.trim();
    if (!q || visibleUnplannedAgencies.length > 0) return null;
    const expandedQ = shortNameAliases ? expandAliasTokensInInput(q, shortNameAliases) : q;
    return lookupSearchTermStatusInPending({
      searchTerm: expandedQ,
      cleanedData,
      archive,
      routeFilter,
      planMode,
    });
  }, [
    deferredPartySearch,
    visibleUnplannedAgencies.length,
    shortNameAliases,
    cleanedData,
    archive,
    routeFilter,
    planMode,
  ]);

  const remainingToQueue = useMemo(() => {
    const tokens: string[] = [];
    const seen = new Set<string>(expandedTypedSet);
    for (const ag of visibleUnplannedAgencies) {
      const upperToken = ag.token.toUpperCase();
      const upperDr = ag.drCode.toUpperCase();
      const upperPos = ag.posCode.toUpperCase();
      if (
        !seen.has(upperToken) &&
        !seen.has(upperDr) &&
        (!upperPos || !seen.has(upperPos))
      ) {
        seen.add(upperToken);
        tokens.push(ag.token);
      }
    }
    return tokens;
  }, [visibleUnplannedAgencies, expandedTypedSet]);

  const handleQueueAllUnplanned = () => {
    if (remainingToQueue.length === 0) return;
    const trimmed = rawParties.trim();
    const joined = remainingToQueue.join(' ');
    onChangeRawParties(trimmed ? `${trimmed} ${joined}` : joined);
  };

  const effectiveAutoFillCapMt = quickCapMt > 0 ? quickCapMt : 16;
  const remainingAutoFillBudgetMt = useMemo(
    () =>
      Math.max(0, Number((effectiveAutoFillCapMt - (livePreview.totalMt || 0)).toFixed(2))),
    [effectiveAutoFillCapMt, livePreview.totalMt]
  );

  const fifoAutoFill = useMemo(() => {
    if (remainingAutoFillBudgetMt <= 0.1) {
      return { tokens: [], totalAddedMt: 0 };
    }
    const candidates = visibleUnplannedAgencies.map((ag) => {
      const rule = agencyRules[ag.drCode.toUpperCase()];
      const cr =
        creditAlertMap.get(ag.drCode.toUpperCase()) ||
        creditAlertMap.get(ag.token.toUpperCase());
      const isHardCreditBlock = Boolean(
        cr?.creditBlock && !cr.creditBlock.toLowerCase().startsWith('overdue')
      );
      return {
        token: ag.token,
        drCode: ag.drCode,
        posCode: ag.posCode,
        availMt: ag.availMt,
        isBlocked: rule?.status === 'HOLD' || isHardCreditBlock,
      };
    });
    return pickFifoPartiesForCapacity({
      candidates,
      targetMt: remainingAutoFillBudgetMt,
      alreadyQueuedTokens: typedSet,
    });
  }, [
    visibleUnplannedAgencies,
    agencyRules,
    creditAlertMap,
    remainingAutoFillBudgetMt,
    typedSet,
  ]);

  const handleAutoFillTruckFifo = () => {
    if (fifoAutoFill.tokens.length === 0) return;
    const trimmed = rawParties.trim();
    const joined = fifoAutoFill.tokens.join(' ');
    onChangeRawParties(trimmed ? `${trimmed} ${joined}` : joined);
    playSoundFx('scanner_beep');
    partiesInputRef.current?.focus();
  };

  const queueAllRef = useRef(handleQueueAllUnplanned);
  queueAllRef.current = handleQueueAllUnplanned;

  useEffect(() => {
    const onQuickAction = (e: Event) => {
      const act = (e as CustomEvent<{ action?: string }>).detail?.action;
      if (act === 'queue-all-unplanned') {
        queueAllRef.current();
      } else if (act === 'focus-express') {
        expressLineInputRef.current?.focus();
        expressLineInputRef.current?.select();
      } else if (act === 'focus-vehicle') {
        vehicleInputRef.current?.focus();
        vehicleInputRef.current?.select();
      } else if (act === 'focus-rate') {
        freightRateInputRef.current?.focus();
        freightRateInputRef.current?.select();
      } else if (act === 'focus-contact') {
        driverContactInputRef.current?.focus();
        driverContactInputRef.current?.select();
      } else if (act === 'focus-parties') {
        partiesInputRef.current?.focus();
      }
    };
    window.addEventListener('gd-quickinput-action', onQuickAction);
    return () => window.removeEventListener('gd-quickinput-action', onQuickAction);
  }, []);

  const commandActions: Array<{
    num: string;
    label: string;
    desc: string;
    shortcut: string;
    icon: React.ComponentType<{ className?: string }>;
    onClick: () => void;
    highlight?: boolean;
    disabled?: boolean;
  }> = [
    {
      num: '2',
      label: 'Save Edited Demand',
      desc: hasUnsavedEdits
        ? 'Unsaved edits ready in Demand View'
        : 'Persist Demand View changes into Archive',
      shortcut: 'Alt+S',
      icon: Save,
      onClick: onSaveEditedDemand,
      highlight: hasUnsavedEdits,
      disabled: !currentMatrix || currentMatrix.isMultiDemand,
    },
    {
      num: '3',
      label: 'Preview Saved Demand',
      desc: 'Search by Colour Code, Gaadi No, ID or ALL',
      shortcut: 'Alt+P',
      icon: FolderSearch,
      onClick: onOpenPreviewModal,
      disabled: archive.length === 0,
    },
    {
      num: '4',
      label: 'SAP Punch List',
      desc: 'Generate row-wise OBD_Punch_Sheet',
      shortcut: 'Alt+L',
      icon: ClipboardList,
      onClick: onExportSapPunch,
      disabled: !currentMatrix,
    },
    {
      num: '5',
      label: 'Backup Archive',
      desc: 'Save snapshot & download .xlsx backup',
      shortcut: 'Alt+B',
      icon: DatabaseBackup,
      onClick: onOpenBackupModal,
    },
    {
      num: '6',
      label: 'Deduct Archived Qty',
      desc: 'Subtract planned qty from Cleaned Data',
      shortcut: 'Alt+D',
      icon: MinusCircle,
      onClick: onDeductArchived,
      disabled: archive.length === 0 || cleanedData.length === 0,
    },
    {
      num: '7',
      label: 'Delete Demand & Sync',
      desc: 'Remove wrong Demand ID & rebuild sheets',
      shortcut: 'Alt+⌫',
      icon: Trash2,
      onClick: onOpenDeleteModal,
      disabled: archive.length === 0,
    },
    {
      num: '8',
      label: 'Daily Summary & Clear',
      desc: 'Vehicle-wise totals & optional input reset',
      shortcut: 'Alt+Y',
      icon: Truck,
      onClick: onOpenDailySummary,
      disabled: archive.length === 0,
    },
    {
      num: '9',
      label: 'Mark SAP OBD / Punched',
      desc: 'Record OBD / Billing No for a Demand ID',
      shortcut: 'Alt+O',
      icon: CheckCircle2,
      onClick: onOpenMarkObdModal,
      disabled: archive.length === 0,
    },
    {
      num: '10',
      label: 'Remaining Balance',
      desc: 'Compare SAP Open Qty vs Planned Qty',
      shortcut: 'Alt+R',
      icon: Scale,
      onClick: onOpenRemainingBalance,
      disabled: cleanedData.length === 0,
    },
    {
      num: '11',
      label: 'Import Pending File',
      desc: 'Load new .xlsx / .xls / .csv order export',
      shortcut: 'Alt+I',
      icon: Upload,
      onClick: onTriggerImportFile,
    },
    {
      num: '12',
      label: 'Apply All & Sync Everything',
      desc: 'Normalize IDs, unique Colour Codes & views',
      shortcut: 'Alt+A',
      icon: RefreshCw,
      onClick: onApplyAllAndSync,
    },
    {
      num: '19',
      label: 'Manual / POS / Open Market Entry',
      desc: 'Add missing agency, POS or open market lines manually',
      shortcut: 'Alt+M',
      icon: FilePlus2,
      onClick: () => onOpenManualDemand(),
    },
    ...(onOpenRoutePlanner
      ? [
          {
            num: '20',
            label: 'Route-Wise Plan & FG Stock',
            desc: 'Separate sheet per route based on Current FG Stock',
            shortcut: 'Alt+U',
            icon: RouteIcon,
            onClick: onOpenRoutePlanner,
          },
        ]
      : []),
    {
      num: '21',
      label: 'Manual Demand Excel (FG500014)',
      desc: 'Upload Route Excel (no DR/Party safe + FG500014 auto-map)',
      shortcut: 'Alt+X',
      icon: FileSpreadsheet,
      onClick: onOpenManualExcelUpload,
    },
    ...(onManualCleanSalesOrders
      ? [
          {
            num: '22',
            label: 'Sale Order Clean',
            desc: 'Remove 0-qty/junk rows, partial SO duplicates & fix routes/dates',
            shortcut: 'Clean',
            icon: Sparkles,
            onClick: onManualCleanSalesOrders,
            disabled: cleanedData.length === 0,
          },
        ]
      : []),
  ];

  const dispatchOperationsPanel = excelMode ? (
    <section className="bg-white border border-[#bfbfbf] flex flex-col overflow-hidden">
      <div className="gd-xl-section-bar flex items-center justify-between gap-2">
        <div className="min-w-0">
          <h2 className="text-xs font-bold tracking-wide uppercase flex items-center gap-1.5">
            <Archive className="w-3.5 h-3.5 shrink-0" />
            <span>Dispatch Operations — Macro &amp; Sheet Commands</span>
          </h2>
        </div>
        <button
          type="button"
          onClick={() => setDispatchOpsCollapsed((v) => !v)}
          className="px-2 py-0.5 text-[10.5px] font-semibold bg-white/15 hover:bg-white/25 text-white border border-white/30 rounded-[2px] shrink-0"
        >
          {dispatchOpsCollapsed ? `Show (${commandActions.length})` : 'Collapse'}
        </button>
      </div>

      {!dispatchOpsCollapsed && (
        <div className="overflow-x-auto bg-white">
          <table className="w-full border-collapse gd-qi-excel-table text-xs">
            <thead>
              <tr>
                <th className="gd-xl-colhdr w-7"></th>
                <th className="gd-xl-colhdr w-9">A · #</th>
                <th className="gd-xl-colhdr text-left">B · Sheet Function / Macro</th>
                <th className="gd-xl-colhdr text-left hidden sm:table-cell">C · Description</th>
                <th className="gd-xl-colhdr w-20 text-center">D · Key</th>
              </tr>
            </thead>
            <tbody>
              {commandActions.map((cmd, idx) => {
                const Icon = cmd.icon;
                return (
                  <tr
                    key={cmd.num}
                    onClick={() => {
                      if (!cmd.disabled) cmd.onClick();
                    }}
                    title={`Shortcut: ${cmd.shortcut}`}
                    className={
                      cmd.disabled
                        ? 'opacity-45 cursor-not-allowed bg-slate-50/70'
                        : cmd.highlight
                        ? 'cursor-pointer bg-emerald-50 hover:bg-[#d9eadf] text-[#145331]'
                        : 'cursor-pointer hover:bg-[#eaf4ee] text-slate-900'
                    }
                  >
                    <td className="gd-xl-rowhdr font-mono-num">{idx + 1}</td>
                    <td className="font-mono-num font-bold text-center text-slate-600">
                      {cmd.num}
                    </td>
                    <td>
                      <button
                        type="button"
                        disabled={cmd.disabled}
                        onClick={(e) => {
                          e.stopPropagation();
                          cmd.onClick();
                        }}
                        className="w-full text-left inline-flex items-center gap-1.5 font-semibold text-[11.5px] leading-tight disabled:cursor-not-allowed"
                      >
                        <Icon
                          className={`w-3.5 h-3.5 shrink-0 ${
                            cmd.highlight ? 'text-[#217346]' : 'text-slate-600'
                          }`}
                        />
                        <span className="truncate">{cmd.label}</span>
                      </button>
                    </td>
                    <td className="hidden sm:table-cell text-[11px] text-slate-600">
                      {cmd.desc}
                    </td>
                    <td className="text-center">
                      <kbd className="px-1.5 py-0.2 text-[10px] font-mono-num font-bold text-[#145331] bg-[#f3f2f1] border border-[#bfbfbf] rounded-[1px]">
                        {cmd.shortcut}
                      </kbd>
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      )}
    </section>
  ) : (
    <section className="gd-form-card bg-white border border-slate-200 rounded-lg p-5 flex flex-col">
      <div className="border-b border-slate-100 pb-2.5 mb-2.5 flex items-center justify-between gap-2">
        <div>
          <h2 className="text-base font-semibold text-slate-900">Dispatch Operations</h2>
          <p className="text-xs text-slate-500 mt-0.5">
            All dispatch commands synced across every sheet
          </p>
        </div>
        <div className="flex items-center gap-2">
          <button
            type="button"
            onClick={() => setDispatchOpsCollapsed((v) => !v)}
            className="gd-chip-btn px-2 py-0.5 text-[11px] font-medium text-slate-600 border border-slate-300 rounded hover:bg-slate-50"
          >
            {dispatchOpsCollapsed ? `Show (${commandActions.length})` : 'Compact'}
          </button>
          <Archive className="w-4 h-4 text-slate-400" />
        </div>
      </div>

      {!dispatchOpsCollapsed && (
        <div className="divide-y divide-slate-100 flex-1">
          {commandActions.map((cmd) => {
            const Icon = cmd.icon;
            return (
              <button
                key={cmd.num}
                type="button"
                disabled={cmd.disabled}
                onClick={cmd.onClick}
                title={`Shortcut: ${cmd.shortcut}`}
                className={`gd-op-btn w-full py-2 px-2 -mx-2 rounded-md flex items-center justify-between gap-3 text-left transition-colors ${
                  cmd.disabled
                    ? 'opacity-45 cursor-not-allowed'
                    : cmd.highlight
                    ? 'bg-blue-50 hover:bg-blue-100/80 text-blue-900'
                    : 'hover:bg-slate-50 text-slate-800'
                }`}
              >
                <div className="flex items-center gap-3 min-w-0">
                  <span className="font-mono-num text-xs font-semibold text-slate-400 w-5 text-right shrink-0">
                    {cmd.num}.
                  </span>
                  <Icon
                    className={`w-4 h-4 shrink-0 ${
                      cmd.highlight ? 'text-blue-700' : 'text-slate-500'
                    }`}
                  />
                  <div className="min-w-0">
                    <div className="gd-op-title text-sm font-medium leading-tight truncate">
                      {cmd.label}
                    </div>
                    <div className="text-xs text-slate-500 truncate mt-0.5">{cmd.desc}</div>
                  </div>
                </div>
                <kbd className="px-1.5 py-0.5 text-[10px] font-mono-num font-semibold text-slate-600 bg-slate-100 border border-slate-300 rounded shrink-0">
                  {cmd.shortcut}
                </kbd>
              </button>
            );
          })}
        </div>
      )}
    </section>
  );

  const renderExcelFormRow = (
    rowNum: number,
    fieldLabel: string,
    cellRef: string,
    shortcutHint: string,
    content: React.ReactNode
  ) =>
    excelMode ? (
      <div className="gd-xl-form-row">
        <div className="gd-xl-rowhdr-div bg-[#f3f2f1] border-r border-[#d4d4d4] flex items-center justify-center font-mono-num text-[10.5px] font-semibold text-[#605e5c] select-none">
          {rowNum}
        </div>
        <div className="bg-[#f8f9fa] border-r border-[#d4d4d4] px-2 py-1.5 flex flex-col justify-start min-w-0">
          <span className="font-bold text-[10.5px] uppercase tracking-wide text-[#1f2937] leading-tight">
            {fieldLabel}
          </span>
          <span className="font-mono-num text-[9.5px] font-semibold text-[#217346] mt-0.5">
            {cellRef}
          </span>
        </div>
        <div
          data-xl-cell-ref={cellRef}
          data-xl-cell-label={fieldLabel}
          className="gd-xl-cell-body p-1.5 min-w-0 bg-white"
        >
          {content}
        </div>
        <div className="hidden xl:flex border-l border-[#d4d4d4] bg-[#fafafa] px-1.5 py-1.5 items-start justify-center font-mono-num text-[10px] text-[#4b5563] text-center leading-tight">
          {shortcutHint}
        </div>
      </div>
    ) : (
      content
    );

  return (
    <div
      style={
        {
          '--gd-qi-top-split': `${qiAdjust.topLeftPct}%`,
          '--gd-qi-bottom-split': `${qiAdjust.bottomLeftPct}%`,
          '--gd-qi-label-col': `${qiAdjust.formLabelColPx}px`,
          '--gd-qi-hint-col': `${qiAdjust.formHintColPx}px`,
        } as React.CSSProperties
      }
      className="space-y-5 w-full max-w-full min-w-0"
    >
      {/* Demo Data Notice Banner — lets users remove demo data in 1 click */}
      {isDemoData && (
        <div className="no-print bg-amber-50 border border-amber-200 rounded-lg px-4 py-2.5 flex flex-wrap items-center justify-between gap-3">
          <div className="text-xs text-amber-950">
            <strong>Demo Data Loaded:</strong> Sample SAP pending orders testing ke liye load hain.
            Apni asli file import karein ya demo data hata dein.
          </div>
          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <button
              type="button"
              onClick={onRemoveDemoData}
              title="Remove Demo Data from workspace"
              className="gd-ui-btn inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-red-800 bg-white border border-red-300 hover:bg-red-50 rounded-md transition-colors whitespace-nowrap"
            >
              <Trash2 className="w-3.5 h-3.5" />
              Remove Demo Data
            </button>
            <button
              type="button"
              onClick={onTriggerImportFile}
              title="Import Pending Order File [Alt+I]"
              className="gd-ui-btn inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md transition-colors whitespace-nowrap"
            >
              <Upload className="w-3.5 h-3.5" />
              Import Your File
              <kbd className="hidden sm:inline px-1 py-0.2 text-[9px] font-mono-num bg-blue-800 text-blue-100 border border-blue-500 rounded">
                Alt+I
              </kbd>
            </button>
          </div>
        </div>
      )}

      {/* A. Restored Unsaved Draft Banner */}
      {restoredAutoDraftAt && (
        <div className="no-print bg-sky-50 border border-sky-200 rounded-lg px-4 py-2 flex flex-wrap items-center justify-between gap-2 text-xs text-sky-950">
          <div className="flex items-center gap-2 min-w-0">
            <Clock className="w-3.5 h-3.5 text-sky-700 shrink-0" />
            <span>
              <strong>Draft Restored:</strong> Pichhla unsaved Quick Input draft automatic recover ho gaya hai (Clear dabane par reset hoga).
            </span>
          </div>
          {onDismissAutoDraftBanner && (
            <button
              type="button"
              onClick={onDismissAutoDraftBanner}
              className="gd-chip-btn px-2 py-0.5 text-[11px] font-medium text-sky-800 hover:bg-sky-100 rounded border border-sky-200 shrink-0"
            >
              Dismiss
            </button>
          )}
        </div>
      )}

      {/* A.2 Rapid Next-Truck Last Created Bar */}
      {rapidNextTruckMode && lastRapidCreated && (
        <div className="no-print bg-emerald-50 border border-emerald-300 rounded-lg px-4 py-2 flex flex-wrap items-center justify-between gap-2 text-xs text-emerald-950">
          <div className="flex items-center gap-2 min-w-0">
            <CheckCircle2 className="w-4 h-4 text-emerald-700 shrink-0" />
            <span>
              <strong>Created &amp; Ready for Next Gaadi:</strong>{' '}
              <span className="font-mono-num font-bold">{lastRapidCreated.vehicleNo}</span>{' '}
              <span className="px-1.5 py-0.2 rounded bg-white border border-emerald-300 font-semibold text-[10px]">
                {lastRapidCreated.colorCode}
              </span>{' '}
              · <strong className="font-mono-num">{lastRapidCreated.bags}b</strong> ({lastRapidCreated.mt.toFixed(2)} MT) — cursor seedha naye Gaadi No par hai!
            </span>
          </div>
          {onOpenDemandView && (
            <button
              type="button"
              onClick={onOpenDemandView}
              className="gd-chip-btn px-2.5 py-1 text-[11px] font-semibold bg-white hover:bg-emerald-100 text-emerald-900 border border-emerald-300 rounded shrink-0"
            >
              Open Last Demand ({lastRapidCreated.demandId})
            </button>
          )}
        </div>
      )}

      {/* Quick Input Excel-Style Box, Pane & Table Size Adjust Bar */}
      {(excelMode || showQiAdjustBar) && (
        <div className="no-print bg-[#f3f2f1] border border-[#bfbfbf] rounded-[2px] px-2.5 py-1.5 flex flex-wrap items-center justify-between gap-2 text-[11px]">
          <div className="flex flex-wrap items-center gap-2">
            <span className="font-bold text-[#145331] inline-flex items-center gap-1">
              <SlidersHorizontal className="w-3.5 h-3.5 text-[#217346]" />
              Quick Input Sheet Adjust:
            </span>
            <div className="inline-flex items-center gap-1 bg-white border border-[#d4d4d4] px-1.5 py-0.5 rounded-[2px]">
              <span className="text-[#4b5563]">Form/Table Split:</span>
              <button
                type="button"
                onClick={() => updateQiAdjust({ topLeftPct: Math.max(36, qiAdjust.topLeftPct - 4) })}
                className="px-1 border border-[#d4d4d4] hover:bg-[#eaf4ee] font-bold"
              >
                ◀
              </button>
              <span className="font-mono-num font-bold text-[#145331]">
                {qiAdjust.topLeftPct}%/{100 - qiAdjust.topLeftPct}%
              </span>
              <button
                type="button"
                onClick={() => updateQiAdjust({ topLeftPct: Math.min(75, qiAdjust.topLeftPct + 4) })}
                className="px-1 border border-[#d4d4d4] hover:bg-[#eaf4ee] font-bold"
              >
                ▶
              </button>
            </div>
            <div className="inline-flex items-center gap-1 bg-white border border-[#d4d4d4] px-1.5 py-0.5 rounded-[2px]">
              <span className="text-[#4b5563]">DR Box Ht:</span>
              <button
                type="button"
                onClick={() =>
                  updateQiAdjust({ partiesBoxHeightPx: Math.max(54, qiAdjust.partiesBoxHeightPx - 16) })
                }
                className="px-1 border border-[#d4d4d4] hover:bg-[#eaf4ee] font-bold"
              >
                −
              </button>
              <span className="font-mono-num font-bold text-[#145331]">
                {qiAdjust.partiesBoxHeightPx}px
              </span>
              <button
                type="button"
                onClick={() =>
                  updateQiAdjust({ partiesBoxHeightPx: Math.min(320, qiAdjust.partiesBoxHeightPx + 16) })
                }
                className="px-1 border border-[#d4d4d4] hover:bg-[#eaf4ee] font-bold"
              >
                +
              </button>
            </div>
            <div className="inline-flex items-center gap-1 bg-white border border-[#d4d4d4] px-1.5 py-0.5 rounded-[2px]">
              <span className="text-[#4b5563]">SKU Table Ht:</span>
              <button
                type="button"
                onClick={() =>
                  updateQiAdjust({ skuTableHeightPx: Math.max(130, qiAdjust.skuTableHeightPx - 30) })
                }
                className="px-1 border border-[#d4d4d4] hover:bg-[#eaf4ee] font-bold"
              >
                −
              </button>
              <span className="font-mono-num font-bold text-[#145331]">
                {qiAdjust.skuTableHeightPx}px
              </span>
              <button
                type="button"
                onClick={() =>
                  updateQiAdjust({ skuTableHeightPx: Math.min(620, qiAdjust.skuTableHeightPx + 30) })
                }
                className="px-1 border border-[#d4d4d4] hover:bg-[#eaf4ee] font-bold"
              >
                +
              </button>
            </div>
            <div className="inline-flex items-center gap-1 bg-white border border-[#d4d4d4] px-1.5 py-0.5 rounded-[2px]">
              <span className="text-[#4b5563]">Party List Ht:</span>
              <button
                type="button"
                onClick={() =>
                  updateQiAdjust({
                    unplannedTableHeightPx: Math.max(130, qiAdjust.unplannedTableHeightPx - 30),
                  })
                }
                className="px-1 border border-[#d4d4d4] hover:bg-[#eaf4ee] font-bold"
              >
                −
              </button>
              <span className="font-mono-num font-bold text-[#145331]">
                {qiAdjust.unplannedTableHeightPx}px
              </span>
              <button
                type="button"
                onClick={() =>
                  updateQiAdjust({
                    unplannedTableHeightPx: Math.min(580, qiAdjust.unplannedTableHeightPx + 30),
                  })
                }
                className="px-1 border border-[#d4d4d4] hover:bg-[#eaf4ee] font-bold"
              >
                +
              </button>
            </div>
          </div>
          <div className="flex items-center gap-1.5">
            <span className="hidden xl:inline text-[10px] text-[#605e5c]">
              Tip: Boxes/tables ke border drag karke bhi resize karein
            </span>
            <button
              type="button"
              onClick={resetQiAdjust}
              className="gd-chip-btn px-2 py-0.5 bg-white hover:bg-[#eaf4ee] text-[#145331] border border-[#bfbfbf] font-semibold rounded-[2px]"
            >
              Reset Size
            </button>
          </div>
        </div>
      )}

      {/* Row 1 (TOP WORKSPACE): Quick Input Form + Pre-Demand Agency & SKU Table right at the top side-by-side */}
      <div
        ref={topSplitContainerRef}
        className={`flex flex-col md:flex-row gap-2 md:gap-0 ${
          independentSplitScroll && orderSkuInspectorEnabled
            ? isPopupMode
              ? 'md:h-[calc(100vh-145px)] md:min-h-[440px] md:items-stretch md:overflow-hidden'
              : 'md:h-[calc(100vh-152px)] md:min-h-[540px] md:items-stretch md:overflow-hidden'
            : 'items-start'
        }`}
      >
        {/* Row 1 Left: Quick Input Sheet Form + Primary Action Footer */}
        <section
          className={`gd-form-card ${
            orderSkuInspectorEnabled ? 'gd-qi-top-split-left' : 'w-full'
          } min-w-0 bg-white border border-slate-200 rounded-lg p-5 flex flex-col justify-between ${
            independentSplitScroll && orderSkuInspectorEnabled
              ? 'md:h-full md:overflow-y-auto md:overscroll-contain md:pr-2'
              : ''
          }`}
        >
          <div className="space-y-4">
            <div
              className={
                excelMode
                  ? 'gd-xl-section-bar -mx-2 -mt-2 mb-1 flex flex-wrap items-center justify-between gap-2'
                  : 'flex flex-wrap items-start justify-between gap-3 border-b border-slate-100 pb-4'
              }
            >
              <div className="min-w-0 w-full sm:w-auto sm:min-w-[220px] flex-1">
                <div className="flex flex-wrap items-center gap-2">
                  {onBack && !isPopupMode && (
                    <button
                      type="button"
                      onClick={onBack}
                      title={`Wapas pichhli screen par jayein${backLabel ? ` (${backLabel})` : ''}`}
                      className="gd-ui-btn inline-flex items-center gap-1 px-2.5 py-1 text-xs font-bold text-slate-800 bg-slate-100 hover:bg-slate-200 border border-slate-300 rounded-md transition-colors whitespace-nowrap shrink-0"
                    >
                      <ArrowLeft className="w-3.5 h-3.5" />
                      <span>{backLabel ? `Back · ${backLabel}` : 'Back'}</span>
                    </button>
                  )}
                  <h1
                    className={
                      excelMode
                        ? 'text-xs font-bold uppercase tracking-wide text-white flex items-center gap-1.5'
                        : 'text-lg sm:text-xl font-semibold text-slate-900 tracking-tight'
                    }
                  >
                    {excelMode && <FileSpreadsheet className="w-3.5 h-3.5 shrink-0" />}
                    <span>Quick Input — Typed Sequence Demand</span>
                  </h1>
                </div>
                {!excelMode && (
                  <p className="text-xs sm:text-sm text-slate-500 mt-1">
                    Enter Vehicle No and party sequence (AG No, DR Code, or Sales Order). Already
                    planned orders are automatically excluded to prevent double dispatch.
                  </p>
                )}
              </div>
              <div className="flex flex-wrap items-center gap-2">
                {onPeekLatestBackup && (
                  <button
                    type="button"
                    onClick={onPeekLatestBackup}
                    title="Aaj ka active planning bina touch kiye kisi bhi date ka backup ya saved file read-only dekhein"
                    className="gd-ui-btn inline-flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-semibold text-amber-950 bg-amber-50 border border-amber-300 hover:bg-amber-100 rounded-md transition-colors whitespace-nowrap"
                  >
                    <Eye className="w-3.5 h-3.5 text-amber-700" />
                    Peek Date / Backup{backupsCount > 0 ? ` (${backupsCount})` : ''}
                  </button>
                )}
                {onOpenFreightSearch && (
                  <button
                    type="button"
                    onClick={onOpenFreightSearch}
                    title="Open Freight & Vehicle Rate Search [Alt+0]"
                    className="gd-ui-btn inline-flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-semibold text-slate-800 bg-slate-50 border border-slate-300 hover:bg-slate-100 rounded-md transition-colors whitespace-nowrap"
                  >
                    <IndianRupee className="w-3.5 h-3.5 text-emerald-700" />
                    Freight
                    <kbd className="hidden sm:inline px-1 py-0.5 text-[10px] font-mono-num bg-white text-slate-700 border border-slate-300 rounded">
                      Alt+0
                    </kbd>
                  </button>
                )}
                {onOpenVl06oReco && (
                  <button
                    type="button"
                    onClick={onOpenVl06oReco}
                    title="Open VL06O Reconciliation Sheet [Alt+V]"
                    className="gd-ui-btn inline-flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-semibold text-blue-900 bg-blue-50 border border-blue-300 hover:bg-blue-100 rounded-md transition-colors whitespace-nowrap"
                  >
                    <FileSpreadsheet className="w-3.5 h-3.5 text-blue-700" />
                    VL06O Reco
                    <kbd className="hidden sm:inline px-1 py-0.5 text-[10px] font-mono-num bg-white text-blue-800 border border-blue-200 rounded">
                      Alt+V
                    </kbd>
                  </button>
                )}
                {onOpenMasterSheet && (
                  <button
                    type="button"
                    onClick={onOpenMasterSheet}
                    title="Open Vehicle & DR/Agency/Route Master Sheet [Ctrl+Alt+V]"
                    className="gd-ui-btn inline-flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-semibold text-teal-800 bg-teal-50 border border-teal-300 hover:bg-teal-100 rounded-md transition-colors whitespace-nowrap"
                  >
                    <Truck className="w-3.5 h-3.5" />
                    Master Sheet
                    <kbd className="hidden sm:inline px-1 py-0.5 text-[10px] font-mono-num bg-white/80 text-teal-900 border border-teal-300 rounded">
                      Ctrl+Alt+V
                    </kbd>
                  </button>
                )}
                {onBatchMultiTruckGenerate && (
                  <button
                    type="button"
                    onClick={() => {
                      setMultiTruckResultNote(null);
                      setShowMultiTruckModal(true);
                    }}
                    title="Ek sath 40-50 gaadiyan Grid ya Excel paste se daal kar 1 click me saari demands generate karein"
                    className="gd-ui-btn inline-flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-semibold text-indigo-900 bg-indigo-50 border border-indigo-300 hover:bg-indigo-100 rounded-md transition-colors whitespace-nowrap"
                  >
                    <Layers className="w-3.5 h-3.5" />
                    Bulk 40-50 Trucks Pad
                  </button>
                )}
                {onOpenHardCopyScanner && (
                  <button
                    type="button"
                    onClick={onOpenHardCopyScanner}
                    title="Optional: Agar kisi din slip photo ya PDF sheet aaye to usse import karein"
                    className="gd-ui-btn inline-flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-medium text-slate-600 bg-white border border-slate-300 hover:bg-slate-50 rounded-md transition-colors whitespace-nowrap"
                  >
                    <Camera className="w-3.5 h-3.5 text-slate-500" />
                    AI Photo / PDF
                  </button>
                )}
                {onOpenWhatsAppParser && (
                  <button
                    type="button"
                    onClick={onOpenWhatsAppParser}
                    title="Shortcut: Alt + W"
                    className="gd-ui-btn inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-emerald-800 bg-emerald-50 border border-emerald-300 hover:bg-emerald-100 rounded-md transition-colors whitespace-nowrap"
                  >
                    <MessageSquare className="w-3.5 h-3.5" />
                    Paste WhatsApp Msg
                    <kbd className="px-1 py-0.5 text-[10px] font-mono-num bg-white/80 text-emerald-900 border border-emerald-300 rounded">
                      Alt+W
                    </kbd>
                  </button>
                )}
                <button
                  type="button"
                  onClick={() => setOrderSkuInspectorEnabled((v) => !v)}
                  title="Create Demand se pehle side me Agency / DR / POS ke SKU order dekhne, Select / Unselect aur Qty Modify karne ka panel ON/OFF karein"
                  className={`gd-ui-btn inline-flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-semibold border rounded-md transition-colors whitespace-nowrap ${
                    orderSkuInspectorEnabled
                      ? excelMode
                        ? 'bg-white text-[#145331] border-white hover:bg-emerald-50'
                        : 'bg-emerald-700 text-white border-emerald-700 hover:bg-emerald-800'
                      : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
                  }`}
                >
                  <SlidersHorizontal className="w-3.5 h-3.5" />
                  SKU Table: {orderSkuInspectorEnabled ? 'ON' : 'OFF'}
                </button>
                {!isPopupMode && onOpenAsPopup && (
                  <button
                    type="button"
                    onClick={onOpenAsPopup}
                    title="Quick Input Popup Window kholein — Ctrl+Enter par close hoga aur Clear par phir khulega [F4]"
                    className="gd-ui-btn inline-flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-semibold text-white bg-indigo-700 hover:bg-indigo-800 border border-indigo-800 rounded-md transition-colors whitespace-nowrap"
                  >
                    <Layers className="w-3.5 h-3.5" />
                    Popup Window
                    <kbd className="hidden sm:inline px-1 py-0.5 text-[10px] font-mono-num bg-white/20 text-white border border-white/25 rounded">
                      F4
                    </kbd>
                  </button>
                )}
                <button
                  type="button"
                  onClick={() => {
                    onClearQuickInput();
                    requestAnimationFrame(() => {
                      vehicleInputRef.current?.focus();
                      vehicleInputRef.current?.select();
                    });
                  }}
                  title="Clear Quick Input [Alt+Shift+Backspace]"
                  className="gd-ui-btn inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 hover:text-slate-900 bg-white border border-slate-300 rounded-md hover:bg-slate-50 transition-colors whitespace-nowrap"
                >
                  <RotateCcw className="w-3.5 h-3.5" />
                  Clear
                  <kbd className="hidden sm:inline px-1 py-0.5 text-[10px] font-mono-num bg-slate-100 text-slate-600 border border-slate-300 rounded">
                    Alt+⇧+⌫
                  </kbd>
                </button>
                {!excelMode && (
                  <button
                    type="button"
                    onClick={() => setShowQiAdjustBar((v) => !v)}
                    title="Resize Quick Input boxes, splits & table heights"
                    className={`gd-ui-btn inline-flex items-center gap-1 px-2 py-1.5 text-xs font-semibold border rounded-md transition-colors whitespace-nowrap ${
                      showQiAdjustBar
                        ? 'bg-[#217346] text-white border-[#217346]'
                        : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
                    }`}
                  >
                    <SlidersHorizontal className="w-3.5 h-3.5" />
                    Adjust Size
                  </button>
                )}
              </div>
            </div>

            {draftTabs && draftTabs.length > 0 && onSwitchDraftTab && (() => {
              const readyDraftCount = draftTabs.filter((t) => Boolean(t.isReady)).length;
              return (
                <div className="flex flex-wrap items-center gap-1.5 px-2.5 py-1.5 rounded-lg border border-slate-200 bg-slate-50/90 text-[11px]">
                  <span className="text-[10px] font-bold uppercase tracking-wide text-slate-500 mr-0.5">
                    Gaadi Drafts:
                  </span>
                  {draftTabs.map((tab, idx) => {
                    const isAct = tab.id === activeDraftTabId;
                    const titleTag = tab.vehicleNo.trim()
                      ? tab.vehicleNo.trim().toUpperCase()
                      : tab.label;
                    const tokenCount = tokenizeInSequence(tab.rawParties).length;
                    const hasBags = (tab.bags || 0) > 0;
                    return (
                      <div
                        key={tab.id}
                        className={`inline-flex items-center rounded-md border transition-colors ${
                          isAct
                            ? 'bg-slate-900 text-white border-slate-900 shadow-xs'
                            : tab.hasShortFg
                            ? 'bg-rose-50/70 text-slate-800 border-rose-300 hover:bg-rose-100/70'
                            : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-100'
                        }`}
                      >
                        <button
                          type="button"
                          onClick={() => onSwitchDraftTab(tab.id)}
                          title={`Switch to ${tab.label}${tab.vehicleNo ? ` (${tab.vehicleNo})` : ''} [Ctrl+Alt+${idx + 1}]${tab.hasShortFg ? ' · FG Stock Short hai!' : ''}`}
                          className="px-2 py-0.5 font-semibold inline-flex items-center gap-1.5"
                        >
                          {tab.hasShortFg && (
                            <span
                              className="w-1.5 h-1.5 rounded-full bg-rose-500 animate-pulse shrink-0"
                              title="Is draft me kuch SKUs ka FG stock short hai"
                            />
                          )}
                          <Truck className="w-3 h-3 shrink-0" />
                          <span className="font-mono-num">{titleTag}</span>
                          {hasBags ? (
                            <span
                              className={`px-1 rounded text-[9.5px] font-mono-num ${
                                isAct
                                  ? 'bg-white/20 text-white'
                                  : tab.hasShortFg
                                  ? 'bg-rose-100 text-rose-900 border border-rose-200'
                                  : 'bg-emerald-50 text-emerald-900 border border-emerald-200'
                              }`}
                            >
                              {tab.bags}b{tab.mt ? ` · ${tab.mt}T` : ''}
                            </span>
                          ) : tokenCount > 0 ? (
                            <span
                              className={`px-1 rounded text-[9.5px] font-mono-num ${
                                isAct
                                  ? 'bg-white/20 text-white'
                                  : 'bg-blue-50 text-blue-800 border border-blue-200'
                              }`}
                            >
                              {tokenCount} DR
                            </span>
                          ) : null}
                        </button>
                        {draftTabs.length > 1 && onCloseDraftTab && (
                          <button
                            type="button"
                            onClick={(e) => {
                              e.stopPropagation();
                              onCloseDraftTab(tab.id);
                            }}
                            title={`Close ${tab.label}`}
                            aria-label={`Close ${tab.label}`}
                            className={`pr-1.5 pl-0.5 py-0.5 text-[11px] leading-none hover:text-rose-400 ${
                              isAct ? 'text-slate-300' : 'text-slate-400'
                            }`}
                          >
                            ×
                          </button>
                        )}
                      </div>
                    );
                  })}
                  {onAddDraftTab && draftTabs.length < 4 && (
                    <button
                      type="button"
                      onClick={onAddDraftTab}
                      title="Nayi Gaadi parallel prepare karne ke liye naya Draft Tab kholein [Alt+=]"
                      className="inline-flex items-center gap-1 px-2 py-0.5 rounded-md border border-dashed border-indigo-300 bg-indigo-50/70 hover:bg-indigo-100 text-indigo-800 font-semibold transition-colors"
                    >
                      + New Draft
                    </button>
                  )}
                  {onGenerateAllDrafts && readyDraftCount >= 2 && (
                    <button
                      type="button"
                      onClick={onGenerateAllDrafts}
                      title={`Saare ${readyDraftCount} ready Gaadi Drafts ko sequence me ek click par generate karein`}
                      className="ml-auto inline-flex items-center gap-1 px-2.5 py-0.5 rounded-md border border-emerald-700 bg-emerald-700 hover:bg-emerald-800 text-white font-semibold shadow-2xs transition-colors"
                    >
                      <Zap className="w-3 h-3 shrink-0" />
                      Generate All Ready ({readyDraftCount})
                    </button>
                  )}
                  <span
                    className={`hidden xl:inline text-[9.5px] font-mono-num text-slate-400 ${
                      readyDraftCount >= 2 ? '' : 'ml-auto'
                    }`}
                  >
                    Ctrl+Alt+1..4 · Alt+[ / ] · Alt+=
                  </span>
                </div>
              );
            })()}

            {/* Sticky Compact Live Demand Total Bar — stays locked right above Gaadi / POS / DR Code inputs */}
            <div
              className={`sticky top-2 z-20 rounded-lg border px-3.5 py-2.5 shadow-sm transition-colors ${
                livePreview.shortVariantCount > 0
                  ? 'bg-red-50/95 border-red-300 backdrop-blur-sm'
                  : livePreview.totalQty > 0
                  ? 'bg-blue-50/95 border-blue-300 backdrop-blur-sm'
                  : 'bg-slate-50/95 border-slate-200 backdrop-blur-sm'
              }`}
            >
              <div className="flex flex-wrap items-center justify-between gap-2.5">
                <div className="flex flex-wrap items-center gap-x-4 gap-y-1 text-xs">
                  <div>
                    <span className="text-slate-500">Live Demand Total: </span>
                    <strong className="text-base font-bold text-slate-900 font-mono-num">
                      {livePreview.totalQty.toLocaleString()}
                    </strong>
                    <span className="text-slate-600 ml-1">units</span>
                  </div>
                  <div className="font-mono-num text-slate-700">
                    Load: <strong className="text-slate-900">{livePreview.totalMt.toFixed(2)} MT</strong>
                  </div>
                  <div className="font-mono-num text-slate-700">
                    Parties: <strong className="text-slate-900">{livePreview.matchedPartiesCount}</strong>
                    <span className="text-slate-400 mx-1">·</span>
                    SKUs: <strong className="text-slate-900">{livePreview.matchedOrderLines}</strong>
                    {activeOverrideCount > 0 && (
                      <span className="ml-1.5 px-1.5 py-0.2 rounded bg-amber-100 border border-amber-300 text-amber-900 text-[10px] font-semibold">
                        {activeOverrideCount} edited
                      </span>
                    )}
                  </div>
                  {quickCapMt > 0 && livePreview.totalMt > 0 && (
                    <div className="font-mono-num text-[11px] font-semibold">
                      {livePreview.totalMt > quickCapMt ? (
                        <span className="text-red-700">
                          Over +{(livePreview.totalMt - quickCapMt).toFixed(2)}T
                        </span>
                      ) : (
                        <span className="text-emerald-700">
                          {(quickCapMt - livePreview.totalMt).toFixed(2)}T left ({Math.round((livePreview.totalMt / quickCapMt) * 100)}%)
                        </span>
                      )}
                    </div>
                  )}
                </div>

                <div className="flex flex-wrap items-center gap-2 text-xs">
                  {fgStock.length > 0 && livePreview.variantBreakdown.length > 0 ? (
                    livePreview.shortVariantCount > 0 ? (
                      <span className="inline-flex items-center gap-1 font-semibold text-red-800 text-[11px]">
                        <AlertTriangle className="w-3.5 h-3.5 text-red-600 shrink-0" />
                        {livePreview.shortVariantCount} Short (−{livePreview.totalShortQty.toLocaleString()})
                      </span>
                    ) : (
                      <span className="inline-flex items-center gap-1 font-semibold text-emerald-800 text-[11px]">
                        <CheckCircle2 className="w-3.5 h-3.5 text-emerald-600 shrink-0" />
                        All {livePreview.variantBreakdown.length} SKUs OK
                      </span>
                    )
                  ) : null}

                  <button
                    type="button"
                    onClick={() => setOrderSkuInspectorEnabled((v) => !v)}
                    className={`gd-chip-btn inline-flex items-center gap-1 px-2 py-1 rounded border text-[11px] font-semibold transition-colors ${
                      orderSkuInspectorEnabled
                        ? 'bg-emerald-700 text-white border-emerald-700'
                        : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-100'
                    }`}
                  >
                    <SlidersHorizontal className="w-3 h-3" />
                    SKU Table: {orderSkuInspectorEnabled ? 'ON' : 'OFF'}
                  </button>

                  <button
                    type="button"
                    onClick={toggleIndependentSplitScroll}
                    title="Left Quick Input aur Right SKU Table dono ko alag-alag independent scroll karne ke liye ON rakhein"
                    className={`gd-chip-btn hidden md:inline-flex items-center gap-1 px-2 py-1 rounded border text-[11px] font-semibold transition-colors ${
                      independentSplitScroll
                        ? 'bg-indigo-700 text-white border-indigo-700'
                        : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-100'
                    }`}
                  >
                    Alag Scroll: {independentSplitScroll ? 'ON' : 'OFF'}
                  </button>

                  {livePreview.totalQty > 0 && (
                    <button
                      type="button"
                      onClick={() => onGenerateDemand()}
                      title="Create Demand Now [Ctrl+Enter]"
                      className="gd-chip-btn inline-flex items-center gap-1 px-2.5 py-1 rounded bg-blue-700 hover:bg-blue-800 text-white text-[11px] font-semibold transition-colors"
                    >
                      <Play className="w-3 h-3 shrink-0" />
                      Create
                    </button>
                  )}
                </div>
              </div>
            </div>

            {/* Super-Easy 1-Line Entry: Ek hi box me "1446 81 14 205" likhein/bolein -> SKUs check -> Create & Next */}
            <div className={excelMode ? 'gd-xl-form-sheet' : 'space-y-4'}>
              {excelMode && (
                <div className="gd-xl-form-sheet-hdr">
                  <div className="border-r border-[#a6a6a6] px-1 py-0.5 text-center">#</div>
                  <div className="relative border-r border-[#a6a6a6] px-2 py-0.5 select-none">
                    <span>A · Sheet Field</span>
                    <div
                      role="separator"
                      aria-label="Drag to resize Sheet Field column"
                      title="Drag column border to resize Sheet Field width (double-click to reset)"
                      onMouseDown={(e) => {
                        e.preventDefault();
                        startHorizontalColDrag(e.clientX, qiAdjust.formLabelColPx, 84, 220, 'formLabelColPx');
                      }}
                      onDoubleClick={() => updateQiAdjust({ formLabelColPx: 124 })}
                      className="absolute top-0 bottom-0 -right-1 w-2 cursor-col-resize hover:bg-[#217346]/40 z-10"
                    />
                  </div>
                  <div className="px-2 py-0.5">B · Active Entry Cell &amp; Smart Helpers</div>
                  <div className="relative hidden xl:block border-l border-[#a6a6a6] px-1.5 py-0.5 text-center select-none">
                    <div
                      role="separator"
                      aria-label="Drag to resize Key column"
                      title="Drag column border to resize Key column width (double-click to reset)"
                      onMouseDown={(e) => {
                        e.preventDefault();
                        startHorizontalColDrag(e.clientX, qiAdjust.formHintColPx, 62, 150, 'formHintColPx', true);
                      }}
                      onDoubleClick={() => updateQiAdjust({ formHintColPx: 92 })}
                      className="absolute top-0 bottom-0 -left-1 w-2 cursor-col-resize hover:bg-[#217346]/40 z-10"
                    />
                    <span>C · Cell / Key</span>
                  </div>
                </div>
              )}
              {renderExcelFormRow(
                  1,
                  '1-LINE EXPRESS',
                  'B2',
                  '↵ / Ctrl+↵',
                  <div className="rounded-lg border border-indigo-200 bg-indigo-50/60 px-3 py-2 space-y-1.5">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <label
                  htmlFor="express-one-line"
                  className="text-xs font-bold text-indigo-950 flex items-center gap-1.5"
                >
                  <Zap className="w-3.5 h-3.5 text-indigo-700" />
                  <span>Sabse Easy 1-Line Entry (Bina box badle):</span>
                </label>
                <div className="flex flex-wrap items-center gap-1.5 text-[10px]">
                  <span className="text-indigo-800">
                    Pehla Gaadi No (4 digit ya HOLD) + baaki DR codes ·{' '}
                    <kbd className="px-1 bg-white border border-indigo-200 rounded font-mono-num">↵</kbd>{' '}
                    = SKUs Edit ·{' '}
                    <kbd className="px-1 bg-white border border-indigo-200 rounded font-mono-num">Ctrl+↵</kbd>{' '}
                    = Create
                  </span>
                  {speechSupported && (
                    <button
                      type="button"
                      onClick={() => handleToggleVoice('express')}
                      title="Bolkar likhein: e.g. '1446 81 14 205'"
                      className={`gd-chip-btn inline-flex items-center gap-1 px-1.5 py-0.5 rounded border font-semibold transition-colors ${
                        voiceField === 'express'
                          ? 'bg-rose-600 text-white border-rose-600'
                          : 'bg-white text-indigo-900 border-indigo-300 hover:bg-indigo-100'
                      }`}
                    >
                      {voiceField === 'express' ? (
                        <MicOff className="w-3 h-3" />
                      ) : (
                        <Mic className="w-3 h-3" />
                      )}
                      {voiceField === 'express' ? 'Sun raha hoon...' : 'Mic'}
                    </button>
                  )}
                </div>
              </div>
              <div className="flex flex-wrap sm:flex-nowrap items-center gap-2">
                <input
                  ref={expressLineInputRef}
                  id="express-one-line"
                  type="text"
                  value={expressLineInput}
                  onChange={(e) => applyExpressLineValue(e.target.value)}
                  onKeyDown={(e) => {
                    if (e.key === 'F2' || (e.key === 'Enter' && !e.ctrlKey && !e.metaKey && !e.shiftKey)) {
                      e.preventDefault();
                      if (vehicleNo.trim().toUpperCase() === 'HOLD') {
                        onChangeVehicleNo(nextHoldPlaceholderVehicle(archive));
                      }
                      if (activeOrderLines.length > 0) {
                        focusSkuQtyInput();
                      } else {
                        partiesInputRef.current?.focus();
                      }
                      return;
                    }
                    if (e.key === 'Enter' && (e.ctrlKey || e.metaKey || e.shiftKey)) {
                      e.preventDefault();
                      e.stopPropagation();
                      if (vehicleNo.trim().toUpperCase() === 'HOLD') {
                        onChangeVehicleNo(nextHoldPlaceholderVehicle(archive));
                      }
                      if (livePreview.totalQty > 0) {
                        expressCreatedSourceRef.current = true;
                      }
                      onGenerateDemand();
                    }
                  }}
                  placeholder="1446 81 14 205  (ya  H 105 108  ·  auto full Gaadi + SKU Table khul jayega)"
                  className="gd-form-input flex-1 min-w-[200px] px-3 py-2 text-sm font-mono-num font-semibold bg-white border border-indigo-300 rounded-md text-slate-900 placeholder:text-slate-400 focus:outline-none focus:ring-2 focus:ring-indigo-600"
                />
                {activeOrderLines.length > 0 && (
                  <button
                    type="button"
                    onClick={() => focusSkuQtyInput()}
                    className="gd-chip-btn px-2.5 py-2 text-xs font-semibold bg-white hover:bg-indigo-100 text-indigo-900 border border-indigo-300 rounded-md whitespace-nowrap"
                  >
                    SKUs ({activeOrderLines.length})
                  </button>
                )}
                {livePreview.totalQty > 0 && (
                  <button
                    type="button"
                    onClick={() => {
                      if (vehicleNo.trim().toUpperCase() === 'HOLD') {
                        onChangeVehicleNo(nextHoldPlaceholderVehicle(archive));
                      }
                      expressCreatedSourceRef.current = true;
                      onGenerateDemand();
                    }}
                    className="gd-ui-btn inline-flex items-center gap-1 px-3 py-2 text-xs font-semibold bg-indigo-700 hover:bg-indigo-800 text-white rounded-md whitespace-nowrap"
                  >
                    <Play className="w-3.5 h-3.5" />
                    Create &amp; Next
                  </button>
                )}
              </div>
              {blockedDiagnostics.length > 0 && (
                <div className="pt-1.5 border-t border-indigo-200/80 space-y-1 text-[11px]">
                  <div className="flex flex-wrap items-center justify-between gap-1.5 text-amber-950 font-semibold">
                    <span className="inline-flex items-center gap-1">
                      <AlertTriangle className="w-3.5 h-3.5 text-amber-700 shrink-0" />
                      <span>
                        Pending Check: {blockedDiagnostics.length} party pending me nahi aayi
                      </span>
                    </span>
                    <div className="flex items-center gap-1.5">
                      {blockedDiagnostics.some((d) => d.status === 'FILTERED_OUT') &&
                        routeFilter.trim() && (
                          <button
                            type="button"
                            onClick={() => onChangeRouteFilter('')}
                            className="px-1.5 py-0.5 rounded bg-white border border-amber-300 hover:bg-amber-100 text-amber-950 text-[10px] font-semibold"
                          >
                            Clear Route ({routeFilter})
                          </button>
                        )}
                      {blockedDiagnostics.some((d) => d.status === 'FILTERED_OUT') &&
                        planMode !== 'ALL' && (
                          <button
                            type="button"
                            onClick={() => onChangePlanMode('ALL')}
                            className="px-1.5 py-0.5 rounded bg-white border border-amber-300 hover:bg-amber-100 text-amber-950 text-[10px] font-semibold"
                          >
                            Auto Mode
                          </button>
                        )}
                    </div>
                  </div>
                  <div className="flex flex-wrap gap-1.5">
                    {blockedDiagnostics.map((diag, dIdx) => (
                      <div
                        key={`exp_diag_${diag.token}_${dIdx}`}
                        className={`inline-flex flex-wrap items-center gap-1.5 px-2 py-1 rounded border text-[10px] ${
                          diag.status === 'NOT_FOUND'
                            ? 'bg-red-50 border-red-300 text-red-950'
                            : diag.status === 'ALREADY_PLANNED'
                            ? 'bg-slate-100 border-slate-300 text-slate-900'
                            : 'bg-amber-50 border-amber-300 text-amber-950'
                        }`}
                      >
                        <span className="font-mono-num font-bold">{diag.token}</span>
                        {diag.matchedPartyName && (
                          <span className="truncate max-w-[120px] font-medium">
                            ({diag.matchedPartyName})
                          </span>
                        )}
                        <span className="font-semibold">
                          {diag.status === 'NOT_FOUND'
                            ? '— Pending me nahi mila'
                            : diag.status === 'ALREADY_PLANNED'
                            ? `— Pehle hi planned${
                                diag.plannedInVehicles?.[0]
                                  ? ` (${diag.plannedInVehicles[0].vehicleNo})`
                                  : ''
                              }`
                            : `— Filter se chhupa${
                                diag.matchedRoute ? ` (${diag.matchedRoute})` : ''
                              }`}
                        </span>
                        <button
                          type="button"
                          onClick={() => onOpenManualDemand(diag.token)}
                          className="px-1.5 py-0.2 rounded bg-indigo-700 hover:bg-indigo-800 text-white font-semibold"
                        >
                          + Manual
                        </button>
                      </div>
                    ))}
                  </div>
                </div>
              )}
            </div>
                )}

            <div className={excelMode ? 'contents' : 'grid grid-cols-1 sm:grid-cols-2 xl:grid-cols-12 gap-3.5 items-start'}>
              {renderExcelFormRow(
                2,
                'GAADI NO',
                'B3',
                'Ctrl+Alt+W',
                <div className="xl:col-span-4 min-w-0">
                <div className="flex items-center justify-between mb-1.5 gap-1">
                  <label
                    htmlFor="gaadi-number"
                    className="block text-sm font-medium text-slate-700"
                  >
                    Gaadi Number
                  </label>
                  <div className="flex items-center gap-1">
                    <button
                      type="button"
                      onClick={() => {
                        const ph = nextHoldPlaceholderVehicle(archive);
                        onChangeVehicleNo(ph);
                        requestAnimationFrame(() => {
                          partiesInputRef.current?.focus();
                        });
                      }}
                      title="Jab gaadi confirm na ho ya late ho toh PLAN-HOLD number daal kar demand save karein"
                      className="gd-chip-btn px-1.5 py-0.5 text-[10px] font-semibold rounded border border-amber-300 bg-amber-50 hover:bg-amber-100 text-amber-900"
                    >
                      Hold Gaadi
                    </button>
                    {speechSupported && (
                      <button
                        type="button"
                        onClick={() => handleToggleVoice('vehicle')}
                        title="Bolkar Gaadi No ya last 4 digit likhein (e.g. '1446' ya 'HR 38 X 1446')"
                        className={`gd-chip-btn inline-flex items-center gap-1 px-1.5 py-0.5 text-[10px] font-semibold rounded border transition-colors ${
                          voiceField === 'vehicle'
                            ? 'bg-rose-600 text-white border-rose-600'
                            : 'bg-slate-100 text-slate-700 border-slate-300 hover:bg-slate-200'
                        }`}
                      >
                        {voiceField === 'vehicle' ? (
                          <MicOff className="w-3 h-3" />
                        ) : (
                          <Mic className="w-3 h-3" />
                        )}
                        {voiceField === 'vehicle' ? 'Listening...' : 'Mic'}
                      </button>
                    )}
                    <kbd className="px-1 py-0.2 text-[9px] font-mono-num bg-slate-100 text-slate-500 border border-slate-300 rounded">
                      Ctrl+Alt+W
                    </kbd>
                  </div>
                </div>
                <input
                  ref={vehicleInputRef}
                  id="gaadi-number"
                  list="qi-vehicle-directory"
                  type="text"
                  value={vehicleNo}
                  onChange={(e) => {
                    const nextVal = e.target.value.toUpperCase();
                    onChangeVehicleNo(nextVal);
                    const hit = vehicleDirectory.find(
                      (v) => v.vehicleNo.trim().toUpperCase() === nextVal.trim()
                    );
                    if (hit) {
                      if (hit.defaultCapacityMt > 0) setQuickCapMt(hit.defaultCapacityMt);
                      if (hit.maxBags > 0) setQuickMaxBags(hit.maxBags);
                      syncFreightFromDirectory(hit);
                    }
                  }}
                  onKeyDown={(e) => {
                    if (e.key === 'F2' || (e.altKey && (e.key || '').toLowerCase() === 'q')) {
                      if (activeOrderLines.length > 0) {
                        e.preventDefault();
                        focusSkuQtyInput();
                      }
                      return;
                    }
                    if (e.key === 'Enter' && !e.ctrlKey && !e.metaKey && !e.altKey) {
                      e.preventDefault();
                      const rawTrim = vehicleNo.trim().toUpperCase();
                      if (rawTrim === 'H' || rawTrim === 'HOLD') {
                        onChangeVehicleNo(nextHoldPlaceholderVehicle(archive));
                      } else if (suffixVehicleMatch) {
                        applyFullVehicle(
                          suffixVehicleMatch.vehicleNo,
                          suffixVehicleMatch.defaultCapacityMt,
                          suffixVehicleMatch.maxBags,
                          suffixVehicleMatch.lastRoute
                        );
                      }
                      requestAnimationFrame(() => {
                        if (!e.shiftKey && !skipContactOnEnter && driverContactInputRef.current) {
                          driverContactInputRef.current.focus();
                          driverContactInputRef.current.select();
                          return;
                        }
                        if (e.shiftKey || skipRateOnEnter) {
                          partiesInputRef.current?.focus();
                          partiesInputRef.current?.select();
                          return;
                        }
                        const rateEl = freightRateInputRef.current;
                        if (rateEl) {
                          rateEl.focus();
                          rateEl.select();
                        } else {
                          partiesInputRef.current?.focus();
                          partiesInputRef.current?.select();
                        }
                      });
                    }
                  }}
                  placeholder="4 digit e.g. 1446 + ↵ (ya H = Hold)"
                  className="gd-form-input w-full px-3.5 py-2.5 text-sm font-mono-num uppercase bg-amber-50/40 border border-slate-300 rounded-md text-slate-900 placeholder:text-slate-400 focus:outline-none focus:ring-2 focus:ring-blue-600 focus:border-blue-600"
                />
                {suffixVehicleMatch && (
                  <div className="mt-1 flex items-center justify-between gap-2 text-[10px]">
                    <button
                      type="button"
                      onClick={() =>
                        applyFullVehicle(
                          suffixVehicleMatch.vehicleNo,
                          suffixVehicleMatch.defaultCapacityMt,
                          suffixVehicleMatch.maxBags,
                          suffixVehicleMatch.lastRoute
                        )
                      }
                      className="gd-chip-btn inline-flex items-center gap-1 px-2 py-0.5 rounded bg-blue-600 hover:bg-blue-700 text-white font-mono-num font-semibold"
                    >
                      Fill {suffixVehicleMatch.vehicleNo} (Enter ↵)
                    </button>
                  </div>
                )}
                {routeDefaultVehicle && (
                  <div className="mt-1 flex flex-wrap items-center gap-1 text-[10px]">
                    <button
                      type="button"
                      onClick={() => applyFullVehicle(routeDefaultVehicle)}
                      className="gd-chip-btn inline-flex items-center gap-1 px-2 py-0.5 rounded bg-teal-50 hover:bg-teal-100 text-teal-900 border border-teal-300 font-mono-num font-semibold"
                    >
                      <Sparkles className="w-3 h-3 text-teal-700" />
                      Route/Party Default: {routeDefaultVehicle}
                    </button>
                  </div>
                )}
                {matchedVehicleEntry && (
                  <div className="text-[10px] text-emerald-700 mt-1 font-medium">
                    {matchedVehicleEntry.transporterName || 'Saved Truck'} · {matchedVehicleEntry.driverName}{' '}
                    ({matchedVehicleEntry.defaultCapacityMt}T)
                    {matchedVehicleEntry.driverMobile ? ` · ${matchedVehicleEntry.driverMobile}` : ''}
                  </div>
                )}
                {onChangeQuickDriverContact && (
                  <div className="mt-1.5">
                    <div className="flex items-center justify-between gap-1 mb-0.5">
                      <label
                        htmlFor="quick-driver-contact"
                        className="text-[10.5px] font-medium text-slate-600"
                      >
                        Driver Contact Out <span className="text-slate-400 font-normal">(Optional)</span>
                      </label>
                      <button
                        type="button"
                        onClick={() => setSkipContactOnEnter((v) => !v)}
                        title="ON = Gaadi No par Enter dabate hi Contact skip hoga (fast entry). OFF = Gaadi No ke baad pehle Driver Contact par rukega."
                        className={`gd-chip-btn px-1.5 py-0.2 rounded border text-[9.5px] font-semibold transition-colors ${
                          skipContactOnEnter
                            ? 'bg-emerald-700 text-white border-emerald-700'
                            : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-100'
                        }`}
                      >
                        Skip Contact ↵: {skipContactOnEnter ? 'ON' : 'OFF'}
                      </button>
                    </div>
                    <input
                      ref={driverContactInputRef}
                      id="quick-driver-contact"
                      type="tel"
                      inputMode="numeric"
                      value={quickDriverContact}
                      onChange={(e) => {
                        const cleaned = e.target.value.replace(/[^\d+\s-]/g, '').slice(0, 16);
                        onChangeQuickDriverContact(cleaned);
                      }}
                      onKeyDown={(e) => {
                        if (e.key === 'Enter' && !e.ctrlKey && !e.metaKey && !e.altKey) {
                          e.preventDefault();
                          requestAnimationFrame(() => {
                            if (e.shiftKey || skipRateOnEnter) {
                              partiesInputRef.current?.focus();
                              partiesInputRef.current?.select();
                              return;
                            }
                            const rateEl = freightRateInputRef.current;
                            if (rateEl) {
                              rateEl.focus();
                              rateEl.select();
                            } else {
                              partiesInputRef.current?.focus();
                              partiesInputRef.current?.select();
                            }
                          });
                        }
                      }}
                      placeholder={
                        matchedVehicleEntry?.driverMobile
                          ? `Saved: ${matchedVehicleEntry.driverMobile} (optional override)`
                          : 'Driver mob no. (optional) e.g. 9876543210'
                      }
                      className="gd-form-input w-full px-2.5 py-1.5 text-xs font-mono-num bg-white border border-slate-300 rounded-md text-slate-900 placeholder:text-slate-400 focus:outline-none focus:ring-2 focus:ring-sky-600 focus:border-sky-600"
                    />
                  </div>
                )}
                {activeVehicleWarning && (
                  <div
                    className={`mt-1 px-2 py-1 rounded border text-[10px] font-semibold flex items-center gap-1.5 ${
                      activeVehicleWarning.level === 'HOLD'
                        ? 'bg-red-100 border-red-300 text-red-950'
                        : 'bg-amber-100 border-amber-300 text-amber-950'
                    }`}
                  >
                    <ShieldAlert className="w-3.5 h-3.5 shrink-0" />
                    <span>
                      {activeVehicleWarning.level === 'HOLD' ? 'GAADI HOLD: ' : 'WARNING: '}
                      {activeVehicleWarning.note}
                    </span>
                  </div>
                )}
                {vehicleComplianceAlerts.hasAlert && (
                  <div className="mt-1 space-y-1">
                    {vehicleComplianceAlerts.isBlacklisted && (
                      <div className="px-2 py-1 rounded border bg-red-100 border-red-400 text-red-950 text-[10px] font-semibold flex items-center gap-1.5">
                        <AlertTriangle className="w-3.5 h-3.5 shrink-0" />
                        <span>
                          BLACKLISTED / HOLD GAADI:{' '}
                          {vehicleComplianceAlerts.holdReason || 'Dispatch hold active'}
                        </span>
                      </div>
                    )}
                    {vehicleComplianceAlerts.expiredDocs.length > 0 && (
                      <div className="px-2 py-1 rounded border bg-red-100 border-red-400 text-red-950 text-[10px] font-semibold flex items-center gap-1.5">
                        <AlertTriangle className="w-3.5 h-3.5 shrink-0" />
                        <span>
                          EXPIRED PAPERS:{' '}
                          {vehicleComplianceAlerts.expiredDocs
                            .map((d) => `${d.label} (${d.expiryIso})`)
                            .join(', ')}
                        </span>
                      </div>
                    )}
                    {vehicleComplianceAlerts.expiringSoonDocs.length > 0 && (
                      <div className="px-2 py-1 rounded border bg-amber-100 border-amber-300 text-amber-950 text-[10px] font-semibold flex items-center gap-1.5">
                        <AlertTriangle className="w-3.5 h-3.5 shrink-0" />
                        <span>
                          EXPIRING SOON:{' '}
                          {vehicleComplianceAlerts.expiringSoonDocs
                            .map((d) => `${d.label} (${d.daysLeft}d)`)
                            .join(', ')}
                        </span>
                      </div>
                    )}
                  </div>
                )}
                {lastTripMatch && (
                  <div className="mt-1.5 flex flex-wrap items-center gap-1.5 text-[10px]">
                    {lastTripMatch.matchingTokens.length > 0 ? (
                      <button
                        type="button"
                        onClick={handleRepeatLastTrip}
                        title={`Repeat ${lastTripMatch.lastColorCode} (${lastTripMatch.lastDemandId}) · Open parties: ${lastTripMatch.matchingTokens.join(', ')}${
                          lastTripMatch.missingTokens.length > 0
                            ? ` · Not open today: ${lastTripMatch.missingTokens.join(', ')}`
                            : ''
                        }`}
                        className="gd-chip-btn inline-flex items-center gap-1 px-2 py-0.5 rounded bg-indigo-50 hover:bg-indigo-100 text-indigo-900 border border-indigo-300 font-semibold transition-colors"
                      >
                        <History className="w-3 h-3 text-indigo-700 shrink-0" />
                        <span>
                          Repeat Last Trip ({lastTripMatch.lastColorCode} ·{' '}
                          {lastTripMatch.matchingTokens.length}/{lastTripMatch.totalPrevParties} open ·{' '}
                          {lastTripMatch.totalMatchQty}b / {lastTripMatch.totalMatchMt.toFixed(1)}T)
                        </span>
                      </button>
                    ) : (
                      <span className="inline-flex items-center gap-1 text-slate-500">
                        <History className="w-3 h-3" />
                        Last trip {lastTripMatch.lastColorCode} ({lastTripMatch.totalPrevParties} parties) has 0 open orders today
                      </span>
                    )}
                  </div>
                )}
                {liveVehicleSuggestions.length > 0 && (
                  <div className="mt-1.5 flex flex-wrap items-center gap-1">
                    {liveVehicleSuggestions.map((vs) => (
                      <button
                        key={vs.vehicleNo}
                        type="button"
                        onClick={() =>
                          applyFullVehicle(
                            vs.vehicleNo,
                            vs.defaultCapacityMt,
                            vs.maxBags,
                            vs.lastRoute
                          )
                        }
                        title={`${vs.transporterName || 'Truck Record'}${
                          vs.defaultCapacityMt > 0 ? ` · ${vs.defaultCapacityMt}T` : ''
                        }${vs.tripCount > 0 ? ` · ${vs.tripCount} saved trip(s)` : ''}`}
                        className="gd-chip-btn px-1.5 py-0.5 text-[10px] font-mono-num font-semibold bg-slate-100 hover:bg-blue-50 text-slate-700 hover:text-blue-800 border border-slate-300 rounded transition-colors"
                      >
                        {vs.vehicleNo}
                        {vs.defaultCapacityMt > 0 ? ` · ${vs.defaultCapacityMt}T` : ''}
                        {vs.tripCount > 0 ? ` (${vs.tripCount})` : ''}
                      </button>
                    ))}
                  </div>
                )}
                <datalist id="qi-vehicle-directory">
                  {knownVehicles.map((v) => (
                    <option key={v.vehicleNo} value={v.vehicleNo}>
                      {[
                        v.transporterName,
                        v.defaultCapacityMt > 0 ? `${v.defaultCapacityMt} MT` : '',
                        v.tripCount > 0 ? `${v.tripCount} trips` : '',
                      ]
                        .filter(Boolean)
                        .join(' · ')}
                    </option>
                  ))}
                </datalist>
              </div>
              )}

              {renderExcelFormRow(
                3,
                'FREIGHT RATE',
                'B4',
                'Ctrl+Alt+A',
                <div className="xl:col-span-4 min-w-0">
                <div className="flex items-center justify-between mb-1.5 gap-1">
                  <label
                    htmlFor="quick-freight-rate"
                    className="inline-flex items-center gap-1 text-sm font-medium text-slate-700 whitespace-nowrap"
                  >
                    <IndianRupee className="w-3.5 h-3.5 text-emerald-700" />
                    Freight Rate
                  </label>
                  <div className="flex items-center gap-1">
                    {speechSupported && (
                      <button
                        type="button"
                        onClick={() => handleToggleVoice('rate')}
                        title="Bolkar rate bolein (e.g. '30 bag', '600 mt', '12000 fixed')"
                        className={`gd-chip-btn inline-flex items-center gap-1 px-1.5 py-0.5 text-[10px] font-semibold rounded border transition-colors ${
                          voiceField === 'rate'
                            ? 'bg-rose-600 text-white border-rose-600'
                            : 'bg-slate-100 text-slate-700 border-slate-300 hover:bg-slate-200'
                        }`}
                      >
                        {voiceField === 'rate' ? (
                          <MicOff className="w-3 h-3" />
                        ) : (
                          <Mic className="w-3 h-3" />
                        )}
                        {voiceField === 'rate' ? 'Listening...' : 'Mic'}
                      </button>
                    )}
                    <kbd className="px-1 py-0.2 text-[9px] font-mono-num bg-slate-100 text-slate-500 border border-slate-300 rounded">
                      Ctrl+Alt+A
                    </kbd>
                  </div>
                </div>
                <div className="flex flex-wrap items-stretch gap-1.5">
                  <input
                    ref={freightRateInputRef}
                    id="quick-freight-rate"
                    type="text"
                    inputMode="decimal"
                    value={quickFreightRate}
                    onChange={(e) => {
                      const cleaned = e.target.value.replace(/[^0-9.]/g, '');
                      onChangeQuickFreightRate(cleaned);
                    }}
                    onKeyDown={(e) => {
                      if (!e.ctrlKey && !e.metaKey && !e.altKey) {
                        const ch = (e.key || '').toLowerCase();
                        if (ch === 'b') {
                          e.preventDefault();
                          onChangeQuickFreightMode('PER_BAG');
                          return;
                        }
                        if (ch === 'm') {
                          e.preventDefault();
                          onChangeQuickFreightMode('PER_MT');
                          return;
                        }
                        if (ch === 'f') {
                          e.preventDefault();
                          onChangeQuickFreightMode('FIXED');
                          return;
                        }
                        if (e.key === 'Enter') {
                          e.preventDefault();
                          requestAnimationFrame(() => {
                            partiesInputRef.current?.focus();
                          });
                        }
                      }
                    }}
                    placeholder={
                      quickFreightMode === 'PER_BAG'
                        ? '₹/Bag e.g. 30'
                        : quickFreightMode === 'PER_MT'
                        ? '₹/MT e.g. 600'
                        : quickFreightMode === 'FIXED'
                        ? 'Fixed ₹ e.g. 12000'
                        : 'Rate + B / M / F'
                    }
                    className={`gd-form-input w-28 sm:w-32 px-3 py-2.5 text-sm font-mono-num font-semibold border rounded-md text-slate-900 placeholder:text-slate-400 focus:outline-none focus:ring-2 focus:ring-blue-600 focus:border-blue-600 ${
                      Number(quickFreightRate) > 0 && !quickFreightMode
                        ? 'bg-amber-50 border-amber-500 ring-1 ring-amber-400'
                        : 'bg-amber-50/40 border-slate-300'
                    }`}
                  />
                  <div className="inline-flex rounded-md border border-slate-300 bg-white overflow-hidden shrink-0">
                    {(
                      [
                        ['PER_BAG', '₹/Bag'],
                        ['PER_MT', '₹/MT'],
                        ['FIXED', 'Fixed ₹'],
                      ] as const
                    ).map(([modeId, lbl]) => (
                      <button
                        key={modeId}
                        type="button"
                        onClick={() =>
                          onChangeQuickFreightMode(quickFreightMode === modeId ? '' : modeId)
                        }
                        title={`Select ${lbl} (Shortcut while typing Rate: ${
                          modeId === 'PER_BAG' ? 'B' : modeId === 'PER_MT' ? 'M' : 'F'
                        })`}
                        className={`gd-subtab-btn px-2 py-1.5 text-[11px] font-semibold transition-colors whitespace-nowrap ${
                          quickFreightMode === modeId
                            ? 'bg-slate-900 text-white'
                            : 'text-slate-700 hover:bg-slate-100'
                        }`}
                      >
                        {lbl}
                      </button>
                    ))}
                  </div>
                </div>
                <div className="mt-1 flex flex-wrap items-center justify-between gap-1.5 text-[10px] font-mono-num leading-snug">
                  <div>
                    {Number(quickFreightRate) > 0 && !quickFreightMode ? (
                      <span className="font-semibold text-amber-700">
                        Unit chunein: B = ₹/Bag · M = ₹/MT · F = Fixed ₹
                      </span>
                    ) : liveEstimatedFreight > 0 ? (
                      <span className="font-semibold text-emerald-700">
                        Est. Freight: ₹{liveEstimatedFreight.toLocaleString()}
                        {quickFreightMode === 'PER_BAG'
                          ? ` (25kg ₹${((Number(quickFreightRate) || 0) / 2).toFixed(1).replace(/\.0$/, '')})`
                          : ''}
                      </span>
                    ) : (
                      <span className="text-slate-500">
                        Enter in Gaadi → Rate → Enter → DR Code (B/M/F unit)
                      </span>
                    )}
                  </div>
                  {(vehicleNo.trim() || livePreview.totalQty > 0 || Number(quickFreightRate) > 0) && (
                    <button
                      type="button"
                      onClick={() => void handleCopyQuickTransporterMemo()}
                      title="WhatsApp Transporter Dispatch Memo copy karein (Gaadi, Route, Stops, Bags & Freight)"
                      className="gd-chip-btn inline-flex items-center gap-1 px-2 py-0.5 rounded border border-sky-300 bg-sky-50 hover:bg-sky-100 text-sky-900 font-sans font-semibold text-[10px] whitespace-nowrap"
                    >
                      {copiedTransporterMemo ? (
                        <Check className="w-2.5 h-2.5 text-emerald-700" />
                      ) : (
                        <Copy className="w-2.5 h-2.5 text-sky-700" />
                      )}
                      {copiedTransporterMemo ? 'Memo Copied' : 'Transporter Memo'}
                    </button>
                  )}
                </div>
                {pastFreightComparison && (
                  <div className="mt-1 px-2 py-1 rounded border border-slate-200 bg-slate-50 text-[10px] flex flex-wrap items-center justify-between gap-1.5">
                    <div className="min-w-0 text-slate-700 font-mono-num leading-snug">
                      <span className="font-semibold text-slate-800">Past Rate:</span>{' '}
                      {pastFreightComparison.comparisonSummary}
                      {pastFreightComparison.deltaLabel && (
                        <span
                          className={`ml-1.5 px-1.5 py-0.2 rounded font-semibold ${
                            pastFreightComparison.deltaTone === 'warn'
                              ? 'bg-amber-100 text-amber-900 border border-amber-300'
                              : pastFreightComparison.deltaTone === 'good'
                              ? 'bg-emerald-100 text-emerald-900 border border-emerald-300'
                              : 'bg-slate-200 text-slate-800'
                          }`}
                        >
                          {pastFreightComparison.deltaLabel}
                        </span>
                      )}
                    </div>
                    {pastFreightComparison.recommendedApply &&
                      (quickFreightMode !== pastFreightComparison.recommendedApply.mode ||
                        Number(quickFreightRate) !== pastFreightComparison.recommendedApply.rate) && (
                        <button
                          type="button"
                          onClick={() => {
                            if (!pastFreightComparison.recommendedApply) return;
                            onChangeQuickFreightMode(pastFreightComparison.recommendedApply.mode);
                            onChangeQuickFreightRate(
                              String(pastFreightComparison.recommendedApply.rate)
                            );
                          }}
                          className="gd-chip-btn px-1.5 py-0.5 rounded border border-indigo-300 bg-white hover:bg-indigo-50 text-indigo-800 font-semibold font-mono-num shrink-0"
                        >
                          Apply {pastFreightComparison.recommendedApply.label}
                        </button>
                      )}
                  </div>
                )}
                {routeRateCheck?.isOverRate && (
                  <div className="mt-1 px-2 py-1 rounded border border-red-300 bg-red-50 text-red-900 text-[10px] font-semibold flex items-center gap-1">
                    <AlertTriangle className="w-3 h-3 text-red-700 shrink-0" />
                    <span>
                      Over-Rate Alert: +{routeRateCheck.overRatePct}% above route benchmark (₹
                      {routeRateCheck.benchmarkFreight.toLocaleString('en-IN')})
                    </span>
                  </div>
                )}
                {(onChangeDefaultQuickFreightMode || recentFreightPresets.length > 0) && (
                  <div className="mt-1.5 flex flex-wrap items-center gap-1 text-[10px]">
                    {onChangeDefaultQuickFreightMode && (
                      <div
                        className="inline-flex items-center gap-0.5 bg-slate-100 border border-slate-200 rounded px-1 py-0.5"
                        title="Pin Default Freight Unit — Clear button dabane par bhi nahi hatega"
                      >
                        <Pin className="w-2.5 h-2.5 text-slate-500 mr-0.5 shrink-0" />
                        <span className="text-slate-600 font-medium mr-0.5">Default:</span>
                        {(
                          [
                            ['', 'Ask'],
                            ['PER_BAG', 'Bag'],
                            ['PER_MT', 'MT'],
                            ['FIXED', 'Fix'],
                          ] as const
                        ).map(([modeId, lbl]) => {
                          const isDefault = defaultQuickFreightMode === modeId;
                          return (
                            <button
                              key={modeId || 'ASK'}
                              type="button"
                              onClick={() => onChangeDefaultQuickFreightMode(modeId)}
                              className={`gd-chip-btn px-1.5 py-0.5 rounded font-semibold transition-colors ${
                                isDefault
                                  ? 'bg-indigo-700 text-white'
                                  : 'text-slate-600 hover:bg-slate-200/80'
                              }`}
                            >
                              {lbl}
                            </button>
                          );
                        })}
                      </div>
                    )}
                    <button
                      type="button"
                      onClick={() => setSkipRateOnEnter((v) => !v)}
                      title="Hard-copy fast entry: Gaadi No me Enter dabate hi Freight Rate skip karke seedhe Parties box par jump karein"
                      className={`gd-chip-btn px-1.5 py-0.5 rounded border font-semibold transition-colors ${
                        skipRateOnEnter
                          ? 'bg-emerald-700 text-white border-emerald-700'
                          : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-100'
                      }`}
                    >
                      Skip Rate ↵: {skipRateOnEnter ? 'ON' : 'OFF'}
                    </button>
                    {recentFreightPresets.length > 0 && (
                      <div className="inline-flex flex-wrap items-center gap-1">
                        <span className="text-slate-400 font-medium ml-0.5">Recent:</span>
                        {recentFreightPresets.map((preset, idx) => {
                          const unitLbl =
                            preset.mode === 'PER_BAG'
                              ? 'Bag'
                              : preset.mode === 'PER_MT'
                              ? 'MT'
                              : 'Fix';
                          const isCur =
                            quickFreightMode === preset.mode &&
                            Number(quickFreightRate) === preset.rate;
                          return (
                            <span
                              key={`${preset.mode}-${preset.rate}`}
                              className={`inline-flex items-center rounded border font-mono-num ${
                                isCur
                                  ? 'bg-emerald-700 text-white border-emerald-700'
                                  : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
                              }`}
                            >
                              <button
                                type="button"
                                onClick={() => {
                                  onChangeQuickFreightMode(preset.mode);
                                  onChangeQuickFreightRate(String(preset.rate));
                                }}
                                title={`Apply ₹${preset.rate}/${unitLbl}`}
                                className="gd-chip-btn px-1.5 py-0.5 font-semibold"
                              >
                                ₹{preset.rate}/{unitLbl}
                              </button>
                              {onRemoveRecentFreightPreset && (
                                <button
                                  type="button"
                                  onClick={() => onRemoveRecentFreightPreset(idx)}
                                  title="Remove preset"
                                  className={`pr-1 pl-0.5 py-0.5 opacity-60 hover:opacity-100 ${
                                    isCur ? 'text-white' : 'text-slate-500'
                                  }`}
                                >
                                  ×
                                </button>
                              )}
                            </span>
                          );
                        })}
                      </div>
                    )}
                  </div>
                )}
              </div>
              )}

              {renderExcelFormRow(
                4,
                'ROUTE FILTER',
                'B5',
                'Optional',
                <div className="xl:col-span-2 min-w-0">
                <label
                  htmlFor="route-filter"
                  className="block text-sm font-medium text-slate-700 mb-1.5"
                >
                  Route (Optional)
                </label>
                <div className="flex gap-1.5">
                  <input
                    id="route-filter"
                    type="text"
                    value={routeFilter}
                    onChange={(e) => onChangeRouteFilter(e.target.value)}
                    placeholder="All routes"
                    className="gd-form-input w-full min-w-0 px-3 py-2.5 text-sm font-mono-num bg-amber-50/40 border border-slate-300 rounded-md text-slate-900 placeholder:text-slate-400 focus:outline-none focus:ring-2 focus:ring-blue-600 focus:border-blue-600"
                  />
                  {routesAvailable.length > 0 && (
                    <select
                      aria-label="Pick route"
                      value={routesAvailable.includes(routeFilter) ? routeFilter : ''}
                      onChange={(e) => onChangeRouteFilter(e.target.value)}
                      className="gd-form-input px-2 py-2.5 text-sm border border-slate-300 rounded-md bg-white text-slate-700 focus:outline-none focus:ring-2 focus:ring-blue-600"
                    >
                      <option value="">All</option>
                      {routesAvailable.map((rt) => (
                        <option key={rt} value={rt}>
                          {rt}
                        </option>
                      ))}
                    </select>
                  )}
                </div>
              </div>
              )}

              {renderExcelFormRow(
                5,
                'POS CODE',
                'B6',
                'POS Mode',
                <div className="xl:col-span-2 min-w-0">
                <label
                  htmlFor="pos-code-input"
                  className="block text-sm font-medium text-slate-700 mb-1.5 whitespace-nowrap"
                >
                  POS Code (POS)
                </label>
                <input
                  id="pos-code-input"
                  type="text"
                  value={posCode}
                  onChange={(e) => onChangePosCode(e.target.value.toUpperCase())}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter' && !e.ctrlKey && !e.metaKey && !e.altKey) {
                      e.preventDefault();
                      if (orderDatePopupEnabled && availableOrderDates.length >= 2) {
                        openOrderDatePopupNow();
                      } else {
                        partiesInputRef.current?.focus();
                      }
                    }
                  }}
                  placeholder="e.g. POS-101"
                  className={`gd-form-input w-full px-3 py-2.5 text-sm font-mono-num uppercase border rounded-md text-slate-900 placeholder:text-slate-400 focus:outline-none focus:ring-2 focus:ring-blue-600 focus:border-blue-600 ${
                    planMode === 'POS'
                      ? 'bg-sky-50 border-sky-400'
                      : 'bg-amber-50/40 border-slate-300'
                  }`}
                />
              </div>
              )}
            </div>

            {/* Compact Plan Mode + Process Date bar kept tight below POS/Vehicle */}
            {renderExcelFormRow(
              6,
              'MODE & DATE',
              'B7',
              'Plan Filter',
              <div className="space-y-1.5">
                <div className="flex flex-wrap items-center justify-between gap-2 pt-0.5">
              <div className="flex flex-wrap items-center gap-1.5">
                {(
                  [
                    { id: 'ALL', label: 'All / Auto', active: 'bg-slate-900 text-white border-slate-900' },
                    { id: 'STANDARD', label: 'Standard', active: 'bg-blue-700 text-white border-blue-700' },
                    { id: 'POS', label: 'POS + DR', active: 'bg-sky-700 text-white border-sky-700' },
                    { id: 'OPEN_MARKET', label: 'Open Mkt', active: 'bg-emerald-700 text-white border-emerald-700' },
                    { id: 'SELF_PICKUP', label: 'Self Pickup', active: 'bg-teal-700 text-white border-teal-700' },
                  ] as const
                ).map((opt) => (
                  <button
                    key={opt.id}
                    type="button"
                    onClick={() => onChangePlanMode(opt.id)}
                    className={`gd-chip-btn px-2.5 py-1 text-[11px] font-semibold rounded border transition-colors ${
                      planMode === opt.id
                        ? opt.active
                        : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
                    }`}
                  >
                    {opt.label}
                  </button>
                ))}
              </div>

              {onChangeQuickDemandDate && (
                <div className="flex flex-wrap items-center gap-1.5 text-[11px]">
                  <Calendar className="w-3.5 h-3.5 text-slate-500 shrink-0" />
                  <input
                    id="quick-demand-date"
                    type="date"
                    value={quickDemandDate || todayIso}
                    onChange={(e) => {
                      const val = e.target.value.trim();
                      onChangeQuickDemandDate(!val || val === todayIso ? '' : val);
                    }}
                    className={`gd-form-input px-2 py-0.5 text-[11px] font-mono-num font-semibold rounded border focus:outline-none focus:ring-1 focus:ring-blue-600 ${
                      activePlanDateIso !== todayIso
                        ? 'bg-amber-50 border-amber-400 text-amber-950'
                        : 'bg-white border-slate-300 text-slate-800'
                    }`}
                  />
                  <button
                    type="button"
                    onClick={() => onChangeQuickDemandDate('')}
                    className={`gd-chip-btn px-1.5 py-0.5 rounded border text-[10px] font-semibold ${
                      activePlanDateIso === todayIso
                        ? 'bg-slate-900 text-white border-slate-900'
                        : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-100'
                    }`}
                  >
                    Today
                  </button>
                  <button
                    type="button"
                    onClick={() => onChangeQuickDemandDate(tomorrowIso)}
                    className={`gd-chip-btn px-1.5 py-0.5 rounded border text-[10px] font-semibold ${
                      activePlanDateIso === tomorrowIso
                        ? 'bg-sky-700 text-white border-sky-700'
                        : 'bg-white text-slate-700 border-slate-300 hover:bg-sky-100'
                    }`}
                  >
                    Tomorrow
                  </button>
                  <button
                    type="button"
                    onClick={() => onChangeQuickDemandDate(yesterdayIso)}
                    className={`gd-chip-btn px-1.5 py-0.5 rounded border text-[10px] font-semibold ${
                      activePlanDateIso === yesterdayIso
                        ? 'bg-amber-700 text-white border-amber-700'
                        : 'bg-white text-slate-700 border-slate-300 hover:bg-amber-100'
                    }`}
                  >
                    Yesterday
                  </button>
                </div>
              )}
            </div>

            {onChangeQuickDemandDate && activePlanDateIso !== todayIso && (
              <div
                className={`rounded-md border px-3 py-1.5 flex flex-wrap items-center justify-between gap-2 text-[11px] ${
                  activePlanDateIso > todayIso
                    ? 'bg-sky-50 border-sky-300 text-sky-950'
                    : 'bg-amber-50 border-amber-300 text-amber-950'
                }`}
              >
                <span className="font-semibold">
                  {activePlanDateIso > todayIso ? 'KAL / NEXT-DAY PLANNING:' : 'BACKDATE MODE:'}{' '}
                  <strong className="font-mono-num">{formatDisplayDate(activePlanDateIso)}</strong>{' '}
                  ka Archived Qty ({metrics.selectedDateArchivedQty.toLocaleString()}b) Aaj ({metrics.todayArchivedQty.toLocaleString()}b) se alag rahega
                </span>
                <button
                  type="button"
                  onClick={() => onChangeQuickDemandDate('')}
                  className="underline font-semibold"
                >
                  Reset Today
                </button>
              </div>
            )}
              </div>
            )}

            {renderExcelFormRow(
              7,
              'PARTIES (DR/AG)',
              'B8',
              'Ctrl+Alt+Z',
              <div>
              <div className="flex flex-wrap items-center justify-between gap-2 mb-1.5">
                <div className="flex flex-wrap items-center gap-2">
                  <label
                    htmlFor="parties-sequence"
                    className="block text-sm font-medium text-slate-700"
                  >
                    Parties (Exact Typed Order)
                  </label>
                  <kbd className="px-1 py-0.2 text-[9px] font-mono-num bg-slate-100 text-slate-500 border border-slate-300 rounded">
                    Ctrl+Alt+Z
                  </kbd>
                  <button
                    type="button"
                    onClick={() => setOrderDatePopupEnabled((v) => !v)}
                    title="DR Code / POS Code ke ek se zyada Order Dates hone par Date Selection Popup auto-open ON/OFF karein"
                    className={`gd-chip-btn inline-flex items-center gap-1 px-2 py-0.5 text-[10px] font-semibold rounded border transition-colors whitespace-nowrap ${
                      orderDatePopupEnabled
                        ? 'bg-indigo-700 text-white border-indigo-700'
                        : 'bg-white text-slate-600 border-slate-300 hover:bg-slate-50'
                    }`}
                  >
                    <Calendar className="w-3 h-3" />
                    Date Popup: {orderDatePopupEnabled ? 'ON' : 'OFF'}
                  </button>
                </div>
                <div className="flex items-center gap-2">
                  {speechSupported && (
                    <button
                      type="button"
                      onClick={() => handleToggleVoice('parties')}
                      title="Bolkar AG / DR / POS code sequence bolein (e.g. '81 14 205')"
                      className={`gd-chip-btn inline-flex items-center gap-1 px-2 py-0.5 text-[10px] font-semibold rounded border transition-colors ${
                        voiceField === 'parties'
                          ? 'bg-rose-600 text-white border-rose-600'
                          : 'bg-slate-100 text-slate-700 border-slate-300 hover:bg-slate-200'
                      }`}
                    >
                      {voiceField === 'parties' ? (
                        <MicOff className="w-3 h-3" />
                      ) : (
                        <Mic className="w-3 h-3" />
                      )}
                      {voiceField === 'parties' ? 'Listening...' : 'Voice Input'}
                    </button>
                  )}
                  <span className="text-xs text-slate-500 font-mono-num">
                    {typedTokens.length} {typedTokens.length === 1 ? 'token' : 'tokens'} queued
                  </span>
                  {rawParties.trim() && (
                    <button
                      type="button"
                      onClick={() => {
                        onChangeRawParties('');
                        partiesInputRef.current?.focus();
                      }}
                      title="Clear queued party codes"
                      className="gd-chip-btn inline-flex items-center gap-1 px-2 py-0.5 text-[10px] font-semibold text-red-700 bg-red-50 hover:bg-red-100 border border-red-200 rounded transition-colors"
                    >
                      <Trash2 className="w-3 h-3" />
                      Clear Parties
                    </button>
                  )}
                </div>
              </div>

              {(milkRunTemplates.length > 0 || routesAvailable.length > 0) && (
                <div className="mb-2 space-y-1.5">
                  {milkRunTemplates.length > 0 && (
                    <div className="flex flex-wrap items-center gap-1.5 text-[11px]">
                      <span className="font-semibold text-indigo-800">1-Click Beats:</span>
                      {milkRunTemplates.slice(0, 8).map((tpl) => (
                        <button
                          key={tpl.id}
                          type="button"
                          onClick={() => {
                            if (onApplyMilkRunTemplate) {
                              onApplyMilkRunTemplate(tpl);
                            } else {
                              if (tpl.vehicleNo) applyFullVehicle(tpl.vehicleNo, tpl.capacityMt, tpl.maxBags);
                              if (tpl.route && tpl.route !== 'ALL') onChangeRouteFilter(tpl.route);
                              onChangeRawParties(tpl.partyTokens.join(' '));
                            }
                          }}
                          title={`Load Beat: ${tpl.name} (${tpl.partyTokens.length} parties${
                            tpl.vehicleNo ? ` · ${tpl.vehicleNo}` : ''
                          })`}
                          className="gd-chip-btn px-2 py-0.5 rounded bg-indigo-50 hover:bg-indigo-100 text-indigo-900 border border-indigo-200 font-medium transition-colors"
                        >
                          {tpl.name}
                          {tpl.vehicleNo ? ` · ${tpl.vehicleNo}` : ''}
                          <span className="ml-1 font-mono-num text-indigo-700">
                            ({tpl.partyTokens.length})
                          </span>
                        </button>
                      ))}
                    </div>
                  )}
                  {routesAvailable.length > 0 && (
                    <div className="flex flex-wrap items-center gap-1 text-[10px]">
                      <span className="font-semibold text-slate-500 mr-0.5">Quick Routes:</span>
                      <button
                        type="button"
                        onClick={() => onChangeRouteFilter('')}
                        className={`gd-chip-btn px-1.5 py-0.5 rounded border font-mono-num ${
                          !routeFilter.trim()
                            ? 'bg-slate-900 text-white border-slate-900'
                            : 'bg-white text-slate-600 border-slate-300 hover:bg-slate-50'
                        }`}
                      >
                        All
                      </button>
                      {routesAvailable.slice(0, 10).map((rt) => (
                        <button
                          key={rt}
                          type="button"
                          onClick={() =>
                            onChangeRouteFilter(routeFilter.trim() === rt ? '' : rt)
                          }
                          className={`gd-chip-btn px-1.5 py-0.5 rounded border font-mono-num transition-colors ${
                            routeFilter.trim() === rt
                              ? 'bg-blue-700 text-white border-blue-700 font-semibold'
                              : 'bg-slate-50 text-slate-700 border-slate-300 hover:bg-blue-50 hover:text-blue-800'
                          }`}
                        >
                          {rt}
                        </button>
                      ))}
                    </div>
                  )}
                </div>
              )}

              <textarea
                ref={partiesInputRef}
                id="parties-sequence"
                rows={3}
                style={{ height: `${qiAdjust.partiesBoxHeightPx}px` }}
                value={rawParties}
                onChange={(e) => onChangeRawParties(e.target.value)}
                onKeyDown={(e) => {
                  if (e.key === 'F2' || (e.altKey && (e.key || '').toLowerCase() === 'q')) {
                    if (activeOrderLines.length > 0) {
                      e.preventDefault();
                      focusSkuQtyInput();
                    }
                  }
                }}
                placeholder="e.g. 81 14 205 · Ya inline SKU cut: 81(DP=30,BGF=20) 14(-MK) 205=80 · F2 = Edit SKU Qtys"
                className="gd-form-input w-full px-3.5 py-2.5 text-sm font-mono-num bg-amber-50/40 border border-slate-300 rounded-md text-slate-900 placeholder:text-slate-400 focus:outline-none focus:ring-2 focus:ring-blue-600 focus:border-blue-600 resize-y"
              />
              <div
                role="separator"
                title="Drag bottom border to resize Parties / DR Code box height (double-click to reset)"
                onMouseDown={(e) => {
                  e.preventDefault();
                  startVerticalDrag(e.clientY, qiAdjust.partiesBoxHeightPx, 54, 320, 'partiesBoxHeightPx');
                }}
                onDoubleClick={() => updateQiAdjust({ partiesBoxHeightPx: 84 })}
                className="h-2 -mt-0.5 flex items-center justify-center cursor-row-resize group select-none"
              >
                <span className="w-10 h-0.5 rounded bg-slate-300 group-hover:bg-[#217346] transition-colors" />
              </div>
              {activeOrderLines.length > 0 && (
                <div className="mt-1.5 px-2 py-1.5 rounded border border-blue-200 bg-blue-50/60 flex flex-wrap items-center gap-1.5 text-[11px]">
                  <button
                    type="button"
                    onClick={() => focusSkuQtyInput()}
                    title="Press F2 ya Alt+Q karke keyboard se SKU Qtys edit karein (Enter = Next SKU, 0 = Skip)"
                    className="inline-flex items-center gap-1 px-1.5 py-0.5 rounded bg-blue-700 hover:bg-blue-800 text-white font-semibold text-[10px] shrink-0"
                  >
                    <kbd className="font-mono-num">F2</kbd>
                    Edit SKUs ({activeOrderLines.length})
                  </button>
                  {activeOrderLines.slice(0, 12).map((ln) => {
                    const shortLbl =
                      getMaterialShortLabel(ln.materialCode, shortNameAliases) ||
                      ln.productDescription.replace(/\b\d+\s*KG\b/i, '').trim().slice(0, 10);
                    const isMod = !ln.included || ln.effectiveQty !== ln.maxAvailQty;
                    return (
                      <button
                        key={`chip_${ln.lineId}`}
                        type="button"
                        tabIndex={-1}
                        onClick={() => focusSkuQtyInput(ln.lineId)}
                        title={`${ln.partyName} — ${ln.productDescription} (${ln.materialCode}) · Click to edit Qty`}
                        className={`px-1.5 py-0.5 rounded border font-mono-num text-[10px] font-semibold transition-colors ${
                          !ln.included
                            ? 'bg-slate-100 border-slate-300 text-slate-400 line-through'
                            : isMod
                            ? 'bg-amber-100 border-amber-400 text-amber-950'
                            : 'bg-white border-slate-300 text-slate-800 hover:border-blue-500 hover:text-blue-800'
                        }`}
                      >
                        {shortLbl}:{ln.included ? ln.effectiveQty : 0}
                      </button>
                    );
                  })}
                  {activeOrderLines.length > 12 && (
                    <span className="text-[10px] text-slate-500 font-mono-num">
                      +{activeOrderLines.length - 12} more
                    </span>
                  )}
                </div>
              )}
              <div className="mt-1 text-[10px] text-slate-500 flex flex-wrap items-center gap-x-3 gap-y-0.5">
                <span>
                  <strong className="text-slate-700">Keyboard Flow:</strong>{' '}
                  <kbd className="px-1 bg-slate-100 border border-slate-300 rounded font-mono-num">F2</kbd> SKU Qty{' '}
                  · <code className="font-mono-num bg-slate-100 px-1 rounded text-slate-800">81(DP=30,BGF=20)</code>{' '}
                  · <code className="font-mono-num bg-slate-100 px-1 rounded text-slate-800">81(-MK)</code>{' '}
                  · <code className="font-mono-num bg-slate-100 px-1 rounded text-slate-800">81=100</code>
                </span>
              </div>
              {aliasExpandPreview && (
                <div className="mt-1.5 flex flex-wrap items-center justify-between gap-2 rounded border border-indigo-200 bg-indigo-50/80 px-2.5 py-1.5 text-[11px]">
                  <span className="text-indigo-950 font-mono-num truncate">
                    Nickname Match → <strong>{aliasExpandPreview}</strong>
                  </span>
                  <button
                    type="button"
                    onClick={() => onChangeRawParties(aliasExpandPreview)}
                    className="px-2 py-0.5 rounded bg-indigo-700 hover:bg-indigo-800 text-white font-semibold text-[10px] shrink-0"
                  >
                    Convert to DR Codes
                  </button>
                </div>
              )}
              {(availableOrderDates.length > 0 || tokenOrderDateGroups.length > 0) && (
                <div
                  className={`mt-2 rounded-md border px-3 py-2 text-xs ${
                    hasAnyMultiDates || selectedOrderDates.length > 0 || activeTokenDateFilterCount > 0
                      ? 'bg-indigo-50/80 border-indigo-200'
                      : 'bg-slate-50 border-slate-200'
                  }`}
                >
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <span className="inline-flex items-center gap-1.5 font-semibold text-slate-800">
                      <Calendar className="w-3.5 h-3.5 text-indigo-700" />
                      {isPerPartyDateMode
                        ? `Party / POS-wise Independent Date Selection (${tokenOrderDateGroups.length} parties)`
                        : availableOrderDates.length >= 2
                        ? `Multiple Order Dates Found (${availableOrderDates.length}) — Date Filter:`
                        : `Order Date:`}
                    </span>
                    <div className="flex flex-wrap items-center gap-2">
                      {hasAnyMultiDates && (
                        <button
                          type="button"
                          onClick={openOrderDatePopupNow}
                          className="inline-flex items-center gap-1 px-2 py-0.5 rounded border border-indigo-300 bg-white hover:bg-indigo-100 text-[11px] font-semibold text-indigo-800 transition-colors"
                        >
                          <Calendar className="w-3 h-3" />
                          Choose in Popup
                        </button>
                      )}
                      {(selectedOrderDates.length > 0 || activeTokenDateFilterCount > 0) && (
                        <button
                          type="button"
                          onClick={() => {
                            onChangeSelectedOrderDates([]);
                            onChangeTokenOrderDates?.({});
                          }}
                          className="text-[11px] font-semibold text-indigo-700 hover:underline"
                        >
                          Reset All Dates
                        </button>
                      )}
                    </div>
                  </div>

                  {isPerPartyDateMode ? (
                    <div className="mt-2 space-y-1.5">
                      {tokenOrderDateGroups.map((grp) => {
                        const selDates = tokenOrderDates[grp.tokenKey] || [];
                        return (
                          <div
                            key={grp.tokenKey}
                            className="bg-white border border-indigo-200/80 rounded px-2.5 py-1.5 flex flex-wrap items-center justify-between gap-2"
                          >
                            <div className="min-w-0 flex items-center gap-1.5 text-[11px]">
                              <span
                                className={`px-1.5 py-0.5 rounded font-mono-num font-bold ${
                                  grp.isPos
                                    ? 'bg-sky-100 text-sky-900 border border-sky-300'
                                    : 'bg-slate-100 text-slate-900 border border-slate-300'
                                }`}
                              >
                                {grp.isPos ? 'POS' : 'DR'} {grp.rawToken}
                              </span>
                              <span className="font-medium text-slate-800 truncate max-w-[200px]">
                                {grp.displayLabel}
                              </span>
                              <span className="font-mono-num text-slate-500">
                                ({grp.totalBags}b)
                              </span>
                            </div>
                            <div className="flex flex-wrap items-center gap-1">
                              {grp.dates.length >= 2 && (
                                <button
                                  type="button"
                                  onClick={() => {
                                    if (!onChangeTokenOrderDates) return;
                                    const next = { ...tokenOrderDates };
                                    delete next[grp.tokenKey];
                                    onChangeTokenOrderDates(next);
                                  }}
                                  className={`gd-chip-btn px-2 py-0.5 rounded border text-[10px] font-semibold whitespace-nowrap ${
                                    selDates.length === 0
                                      ? 'bg-slate-900 text-white border-slate-900'
                                      : 'bg-slate-50 text-slate-700 border-slate-300 hover:bg-slate-100'
                                  }`}
                                >
                                  All Dates ({grp.totalBags}b)
                                </button>
                              )}
                              {grp.dates.map((dt) => {
                                const active = selDates.includes(dt.dateIso);
                                return (
                                  <button
                                    key={`${grp.tokenKey}_${dt.dateIso}`}
                                    type="button"
                                    onClick={() => handleToggleTokenDate(grp.tokenKey, dt.dateIso)}
                                    title={`${grp.displayLabel} — ${dt.label}: ${dt.orderCount} SO(s) · ${dt.totalBags} bags · ${dt.totalMt.toFixed(2)} MT`}
                                    className={`gd-chip-btn px-2 py-0.5 rounded border text-[10px] font-mono-num font-semibold whitespace-nowrap transition-colors ${
                                      active
                                        ? 'bg-indigo-700 text-white border-indigo-700'
                                        : 'bg-white text-slate-800 border-indigo-200 hover:bg-indigo-100'
                                    }`}
                                  >
                                    {dt.label} · {dt.totalBags}b
                                  </button>
                                );
                              })}
                            </div>
                          </div>
                        );
                      })}
                      <p className="text-[10px] text-indigo-900">
                        Har POS ya DR party ki date alag chuni ja sakti hai — ek party ki date chunne se doosri party ka order nahi hatega.
                      </p>
                    </div>
                  ) : (
                    <div className="mt-1.5 flex flex-wrap items-center gap-1.5">
                      {availableOrderDates.length >= 2 && (
                        <button
                          type="button"
                          onClick={() => {
                            onChangeSelectedOrderDates([]);
                            onChangeTokenOrderDates?.({});
                          }}
                          className={`gd-chip-btn px-2 py-1 rounded border text-[11px] font-semibold transition-colors whitespace-nowrap ${
                            selectedOrderDates.length === 0 && activeTokenDateFilterCount === 0
                              ? 'bg-slate-900 text-white border-slate-900'
                              : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-100'
                          }`}
                        >
                          All Dates ({availableOrderDates.reduce((s, d) => s + d.totalBags, 0)} bags)
                        </button>
                      )}
                      {availableOrderDates.map((dt) => {
                        const active = selectedOrderDates.includes(dt.dateIso);
                        return (
                          <button
                            key={dt.dateIso}
                            type="button"
                            onClick={() => {
                              if (availableOrderDates.length === 1 && !active) return;
                              const next = active
                                ? selectedOrderDates.filter((x) => x !== dt.dateIso)
                                : [...selectedOrderDates, dt.dateIso];
                              onChangeSelectedOrderDates(next);
                            }}
                            title={`${dt.label}: ${dt.orderCount} SO(s) · ${dt.totalBags} bags · ${dt.totalMt.toFixed(2)} MT`}
                            className={`gd-chip-btn px-2 py-1 rounded border text-[11px] font-mono-num font-semibold transition-colors whitespace-nowrap ${
                              active
                                ? 'bg-indigo-700 text-white border-indigo-700'
                                : availableOrderDates.length >= 2
                                ? 'bg-white text-slate-800 border-indigo-200 hover:bg-indigo-100'
                                : 'bg-white text-slate-700 border-slate-300'
                            }`}
                          >
                            {dt.label} · {dt.totalBags}b ({dt.totalMt.toFixed(1)}T)
                          </button>
                        );
                      })}
                    </div>
                  )}
                </div>
              )}
              {livePartySuggestions.length > 0 && (
                <div className="mt-1.5 flex flex-wrap items-center gap-1.5 text-[11px]">
                  <span className="font-semibold text-blue-800">
                    Suggestions ({tailPartyQuery}):
                  </span>
                  {livePartySuggestions.map((ps) => (
                    <button
                      key={ps.key}
                      type="button"
                      onClick={() => {
                        const updated = rawParties.replace(/([^\s,;]+)$/, `${ps.insertToken} `);
                        onChangeRawParties(updated);
                        if (ps.defaultVehicleNo && !vehicleNo.trim()) {
                          onChangeVehicleNo(ps.defaultVehicleNo);
                          const hit = vehicleDirectory.find(
                            (v) => v.vehicleNo.toUpperCase() === ps.defaultVehicleNo!.toUpperCase()
                          );
                          if (hit) {
                            if (hit.defaultCapacityMt > 0) setQuickCapMt(hit.defaultCapacityMt);
                            if (hit.maxBags > 0) setQuickMaxBags(hit.maxBags);
                          }
                        }
                      }}
                      title={`${ps.partyName} · DR ${ps.drCode || '—'}${
                        ps.route ? ` · ${ps.route}` : ''
                      }${ps.defaultVehicleNo ? ` · Default Truck: ${ps.defaultVehicleNo}` : ''}${
                        ps.pendingQty > 0 ? ` · Pending ${ps.pendingQty}` : ''
                      }`}
                      className={`gd-chip-btn px-2 py-0.5 rounded border text-left transition-colors ${
                        ps.creditBlocked || ps.overdueDays > 0
                          ? 'bg-rose-50 border-rose-300 text-rose-900 hover:bg-rose-100'
                          : 'bg-blue-50/80 border-blue-200 text-blue-950 hover:bg-blue-100'
                      }`}
                    >
                      <span className="font-mono-num font-bold">+ {ps.insertToken}</span>
                      {(() => {
                        const nick = getPartyShortLabel(ps.drCode || ps.insertToken, ps.agNo, shortNameAliases);
                        return nick ? (
                          <span className="ml-1 px-1 py-0.2 rounded bg-violet-100 border border-violet-300 text-violet-900 font-mono-num font-bold text-[10px]">
                            {nick}
                          </span>
                        ) : null;
                      })()}
                      {ps.drCode && ps.drCode !== ps.insertToken ? (
                        <span className="font-mono-num text-slate-500"> · {ps.drCode}</span>
                      ) : null}
                      <span className="font-medium"> · {ps.partyName.slice(0, 22)}</span>
                      {ps.route ? <span className="text-slate-500"> ({ps.route})</span> : null}
                      {ps.pendingQty > 0 ? (
                        <span className="font-mono-num font-semibold text-emerald-700">
                          {' '}· Q:{ps.pendingQty}
                        </span>
                      ) : null}
                      {(ps.creditBlocked || ps.overdueDays > 0) && (
                        <span className="ml-1 px-1 rounded bg-rose-700 text-white text-[9px] font-bold">
                          CREDIT
                        </span>
                      )}
                    </button>
                  ))}
                </div>
              )}
              <p className="text-xs text-slate-500 mt-1.5">
                Exact matching active: typing <span className="font-mono-num text-slate-700">81</span>{' '}
                matches only Agency 81 (never 815 or 181). Import file ka <strong>Column AA (DR / POS)</strong> bhi auto-match hota hai — <span className="font-mono-num text-slate-700">POS1717</span> yahan ya POS Code box mein daal sakte hain.
              </p>

              {blockedDiagnostics.length > 0 && (
                <div className="mt-2.5 p-3 bg-amber-50/90 border border-amber-300 rounded-md space-y-2 text-xs">
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <div className="inline-flex items-center gap-1.5 font-semibold text-amber-950">
                      <AlertTriangle className="w-3.5 h-3.5 text-amber-700 shrink-0" />
                      <span>
                        Order Check Alert: {blockedDiagnostics.length} code(s) demand me nahi aa rahe
                      </span>
                    </div>
                    {blockedDiagnostics.some((d) => d.status === 'FILTERED_OUT') && (
                      <div className="flex items-center gap-1.5">
                        {routeFilter.trim() && (
                          <button
                            type="button"
                            onClick={() => onChangeRouteFilter('')}
                            className="gd-chip-btn px-2 py-0.5 text-[11px] font-semibold bg-white border border-amber-400 text-amber-950 hover:bg-amber-100 rounded"
                          >
                            Clear Route Filter ({routeFilter})
                          </button>
                        )}
                        {planMode !== 'ALL' && (
                          <button
                            type="button"
                            onClick={() => onChangePlanMode('ALL')}
                            className="gd-chip-btn px-2 py-0.5 text-[11px] font-semibold bg-white border border-amber-400 text-amber-950 hover:bg-amber-100 rounded"
                          >
                            Switch Mode to Auto
                          </button>
                        )}
                      </div>
                    )}
                  </div>
                  <div className="divide-y divide-amber-200/80 bg-white border border-amber-200 rounded">
                    {blockedDiagnostics.map((diag, idx) => (
                      <div
                        key={`${diag.token}_${idx}`}
                        className="px-2.5 py-2 flex flex-wrap items-center justify-between gap-2"
                      >
                        <div className="min-w-0 space-y-0.5">
                          <div className="flex flex-wrap items-center gap-1.5">
                            <span className="font-mono-num font-bold text-slate-900">
                              {diag.token}
                            </span>
                            <span
                              className={`px-1.5 py-0.2 rounded text-[10px] font-bold uppercase ${
                                diag.status === 'NOT_FOUND'
                                  ? 'bg-red-100 text-red-900 border border-red-300'
                                  : diag.status === 'ALREADY_PLANNED'
                                  ? 'bg-slate-200 text-slate-800 border border-slate-300'
                                  : 'bg-sky-100 text-sky-900 border border-sky-300'
                              }`}
                            >
                              {diag.status === 'NOT_FOUND'
                                ? 'Order Not Found'
                                : diag.status === 'ALREADY_PLANNED'
                                ? 'Already Planned'
                                : 'Hidden by Filter'}
                            </span>
                            {diag.matchedPartyName && (
                              <span className="font-medium text-slate-800 truncate">
                                {diag.matchedPartyName}
                              </span>
                            )}
                            {diag.matchedDrCode && (
                              <span className="font-mono-num text-[11px] text-slate-500">
                                ({diag.matchedDrCode})
                              </span>
                            )}
                            {diag.matchedSalesOrders.length > 0 && (
                              <span className="font-mono-num text-[11px] text-slate-600">
                                · SO: {diag.matchedSalesOrders.slice(0, 2).join(', ')}
                              </span>
                            )}
                            {diag.matchedOrderDates.length > 0 && (
                              <span className="font-mono-num text-[11px] text-slate-500">
                                ({diag.matchedOrderDates[0]})
                              </span>
                            )}
                          </div>
                          <div className="text-[11px] text-slate-600">
                            {diag.blockedReasons.join(' · ')}
                          </div>
                        </div>
                        <div className="flex items-center gap-1.5 shrink-0">
                          {diag.status === 'FILTERED_OUT' && diag.matchedRoute && routeFilter.trim() && (
                            <button
                              type="button"
                              onClick={() => onChangeRouteFilter('')}
                              className="px-2 py-1 text-[11px] font-semibold bg-sky-50 hover:bg-sky-100 text-sky-900 border border-sky-300 rounded"
                            >
                              Show Route {diag.matchedRoute}
                            </button>
                          )}
                          <button
                            type="button"
                            onClick={() => onOpenManualDemand(diag.token)}
                            className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold text-white bg-indigo-700 hover:bg-indigo-800 rounded"
                          >
                            <FilePlus2 className="w-3 h-3" />
                            Add {diag.token} Manually
                          </button>
                        </div>
                      </div>
                    ))}
                  </div>
                </div>
              )}

              {lastUnmatchedTokens.length > 0 && blockedDiagnostics.length === 0 && (
                <div className="mt-2.5 p-3 bg-indigo-50 border border-indigo-200 rounded-md flex flex-wrap items-center justify-between gap-2 text-xs">
                  <div className="text-indigo-950">
                    <strong>Pending Order Not Found:</strong>{' '}
                    <span className="font-mono-num font-semibold">
                      {lastUnmatchedTokens.join(', ')}
                    </span>{' '}
                    — add DR Code, Agency, Order No &amp; Product Code manually.
                  </div>
                  <div className="flex flex-wrap items-center gap-1.5">
                    {lastUnmatchedTokens.slice(0, 4).map((tok) => (
                      <button
                        key={tok}
                        type="button"
                        onClick={() => onOpenManualDemand(tok)}
                        className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold text-white bg-indigo-700 hover:bg-indigo-800 rounded"
                      >
                        <FilePlus2 className="w-3 h-3" />
                        Add {tok} Manually
                      </button>
                    ))}
                  </div>
                </div>
              )}
            </div>
            )}
            </div>
          </div>

          {/* Primary Action Footer */}
          <div className="pt-4 mt-4 border-t border-slate-100 flex flex-wrap items-center justify-between gap-2.5">
            <div className="flex flex-wrap items-center gap-2 max-w-full">
              <button
                type="button"
                onClick={() => onGenerateDemand()}
                title="Shortcut: Ctrl+Enter or Alt+G"
                className="gd-ui-btn inline-flex items-center justify-center gap-2 px-4 py-2 text-sm font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md transition-colors sm:whitespace-nowrap max-w-full focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-offset-2 focus-visible:ring-blue-600"
              >
                <Play className="w-4 h-4 shrink-0" />
                <span>
                  {!isPopupMode && mainQuickAfterCreateAction === 'stay_draft'
                    ? '1. Create & Stay Draft'
                    : '1. Generate & View Demand'}
                </span>
                <kbd className="px-1.5 py-0.5 text-[10px] font-mono-num bg-blue-800/80 text-blue-100 border border-blue-500 rounded">
                  Ctrl+↵
                </kbd>
              </button>

              {!isPopupMode && onChangeMainQuickAfterCreateAction && (
                <div
                  className="inline-flex items-center rounded-md border border-slate-300 bg-slate-100 p-0.5 text-[11px] font-semibold"
                  title="Ctrl+Enter / Create dabane par seedhe Demand View khule ya Draft par rukein"
                >
                  <button
                    type="button"
                    onClick={() => onChangeMainQuickAfterCreateAction('open_demand')}
                    className={`px-2 py-1 rounded transition-colors whitespace-nowrap ${
                      mainQuickAfterCreateAction === 'open_demand'
                        ? 'bg-blue-700 text-white shadow-xs'
                        : 'text-slate-700 hover:text-slate-900'
                    }`}
                  >
                    Open Demand View
                  </button>
                  <button
                    type="button"
                    onClick={() => onChangeMainQuickAfterCreateAction('stay_draft')}
                    className={`px-2 py-1 rounded transition-colors whitespace-nowrap ${
                      mainQuickAfterCreateAction === 'stay_draft'
                        ? 'bg-emerald-700 text-white shadow-xs'
                        : 'text-slate-700 hover:text-slate-900'
                    }`}
                  >
                    Stay on Draft
                  </button>
                </div>
              )}

              {onToggleRapidNextTruckMode && !onChangeMainQuickAfterCreateAction && (
                <button
                  type="button"
                  onClick={onToggleRapidNextTruckMode}
                  title="40-50 gaadi lagatar banane ke liye: Create dabate hi form clear hokar cursor agle Gaadi No par chala jayega (Demand View par nahi bhatkega)"
                  className={`gd-chip-btn inline-flex items-center gap-1.5 px-2.5 py-2 text-xs font-semibold rounded-md border transition-colors ${
                    rapidNextTruckMode
                      ? 'bg-emerald-700 text-white border-emerald-700 hover:bg-emerald-800'
                      : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
                  }`}
                >
                  <Zap className="w-3.5 h-3.5 shrink-0" />
                  <span>Rapid Auto-Next: {rapidNextTruckMode ? 'ON' : 'OFF'}</span>
                </button>
              )}

              <button
                type="button"
                onClick={() => onOpenManualDemand()}
                title="Shortcut: Alt+M"
                className="gd-ui-btn inline-flex items-center justify-center gap-1.5 px-3 py-2 text-xs font-semibold text-indigo-800 bg-indigo-50 border border-indigo-300 hover:bg-indigo-100 rounded-md transition-colors sm:whitespace-nowrap max-w-full"
              >
                <FilePlus2 className="w-4 h-4 text-indigo-700 shrink-0" />
                <span>Manual Entry</span>
                <kbd className="px-1 py-0.5 text-[10px] font-mono-num bg-white/80 text-indigo-900 border border-indigo-200 rounded">
                  Alt+M
                </kbd>
              </button>

              <button
                type="button"
                onClick={onOpenManualExcelUpload}
                title="Shortcut: Alt+X"
                className="gd-ui-btn inline-flex items-center justify-center gap-1.5 px-3 py-2 text-xs font-semibold text-teal-800 bg-teal-50 border border-teal-300 hover:bg-teal-100 rounded-md transition-colors sm:whitespace-nowrap max-w-full"
              >
                <FileSpreadsheet className="w-4 h-4 text-teal-700 shrink-0" />
                <span>Manual Excel</span>
                <kbd className="px-1 py-0.5 text-[10px] font-mono-num bg-white/80 text-teal-900 border border-teal-200 rounded">
                  Alt+X
                </kbd>
              </button>

              {onOpenPasteVa05 && (
                <button
                  type="button"
                  onClick={onOpenPasteVa05}
                  title="SAP VA05 se 1-20 nayi rows Ctrl+C karke seedhe paste & merge karein (bina full file upload kiye)"
                  className="gd-ui-btn inline-flex items-center justify-center gap-1.5 px-3 py-2 text-xs font-semibold text-blue-900 bg-blue-50 border border-blue-300 hover:bg-blue-100 rounded-md transition-colors sm:whitespace-nowrap max-w-full"
                >
                  <ClipboardPaste className="w-4 h-4 text-blue-700 shrink-0" />
                  <span>Paste VA05 Rows</span>
                </button>
              )}
            </div>

            <div className="flex flex-wrap items-center gap-2 max-w-full">
              <button
                type="button"
                onClick={onOpenExcelMacroModal}
                title="Shortcut: Alt+Shift+V"
                className="gd-ui-btn inline-flex items-center justify-center gap-1.5 px-3 py-2 text-xs font-semibold text-teal-800 bg-teal-50 border border-teal-300 hover:bg-teal-100 rounded-md transition-colors sm:whitespace-nowrap max-w-full"
              >
                <Code2 className="w-4 h-4 text-teal-700 shrink-0" />
                <span>Macro Kit</span>
                <kbd className="px-1 py-0.5 text-[10px] font-mono-num bg-white/80 text-teal-900 border border-teal-200 rounded">
                  Alt+⇧+V
                </kbd>
              </button>
              <button
                type="button"
                onClick={onExportWorkbook}
                title="Shortcut: Alt+E"
                className="gd-ui-btn inline-flex items-center justify-center gap-1.5 px-3 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md transition-colors sm:whitespace-nowrap max-w-full"
              >
                <FileSpreadsheet className="w-4 h-4 text-emerald-700 shrink-0" />
                <span>Export .xlsx</span>
                <kbd className="px-1 py-0.5 text-[10px] font-mono-num bg-slate-100 text-slate-700 border border-slate-300 rounded">
                  Alt+E
                </kbd>
              </button>
            </div>
          </div>
        </section>

        {/* Draggable Excel Pane Splitter (Left Entry Form <-> Right SKU Table) */}
        {orderSkuInspectorEnabled && (
          <div
            role="separator"
            aria-orientation="vertical"
            title="Drag left/right to resize Quick Input Form vs SKU Table width (double-click to reset)"
            onMouseDown={(e) => {
              e.preventDefault();
              startPaneSplitDrag(topSplitContainerRef, 'topLeftPct');
            }}
            onDoubleClick={() => updateQiAdjust({ topLeftPct: 58 })}
            className="hidden md:flex self-stretch w-3 shrink-0 cursor-col-resize items-center justify-center group select-none"
          >
            <div className="w-0.5 h-16 rounded bg-[#cbd5e1] group-hover:w-1 group-hover:bg-[#217346] transition-all" />
          </div>
        )}

        {/* Row 1 Right (TOP & INDEPENDENTLY SCROLLABLE): Pre-Demand Agency & SKU Order Table (Simple + Detailed + Delete/Restore) */}
        <div
          className={`flex-1 w-full md:w-auto min-w-0 space-y-4 flex flex-col ${
            independentSplitScroll && orderSkuInspectorEnabled
              ? 'md:h-full md:overflow-y-auto md:overscroll-contain md:pl-2'
              : 'md:sticky md:top-2'
          }`}
        >
          {orderSkuInspectorEnabled ? (
            <section className="gd-form-card bg-white border border-slate-200 rounded-lg p-4 flex flex-col">
              <div
                className={
                  excelMode
                    ? 'gd-xl-section-bar -mx-2 -mt-2 mb-2 flex flex-wrap items-center justify-between gap-2'
                    : 'border-b border-slate-100 pb-2.5 mb-2.5 flex flex-wrap items-start justify-between gap-2'
                }
              >
                <div className="min-w-0">
                  <h2
                    className={`text-sm font-semibold flex items-center gap-1.5 ${
                      excelMode ? 'text-white text-xs font-bold uppercase tracking-wide' : 'text-slate-900'
                    }`}
                  >
                    <ClipboardList
                      className={`w-4 h-4 shrink-0 ${excelMode ? 'text-white' : 'text-blue-700'}`}
                    />
                    <span>Pre-Demand Agency &amp; SKU Table</span>
                  </h2>
                  {!excelMode && (
                    <p className="text-[11px] text-slate-500 mt-0.5">
                      Simple, Agency × SKU Matrix &amp; Detailed · Qty edit, Delete &amp; Restore
                    </p>
                  )}
                </div>
                <div className="flex flex-wrap items-center gap-1.5 shrink-0">
                  <div className="inline-flex rounded border border-slate-300 bg-slate-100 p-0.5 text-[10px] font-semibold">
                    {(['SIMPLE', 'MATRIX', 'DETAILED'] as const).map((mode) => (
                      <button
                        key={mode}
                        type="button"
                        onClick={() => setSkuInspectorViewMode(mode)}
                        title={
                          mode === 'SIMPLE'
                            ? 'Simple DR-wise table'
                            : mode === 'MATRIX'
                            ? 'Agency × SKU Grid — ek nazar me sabhi agencies ke SKU compare/edit karein'
                            : 'Detailed Agency & SO metadata view'
                        }
                        className={`px-2 py-0.5 rounded transition-colors ${
                          skuInspectorViewMode === mode
                            ? 'bg-blue-700 text-white shadow-xs'
                            : 'text-slate-600 hover:text-slate-900'
                        }`}
                      >
                        {mode === 'SIMPLE'
                          ? 'Simple'
                          : mode === 'MATRIX'
                          ? 'Matrix'
                          : 'Detailed'}
                      </button>
                    ))}
                  </div>
                  <button
                    type="button"
                    onClick={() => setOrderSkuInspectorEnabled(false)}
                    title="Is Pre-Demand SKU Table panel ko OFF / hide karein"
                    className={`gd-chip-btn inline-flex items-center gap-1 px-2 py-0.5 rounded border text-[10px] font-semibold ${
                      excelMode
                        ? 'border-white bg-white text-[#145331] hover:bg-emerald-50'
                        : 'border-emerald-700 bg-emerald-700 text-white hover:bg-emerald-800'
                    }`}
                  >
                    ON · Hide
                  </button>
                </div>
              </div>

              {(tokenOrderDateGroups.length > 0 || blockedDiagnostics.length > 0) && (
                <div className="mb-2.5 space-y-1.5">
                  {tokenOrderDateGroups.length > 0 && (
                    <div
                      className={`rounded-md border px-2.5 py-1.5 text-[11px] ${
                        hasAnyMultiDates ||
                        selectedOrderDates.length > 0 ||
                        activeTokenDateFilterCount > 0
                          ? 'bg-indigo-50/80 border-indigo-200'
                          : 'bg-slate-50 border-slate-200'
                      }`}
                    >
                      <div className="flex flex-wrap items-center justify-between gap-1.5 mb-1">
                        <span className="inline-flex items-center gap-1 font-semibold text-slate-800 text-[10px] uppercase tracking-wide">
                          <Calendar className="w-3 h-3 text-indigo-700" />
                          {hasAnyMultiDates
                            ? 'Party-wise Order Date Chunein (Multiple Dates):'
                            : 'Loaded Order Dates:'}
                        </span>
                        {(selectedOrderDates.length > 0 || activeTokenDateFilterCount > 0) && (
                          <button
                            type="button"
                            onClick={() => {
                              onChangeSelectedOrderDates([]);
                              onChangeTokenOrderDates?.({});
                            }}
                            className="text-[10px] font-semibold text-indigo-700 hover:underline"
                          >
                            All Dates Reset
                          </button>
                        )}
                      </div>
                      <div className="space-y-1">
                        {tokenOrderDateGroups.map((grp, gIdx) => {
                          const selDates = tokenOrderDates[grp.tokenKey] || [];
                          const pal = getDrGroupPalette(gIdx + 1);
                          const isGrpModified =
                            grp.rawTotalBags !== undefined && grp.totalBags !== grp.rawTotalBags;
                          return (
                            <div
                              key={`sku_dt_${grp.tokenKey}`}
                              className={`flex flex-wrap items-center justify-between gap-1 bg-white/95 border border-slate-200/90 ${pal.leftBorderCls} rounded px-2 py-1`}
                            >
                              <span className="font-mono-num font-bold text-slate-900 text-[10px] truncate max-w-[185px] inline-flex items-center gap-1">
                                <span
                                  className={`px-1 py-0 rounded text-[9px] font-bold ${pal.badgeCls}`}
                                >
                                  #{gIdx + 1}
                                </span>
                                <span>
                                  {grp.isPos ? 'POS' : 'DR'} {grp.rawToken} ·{' '}
                                  <span className="font-sans font-medium text-slate-600">
                                    {grp.displayLabel}
                                  </span>
                                </span>
                              </span>
                              <div className="flex flex-wrap items-center gap-1">
                                {grp.dates.length >= 2 && (
                                  <button
                                    type="button"
                                    onClick={() => {
                                      if (!onChangeTokenOrderDates) return;
                                      const next = { ...tokenOrderDates };
                                      delete next[grp.tokenKey];
                                      onChangeTokenOrderDates(next);
                                    }}
                                    title={
                                      isGrpModified
                                        ? `Edited from ${grp.rawTotalBags}b -> ${grp.totalBags}b`
                                        : `Total ${grp.totalBags}b`
                                    }
                                    className={`px-1.5 py-0.2 rounded border text-[10px] font-semibold ${
                                      selDates.length === 0
                                        ? 'bg-slate-900 text-white border-slate-900'
                                        : isGrpModified
                                        ? 'bg-amber-50 text-amber-900 border-amber-400 hover:bg-amber-100'
                                        : 'bg-slate-50 text-slate-700 border-slate-300 hover:bg-slate-100'
                                    }`}
                                  >
                                    All ({grp.totalBags}b{isGrpModified ? `/${grp.rawTotalBags}b` : ''})
                                  </button>
                                )}
                                {grp.dates.map((dt) => {
                                  const active = selDates.includes(dt.dateIso);
                                  const dtMod =
                                    dt.rawTotalBags !== undefined &&
                                    dt.totalBags !== dt.rawTotalBags;
                                  return (
                                    <button
                                      key={`sku_dt_btn_${grp.tokenKey}_${dt.dateIso}`}
                                      type="button"
                                      onClick={() => {
                                        if (grp.dates.length >= 2) {
                                          handleToggleTokenDate(grp.tokenKey, dt.dateIso);
                                        }
                                      }}
                                      title={`${grp.displayLabel} — ${dt.label}: ${dt.orderCount} SO · ${dt.totalBags} bags${dtMod ? ` (original ${dt.rawTotalBags}b)` : ''}`}
                                      className={`px-1.5 py-0.2 rounded border font-mono-num text-[10px] font-semibold ${
                                        grp.dates.length < 2
                                          ? dtMod
                                            ? 'bg-amber-50 text-amber-950 border-amber-400 cursor-default'
                                            : 'bg-slate-100 text-slate-700 border-slate-200 cursor-default'
                                          : active
                                          ? 'bg-indigo-700 text-white border-indigo-700'
                                          : dtMod
                                          ? 'bg-amber-50 text-amber-950 border-amber-400 hover:bg-amber-100'
                                          : 'bg-white text-slate-800 border-indigo-200 hover:bg-indigo-100'
                                      }`}
                                    >
                                      {dt.label} · {dt.totalBags}b
                                      {dtMod ? ` (orig ${dt.rawTotalBags})` : ''}
                                    </button>
                                  );
                                })}
                              </div>
                            </div>
                          );
                        })}
                      </div>
                    </div>
                  )}
                </div>
              )}

              {(livePreview.orderLines || []).length === 0 ? (
                <div className="rounded-md border border-dashed border-slate-300 bg-slate-50/70 px-3 py-5 text-center text-xs text-slate-500">
                  Left side me <strong>DR Code, Agency No ya POS Code</strong> dalen — yahan turant Simple &amp; Detailed SKU Table, Qty edit aur Delete/Restore dikhega.
                </div>
              ) : (
                <>
                  <div className="flex flex-wrap items-center justify-between gap-2 mb-2 text-[11px]">
                    <div className="flex flex-wrap items-center gap-1.5 font-mono-num text-slate-700">
                      <span>
                        Active:{' '}
                        <strong className="text-slate-900">{livePreview.matchedOrderLines}</strong>
                        /{activeOrderLines.length} SKUs ·{' '}
                        <strong className="text-blue-700">
                          {livePreview.totalQty.toLocaleString()}b
                        </strong>{' '}
                        ({livePreview.totalMt.toFixed(2)}T)
                      </span>
                      {deletedOrderLines.length > 0 && (
                        <span className="px-1.5 py-0.2 rounded bg-rose-100 border border-rose-300 text-rose-900 font-semibold text-[10px]">
                          Deleted: {deletedOrderLines.length}
                        </span>
                      )}
                    </div>
                    <div className="flex flex-wrap items-center gap-1">
                      {activeOrderLines.length > 0 && (
                        <>
                          <button
                            type="button"
                            onClick={() => handleSelectAllPreviewLines(true)}
                            className="gd-chip-btn px-2 py-0.5 rounded border border-slate-300 bg-white hover:bg-slate-100 text-slate-700 font-semibold text-[10px]"
                          >
                            Select All
                          </button>
                          <button
                            type="button"
                            onClick={() => handleSelectAllPreviewLines(false)}
                            className="gd-chip-btn px-2 py-0.5 rounded border border-slate-300 bg-white hover:bg-slate-100 text-slate-700 font-semibold text-[10px]"
                          >
                            Unselect All
                          </button>
                        </>
                      )}
                      {activeOverrideCount > 0 && (
                        <button
                          type="button"
                          onClick={handleResetAllPreviewOverrides}
                          title="Sabhi deleted SKUs, selection aur modified qty reset karke full pending open qty wapas layein"
                          className="gd-chip-btn inline-flex items-center gap-0.5 px-2 py-0.5 rounded border border-amber-300 bg-amber-50 hover:bg-amber-100 text-amber-900 font-semibold text-[10px]"
                        >
                          <RotateCcw className="w-2.5 h-2.5" />
                          Reset ({activeOverrideCount})
                        </button>
                      )}
                    </div>
                  </div>

                  {activeOrderLines.length === 0 ? (
                    <div className="rounded-md border border-dashed border-amber-300 bg-amber-50/70 px-3 py-3 text-center text-xs text-amber-950">
                      Sabhi SKUs delete kiye gaye hain — niche <strong>Deleted SKUs</strong> se <strong>Restore</strong> ya <strong>Restore All</strong> karein.
                    </div>
                  ) : (
                    <div className="space-y-2.5">
                      {/* Search & Quick Filter Bar */}
                      <div className="flex flex-wrap items-center gap-1.5 bg-slate-50 border border-slate-200 rounded-md p-1.5">
                        <div className="relative flex-1 min-w-[140px]">
                          <Search className="w-3 h-3 text-slate-400 absolute left-2 top-1/2 -translate-y-1/2 pointer-events-none" />
                          <input
                            type="text"
                            value={skuInspectorSearch}
                            onChange={(e) => setSkuInspectorSearch(e.target.value)}
                            placeholder="Search party, DR, SKU, SO..."
                            aria-label="Search inside Pre-Demand SKU Table"
                            className="w-full pl-6 pr-6 py-1 text-[11px] border border-slate-300 rounded bg-white text-slate-900 placeholder:text-slate-400 focus:outline-none focus:ring-1 focus:ring-blue-600"
                          />
                          {skuInspectorSearch && (
                            <button
                              type="button"
                              onClick={() => setSkuInspectorSearch('')}
                              title="Clear search"
                              aria-label="Clear SKU search"
                              className="absolute right-1.5 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-700"
                            >
                              <X className="w-3 h-3" />
                            </button>
                          )}
                        </div>
                        <div className="inline-flex items-center gap-0.5 rounded border border-slate-300 bg-white p-0.5 text-[10px] font-semibold shrink-0">
                          <button
                            type="button"
                            onClick={() => setSkuInspectorFilter('ALL')}
                            className={`px-1.5 py-0.5 rounded transition-colors whitespace-nowrap ${
                              skuInspectorFilter === 'ALL'
                                ? 'bg-slate-900 text-white'
                                : 'text-slate-600 hover:text-slate-900'
                            }`}
                          >
                            All ({activeOrderLines.length})
                          </button>
                          <button
                            type="button"
                            onClick={() => setSkuInspectorFilter('MODIFIED')}
                            className={`px-1.5 py-0.5 rounded transition-colors whitespace-nowrap ${
                              skuInspectorFilter === 'MODIFIED'
                                ? 'bg-amber-600 text-white'
                                : 'text-slate-600 hover:text-slate-900'
                            }`}
                          >
                            Edited ({skuInspectorStats.editedCount})
                          </button>
                          {hasFgStockData && (
                            <button
                              type="button"
                              onClick={() => setSkuInspectorFilter('SHORT_FG')}
                              className={`px-1.5 py-0.5 rounded transition-colors whitespace-nowrap ${
                                skuInspectorFilter === 'SHORT_FG'
                                  ? 'bg-red-700 text-white'
                                  : skuInspectorStats.shortFgCount > 0
                                  ? 'text-red-700 hover:bg-red-50'
                                  : 'text-slate-500 hover:text-slate-800'
                              }`}
                            >
                              Short FG ({skuInspectorStats.shortFgCount})
                            </button>
                          )}
                        </div>
                        {(skuInspectorSearch ||
                          skuInspectorFilter !== 'ALL' ||
                          activeSkuGroupKey) && (
                          <button
                            type="button"
                            onClick={() => {
                              setSkuInspectorSearch('');
                              setSkuInspectorFilter('ALL');
                              setSkuInspectorSelectedGroupKey(null);
                            }}
                            title="Search aur Filter clear karein"
                            className="px-1.5 py-0.5 rounded border border-slate-300 bg-white hover:bg-slate-100 text-[10px] font-semibold text-slate-700 shrink-0"
                          >
                            All Show
                          </button>
                        )}
                      </div>

                      {previewPartyGroups.length > 0 && (
                        <div className="flex flex-wrap items-center gap-1.5 bg-slate-50/90 border border-slate-200 rounded-md px-2 py-1.5">
                          <span className="text-[10px] font-semibold uppercase tracking-wide text-slate-500 mr-0.5">
                            DR Summary ({previewPartyGroups.length}):
                          </span>
                          {previewPartyGroups.length >= 2 && (
                            <button
                              type="button"
                              onClick={() => setSkuInspectorSelectedGroupKey(null)}
                              className={`px-2 py-0.5 rounded border font-mono-num text-[10px] font-bold transition-colors ${
                                !activeSkuGroupKey
                                  ? 'bg-slate-900 text-white border-slate-900'
                                  : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-100'
                              }`}
                            >
                              All DRs · {livePreview.totalQty}b
                            </button>
                          )}
                          {previewPartyGroups.map((grp) => {
                            const pal = getDrGroupPalette(grp.seqIdx);
                            const isSelected = activeSkuGroupKey === grp.groupKey;
                            const isEdited = grp.selectedQty !== grp.totalAvailQty;
                            const codeText = grp.posCode
                              ? grp.posCode
                              : grp.drCode || (grp.agNo ? `AG ${grp.agNo}` : grp.token);
                            return (
                              <button
                                key={`dr_chip_${grp.groupKey}`}
                                type="button"
                                onClick={() =>
                                  setSkuInspectorSelectedGroupKey((cur) =>
                                    cur === grp.groupKey ? null : grp.groupKey
                                  )
                                }
                                title={`${grp.partyName} (${codeText}) — Click to isolate this DR code's SKUs`}
                                className={`inline-flex items-center gap-1 px-2 py-0.5 rounded border text-[10px] font-semibold transition-colors max-w-[210px] ${
                                  isSelected ? pal.pillActiveCls : pal.pillIdleCls
                                }`}
                              >
                                <span
                                  className={`w-2 h-2 rounded-full shrink-0 ${
                                    isSelected ? 'bg-white' : pal.dotCls
                                  }`}
                                />
                                <span className="font-mono-num font-bold shrink-0">
                                  #{grp.seqIdx} {codeText}
                                </span>
                                <span className="truncate font-normal opacity-85">
                                  {grp.partyName.slice(0, 12)}
                                </span>
                                <span
                                  className={`font-mono-num font-bold shrink-0 ${
                                    isSelected
                                      ? 'text-white'
                                      : isEdited
                                      ? 'text-amber-700'
                                      : pal.qtyTextCls
                                  }`}
                                >
                                  {grp.selectedQty}b
                                  {isEdited ? `/${grp.totalAvailQty}b` : ''}
                                </span>
                              </button>
                            );
                          })}
                        </div>
                      )}

                      {visiblePreviewPartyGroups.length === 0 ? (
                        <div className="rounded-md border border-dashed border-slate-300 bg-slate-50/70 px-3 py-4 text-center text-xs text-slate-600 space-y-2">
                          <div>Is search / filter ke liye koi SKU match nahi hua.</div>
                          <button
                            type="button"
                            onClick={() => {
                              setSkuInspectorSearch('');
                              setSkuInspectorFilter('ALL');
                              setSkuInspectorSelectedGroupKey(null);
                            }}
                            className="gd-chip-btn px-2.5 py-1 rounded border border-slate-300 bg-white hover:bg-slate-100 text-[11px] font-semibold text-slate-800"
                          >
                            Reset Filter
                          </button>
                        </div>
                      ) : (
                        <>
                          {skuInspectorViewMode === 'SIMPLE' && (
                            <div className="gd-no-table-adjust border border-slate-200 rounded-md overflow-hidden bg-white">
                              <div className="px-2.5 py-1 bg-slate-100 border-b border-slate-200 flex items-center justify-between text-[10px] font-semibold uppercase tracking-wide text-slate-700">
                                <span>
                                  Simple Table ·{' '}
                                  {visibleSimpleSkuCount !== activeOrderLines.length
                                    ? `${visibleSimpleSkuCount}/${activeOrderLines.length}`
                                    : activeOrderLines.length}{' '}
                                  SKUs
                                </span>
                                <span className="font-mono-num text-blue-800">
                                  {activeSkuGroupKey
                                    ? `${visibleSimpleSummary.bags.toLocaleString()}b Shown · Truck ${livePreview.totalQty.toLocaleString()}b`
                                    : `${livePreview.matchedPartiesCount} Party · ${livePreview.totalQty.toLocaleString()} Bags`}
                                </span>
                              </div>
                              <div
                                style={{ maxHeight: `${qiAdjust.skuTableHeightPx}px` }}
                                className="overflow-x-auto overflow-y-auto"
                              >
                                <table className="w-full border-collapse text-[11px]">
                                  <thead className="sticky top-0 bg-slate-50 text-slate-600 z-10 border-b border-slate-200">
                                    <tr>
                                      <th className="px-1.5 py-1 text-left font-semibold">#</th>
                                      <th className="px-1.5 py-1 text-left font-semibold">Agency / DR</th>
                                      <th className="px-1.5 py-1 text-left font-semibold">SKU / FG</th>
                                      <th className="px-1.5 py-1 text-right font-semibold">Qty</th>
                                      <th className="px-1.5 py-1 text-center font-semibold">Del</th>
                                    </tr>
                                  </thead>
                                  <tbody className="divide-y divide-slate-100">
                                    {(() => {
                                      let runningRowIdx = 0;
                                      return visiblePreviewPartyGroups.map((grp) => {
                                        const pal = getDrGroupPalette(grp.seqIdx);
                                        const prevSeqIdx = getPrevDistinctSeqIdx(grp.seqIdx);
                                        const nextSeqIdx = getNextDistinctSeqIdx(grp.seqIdx);
                                        const grpEdited = grp.selectedQty !== grp.totalAvailQty;
                                        const grpCode = grp.posCode
                                          ? grp.posCode
                                          : grp.agNo
                                          ? `AG ${grp.agNo}`
                                          : grp.drCode || grp.token;
                                        return (
                                          <React.Fragment key={`simple_grp_${grp.groupKey}`}>
                                            <tr className={`border-y ${pal.groupHeaderCls} ${pal.leftBorderCls}`}>
                                              <td colSpan={5} className="px-2 py-1">
                                                <div className="flex flex-wrap items-center justify-between gap-1.5">
                                                  <div className="flex items-center gap-1.5 min-w-0">
                                                    <span
                                                      className={`px-1.5 py-0.2 rounded font-mono-num text-[9.5px] font-bold shrink-0 ${pal.badgeCls}`}
                                                    >
                                                      #{grp.seqIdx}
                                                    </span>
                                                    <span className="font-mono-num font-bold text-[11px] shrink-0">
                                                      {grpCode}
                                                    </span>
                                                    {grp.drCode && grpCode !== grp.drCode && (
                                                      <span className="font-mono-num text-[10px] opacity-75 shrink-0">
                                                        ({grp.drCode})
                                                      </span>
                                                    )}
                                                    <span className="truncate font-semibold text-[11px]">
                                                      {grp.partyName}
                                                    </span>
                                                    {grp.route && (
                                                      <span className="px-1 py-0 rounded bg-white/80 border border-slate-300/80 text-slate-700 font-mono-num text-[9px] shrink-0">
                                                        {grp.route}
                                                      </span>
                                                    )}
                                                  </div>
                                                  <div className="flex items-center gap-1 shrink-0">
                                                    {(prevSeqIdx !== null || nextSeqIdx !== null) && (
                                                      <span className="inline-flex items-center gap-0.5 mr-0.5">
                                                        <button
                                                          type="button"
                                                          disabled={prevSeqIdx === null}
                                                          onClick={() => {
                                                            if (prevSeqIdx !== null) {
                                                              handleMovePreviewGroup(grp.seqIdx, prevSeqIdx);
                                                            }
                                                          }}
                                                          title="Party unloading sequence upar karein"
                                                          aria-label={`Move ${grp.partyName} up`}
                                                          className="p-0.5 rounded border border-slate-300 bg-white hover:bg-slate-100 text-slate-700 disabled:opacity-30"
                                                        >
                                                          <ArrowUp className="w-2.5 h-2.5" />
                                                        </button>
                                                        <button
                                                          type="button"
                                                          disabled={nextSeqIdx === null}
                                                          onClick={() => {
                                                            if (nextSeqIdx !== null) {
                                                              handleMovePreviewGroup(grp.seqIdx, nextSeqIdx);
                                                            }
                                                          }}
                                                          title="Party unloading sequence niche karein"
                                                          aria-label={`Move ${grp.partyName} down`}
                                                          className="p-0.5 rounded border border-slate-300 bg-white hover:bg-slate-100 text-slate-700 disabled:opacity-30"
                                                        >
                                                          <ArrowDown className="w-2.5 h-2.5" />
                                                        </button>
                                                      </span>
                                                    )}
                                                    <span className="px-1.5 py-0.2 rounded bg-white/90 border border-slate-300/80 font-mono-num text-[10.5px] font-bold">
                                                      <span className={grpEdited ? 'text-amber-700' : pal.qtyTextCls}>
                                                        {grp.selectedQty}b
                                                      </span>
                                                      {grpEdited && (
                                                        <span className="text-slate-400 font-normal">
                                                          /{grp.totalAvailQty}b
                                                        </span>
                                                      )}
                                                    </span>
                                                    <button
                                                      type="button"
                                                      tabIndex={-1}
                                                      onClick={() => handleDeletePreviewGroup(grp.lines)}
                                                      title={`Is poori party (${grp.partyName}) ke sabhi SKUs delete karein`}
                                                      aria-label={`Delete all SKUs for ${grp.partyName}`}
                                                      className="p-0.5 rounded border border-rose-200 bg-white hover:bg-rose-100 text-rose-700"
                                                    >
                                                      <Trash2 className="w-2.5 h-2.5" />
                                                    </button>
                                                  </div>
                                                </div>
                                              </td>
                                            </tr>
                                            {grp.lines.map((ln) => {
                                              runningRowIdx += 1;
                                              const isModified =
                                                !ln.included || ln.effectiveQty !== ln.maxAvailQty;
                                              const matShort = getMaterialShortLabel(
                                                ln.materialCode,
                                                shortNameAliases
                                              );
                                              const fgInfo = getPreviewLineFgInfo(ln);
                                              return (
                                                <tr
                                                  key={`simple_${ln.lineId}`}
                                                  className={
                                                    !ln.included
                                                      ? 'bg-slate-50 text-slate-400'
                                                      : isModified
                                                      ? 'bg-amber-50/60'
                                                      : pal.rowTintCls
                                                  }
                                                >
                                                  <td className={`px-1.5 py-1 font-mono-num text-[10px] text-slate-500 whitespace-nowrap ${pal.leftBorderCls}`}>
                                                    {runningRowIdx}
                                                  </td>
                                                  <td className="px-1.5 py-1 max-w-[110px]">
                                                    <div className="font-mono-num font-bold text-slate-900 truncate text-[10.5px]">
                                                      {ln.drCode || ln.agNo || ln.token}
                                                    </div>
                                                    <div className="text-[9.5px] font-mono-num text-slate-500 truncate">
                                                      {ln.salesOrder ? `SO ${ln.salesOrder}` : `#${ln.seqIdx}`}
                                                    </div>
                                                  </td>
                                                  <td className="px-1.5 py-1 max-w-[155px]">
                                                    <div
                                                      className={`font-medium truncate ${
                                                        !ln.included
                                                          ? 'line-through text-slate-400'
                                                          : 'text-slate-900'
                                                      }`}
                                                      title={`${ln.productDescription} (${ln.materialCode})`}
                                                    >
                                                      {matShort ? `${matShort} · ` : ''}
                                                      {ln.productDescription}
                                                    </div>
                                                    <div className="text-[10px] font-mono-num text-slate-500 flex flex-wrap items-center gap-1 mt-0.5">
                                                      {ln.orderDate && (
                                                        <span className="px-1 py-0 rounded bg-sky-50 border border-sky-200 text-sky-900 font-semibold text-[9px] leading-tight">
                                                          {formatDisplayDate(
                                                            normalizeDateIso(ln.orderDate) || ln.orderDate
                                                          )}
                                                        </span>
                                                      )}
                                                      <span>Avail {ln.maxAvailQty}</span>
                                                      {fgInfo && (
                                                        <span
                                                          className={`px-1 py-0 rounded border text-[9px] font-semibold leading-tight ${
                                                            fgInfo.isShort
                                                              ? fgInfo.pipeCovered
                                                                ? 'bg-amber-50 border-amber-300 text-amber-800'
                                                                : 'bg-red-50 border-red-300 text-red-800'
                                                              : 'bg-emerald-50 border-emerald-300 text-emerald-800'
                                                          }`}
                                                        >
                                                          FG {fgInfo.readyQty}{' '}
                                                          {fgInfo.isShort
                                                            ? fgInfo.pipeCovered
                                                              ? 'PIPE'
                                                              : `SHORT −${fgInfo.shortQty}`
                                                            : 'OK'}
                                                        </span>
                                                      )}
                                                    </div>
                                                  </td>
                                                  <td className="px-1.5 py-1 text-right whitespace-nowrap">
                                                    <div className="inline-flex items-center justify-end gap-0.5 font-mono-num">
                                                      <button
                                                        type="button"
                                                        tabIndex={-1}
                                                        onClick={() =>
                                                          handleChangePreviewLineQty(
                                                            ln,
                                                            Math.max(
                                                              0,
                                                              (ln.included
                                                                ? ln.effectiveQty
                                                                : ln.maxAvailQty) - 10
                                                            )
                                                          )
                                                        }
                                                        title="Qty −10"
                                                        className="px-1 py-0.5 rounded border border-slate-300 bg-white hover:bg-slate-100 text-slate-700 text-[9.5px] font-semibold"
                                                      >
                                                        −10
                                                      </button>
                                                      <input
                                                        type="number"
                                                        min={0}
                                                        data-qi-sku-line={ln.lineId}
                                                        value={ln.included ? ln.effectiveQty : 0}
                                                        onChange={(e) =>
                                                          handleChangePreviewLineQty(
                                                            ln,
                                                            Number(e.target.value)
                                                          )
                                                        }
                                                        onKeyDown={handleSkuQtyKeyDown}
                                                        onFocus={(e) => e.currentTarget.select()}
                                                        aria-label={`Simple qty for ${ln.productDescription}`}
                                                        className={`w-12 px-1 py-0.5 text-right font-mono-num font-bold text-[11px] border rounded focus:outline-none focus:ring-1 focus:ring-blue-600 ${
                                                          isModified
                                                            ? 'border-amber-400 bg-amber-50 text-amber-950'
                                                            : 'border-slate-300 bg-white text-slate-900'
                                                        }`}
                                                      />
                                                      <button
                                                        type="button"
                                                        tabIndex={-1}
                                                        onClick={() =>
                                                          handleChangePreviewLineQty(
                                                            ln,
                                                            (ln.included ? ln.effectiveQty : 0) + 10
                                                          )
                                                        }
                                                        title="Qty +10"
                                                        className="px-1 py-0.5 rounded border border-slate-300 bg-white hover:bg-slate-100 text-slate-700 text-[9.5px] font-semibold"
                                                      >
                                                        +10
                                                      </button>
                                                      {isModified && (
                                                        <button
                                                          type="button"
                                                          tabIndex={-1}
                                                          onClick={() => handleResetPreviewLine(ln.lineId)}
                                                          title={`Reset to Full (${ln.maxAvailQty})`}
                                                          className="px-1 py-0.5 rounded border border-amber-300 bg-amber-50 hover:bg-amber-100 text-amber-900 text-[9px] font-semibold"
                                                        >
                                                          Full
                                                        </button>
                                                      )}
                                                    </div>
                                                  </td>
                                                  <td className="px-1.5 py-1 text-center whitespace-nowrap">
                                                    <button
                                                      type="button"
                                                      tabIndex={-1}
                                                      onClick={() => handleDeletePreviewLine(ln)}
                                                      title={`Delete ${ln.productDescription} (niche Restore se wapas layein)`}
                                                      aria-label={`Delete ${ln.productDescription}`}
                                                      className="p-1 rounded border border-rose-200 bg-rose-50 hover:bg-rose-100 text-rose-700"
                                                    >
                                                      <Trash2 className="w-3 h-3" />
                                                    </button>
                                                  </td>
                                                </tr>
                                              );
                                            })}
                                          </React.Fragment>
                                        );
                                      });
                                    })()}
                                  </tbody>
                                  <tfoot>
                                    <tr className="bg-slate-100 border-t border-slate-300 text-[11px] font-mono-num font-bold text-slate-900">
                                      <td colSpan={3} className="px-2 py-1.5">
                                        {activeSkuGroupKey
                                          ? `Filtered DR (${visibleSimpleSkuCount} SKUs) · All ${livePreview.matchedPartiesCount} Party: ${livePreview.totalQty.toLocaleString()}b`
                                          : `Total (${livePreview.matchedPartiesCount} Party · ${livePreview.matchedOrderLines} SKUs)`}
                                      </td>
                                      <td className="px-1.5 py-1.5 text-right text-blue-800 whitespace-nowrap">
                                        {visibleSimpleSummary.bags.toLocaleString()}b
                                      </td>
                                      <td className="px-1.5 py-1.5 text-center text-[10px] text-slate-600 whitespace-nowrap">
                                        {visibleSimpleSummary.mt.toFixed(1)}T
                                      </td>
                                    </tr>
                                  </tfoot>
                                </table>
                              </div>
                              <div
                                role="separator"
                                title="Drag bottom border to resize SKU Table height (double-click to reset)"
                                onMouseDown={(e) => {
                                  e.preventDefault();
                                  startVerticalDrag(e.clientY, qiAdjust.skuTableHeightPx, 130, 620, 'skuTableHeightPx');
                                }}
                                onDoubleClick={() => updateQiAdjust({ skuTableHeightPx: 240 })}
                                className="h-2.5 flex items-center justify-center cursor-row-resize group bg-[#f3f2f1] border-t border-slate-200 select-none"
                              >
                                <span className="w-12 h-0.5 rounded bg-slate-300 group-hover:bg-[#217346] transition-colors" />
                              </div>
                            </div>
                          )}

                          {skuInspectorViewMode === 'MATRIX' && (
                            <div className="gd-no-table-adjust border border-slate-300 rounded-md overflow-hidden bg-white">
                              <div className="px-2.5 py-1.5 bg-slate-100 border-b border-slate-300 flex flex-wrap items-center justify-between gap-2 text-[10px] font-semibold text-slate-700">
                                <span className="uppercase tracking-wide">
                                  Agency × SKU Matrix · {skuMatrixRows.length} SKUs ×{' '}
                                  {visiblePreviewPartyGroups.length} Agency
                                </span>
                                <div className="flex flex-wrap items-center gap-1">
                                  <span className="text-slate-500 text-[9.5px]">Truck Target:</span>
                                  <input
                                    type="number"
                                    min={0}
                                    value={matrixTargetBags}
                                    onChange={(e) => setMatrixTargetBags(e.target.value)}
                                    onKeyDown={(e) => {
                                      if (e.key === 'Enter') {
                                        e.preventDefault();
                                        const val = Number(matrixTargetBags);
                                        if (val > 0) handleMatrixFitTargetBags(val);
                                      }
                                    }}
                                    placeholder={String(visibleSimpleSummary.bags)}
                                    title="Target total truck bags dal kar Fit dabayein — sabhi agencies proportionally balance ho jayengi"
                                    className="w-14 px-1.5 py-0.5 text-right font-mono-num text-[10.5px] font-bold border border-slate-300 rounded bg-white text-slate-900 focus:outline-none focus:ring-1 focus:ring-blue-600"
                                  />
                                  <button
                                    type="button"
                                    onClick={() => {
                                      const v = Number(matrixTargetBags);
                                      if (v > 0) handleMatrixFitTargetBags(v);
                                    }}
                                    className="px-1.5 py-0.5 rounded bg-blue-700 hover:bg-blue-800 text-white font-semibold text-[9.5px]"
                                  >
                                    Fit Bags
                                  </button>
                                  <button
                                    type="button"
                                    onClick={() => {
                                      const nextTarget = Math.max(0, visibleSimpleSummary.bags - 20);
                                      setMatrixTargetBags(String(nextTarget));
                                      handleMatrixFitTargetBags(nextTarget);
                                    }}
                                    title="Pure truck se 20 bags proportionally kam karein"
                                    className="px-1.5 py-0.5 rounded border border-slate-300 bg-white hover:bg-slate-200 text-slate-800 font-mono-num text-[9.5px]"
                                  >
                                    −20b
                                  </button>
                                  <button
                                    type="button"
                                    onClick={() => {
                                      const nextTarget = Math.max(0, visibleSimpleSummary.bags - 10);
                                      setMatrixTargetBags(String(nextTarget));
                                      handleMatrixFitTargetBags(nextTarget);
                                    }}
                                    title="Pure truck se 10 bags proportionally kam karein"
                                    className="px-1.5 py-0.5 rounded border border-slate-300 bg-white hover:bg-slate-200 text-slate-800 font-mono-num text-[9.5px]"
                                  >
                                    −10b
                                  </button>
                                  {skuInspectorStats.shortFgCount > 0 && (
                                    <button
                                      type="button"
                                      onClick={handleMatrixTrimShortFg}
                                      title="Jitna Ready FG Stock hai utna hi rakh kar Short SKUs ko 1 click me fit karein"
                                      className="px-1.5 py-0.5 rounded border border-rose-300 bg-rose-50 hover:bg-rose-100 text-rose-800 font-semibold text-[9.5px]"
                                    >
                                      Fit FG Stock
                                    </button>
                                  )}
                                  <span className="font-mono-num text-blue-800 ml-1">
                                    {visibleSimpleSummary.bags.toLocaleString()}b ({visibleSimpleSummary.mt.toFixed(1)}T)
                                  </span>
                                </div>
                              </div>
                              <div
                                style={{ maxHeight: `${Math.round(qiAdjust.skuTableHeightPx * 1.45)}px` }}
                                className="overflow-x-auto overflow-y-auto"
                              >
                                <table className="w-full border-collapse text-[11px]">
                                  <thead className="sticky top-0 bg-slate-100 text-slate-800 z-20">
                                    <tr>
                                      <th className="sticky left-0 z-30 px-2 py-1.5 text-left font-semibold min-w-[140px] border border-slate-300 bg-slate-100 shadow-[2px_0_4px_rgba(15,23,42,0.06)]">
                                        SKU / FG
                                      </th>
                                      {visiblePreviewPartyGroups.map((grp) => {
                                        const pal = getDrGroupPalette(grp.seqIdx);
                                        const codeText = grp.posCode
                                          ? grp.posCode
                                          : grp.drCode || (grp.agNo ? `AG ${grp.agNo}` : grp.token);
                                        const grpEdited = grp.selectedQty !== grp.totalAvailQty;
                                        const prevSeq = getPrevDistinctSeqIdx(grp.seqIdx);
                                        const nextSeq = getNextDistinctSeqIdx(grp.seqIdx);
                                        const shortCountForParty = hasFgStockData
                                          ? skuMatrixRows.reduce((cnt, r) => {
                                              const c = r.byGroup.get(grp.groupKey);
                                              if (!c || c.effectiveQty <= 0) return cnt;
                                              const info = getPreviewLineFgInfo(r.sampleLine);
                                              return info?.isShort && !info.pipeCovered ? cnt + 1 : cnt;
                                            }, 0)
                                          : 0;
                                        return (
                                          <th
                                            key={`mtx_th_${grp.groupKey}`}
                                            className={`px-1.5 py-1 text-center font-semibold border border-slate-300 min-w-[122px] ${pal.groupHeaderCls} ${
                                              shortCountForParty > 0 ? 'ring-1 ring-inset ring-rose-300' : ''
                                            }`}
                                            title={grp.partyName}
                                          >
                                            <div className="flex items-center justify-center gap-1 font-mono-num text-[10px]">
                                              <button
                                                type="button"
                                                disabled={prevSeq === null}
                                                onClick={() =>
                                                  prevSeq !== null &&
                                                  handleMovePreviewGroup(grp.seqIdx, prevSeq)
                                                }
                                                title="Unloading order me left move karein"
                                                className="px-0.5 rounded border border-slate-300 bg-white/90 hover:bg-white text-slate-700 text-[9px] disabled:opacity-30"
                                              >
                                                ◀
                                              </button>
                                              <span className={`px-1 rounded text-[9px] font-bold ${pal.badgeCls}`}>
                                                #{grp.seqIdx}
                                              </span>
                                              <span className="font-bold text-slate-900 truncate max-w-[54px]">
                                                {codeText}
                                              </span>
                                              <button
                                                type="button"
                                                disabled={nextSeq === null}
                                                onClick={() =>
                                                  nextSeq !== null &&
                                                  handleMovePreviewGroup(grp.seqIdx, nextSeq)
                                                }
                                                title="Unloading order me right move karein"
                                                className="px-0.5 rounded border border-slate-300 bg-white/90 hover:bg-white text-slate-700 text-[9px] disabled:opacity-30"
                                              >
                                                ▶
                                              </button>
                                            </div>
                                            <div className="text-[9px] font-normal text-slate-600 truncate max-w-[104px] mx-auto">
                                              {grp.partyName}
                                            </div>
                                            {shortCountForParty > 0 && (
                                              <div className="mt-0.5">
                                                <span className="inline-block px-1 py-0 rounded bg-rose-100 border border-rose-300 text-rose-800 text-[8.5px] font-mono-num font-bold">
                                                  ⚠ {shortCountForParty} Short SKU
                                                </span>
                                              </div>
                                            )}
                                            <div className="mt-0.5 inline-flex flex-wrap items-center justify-center gap-0.5 text-[8.5px] font-mono-num">
                                              <button
                                                type="button"
                                                onClick={() => handleMatrixScaleGroup(grp.lines, 'HALF')}
                                                title={`${grp.partyName} ki sabhi SKUs 50% karein`}
                                                className="px-1 py-0 rounded border border-indigo-200 bg-white hover:bg-indigo-50 text-indigo-800 font-semibold"
                                              >
                                                50%
                                              </button>
                                              {grpEdited && (
                                                <button
                                                  type="button"
                                                  onClick={() => handleMatrixScaleGroup(grp.lines, 'FULL')}
                                                  title={`${grp.partyName} ko wapas Full (${grp.totalAvailQty}b) karein`}
                                                  className="px-1 py-0 rounded border border-amber-300 bg-amber-50 hover:bg-amber-100 text-amber-900 font-semibold"
                                                >
                                                  Full
                                                </button>
                                              )}
                                              <button
                                                type="button"
                                                onClick={() => handleMatrixScaleGroup(grp.lines, 'ZERO')}
                                                title={`${grp.partyName} ke sabhi SKUs 0 karein`}
                                                className="px-1 py-0 rounded border border-slate-300 bg-white hover:bg-rose-50 text-rose-700 font-semibold"
                                              >
                                                0
                                              </button>
                                              <button
                                                type="button"
                                                onClick={() => handleDeletePreviewGroup(grp.lines)}
                                                title={`${grp.partyName} ke sabhi SKUs delete karein (Restore se wapas aayenge)`}
                                                aria-label={`Delete all SKUs for ${grp.partyName}`}
                                                className="p-0.5 rounded border border-rose-200 bg-white hover:bg-rose-100 text-rose-700"
                                              >
                                                <Trash2 className="w-2.5 h-2.5" />
                                              </button>
                                              {draftTabs && draftTabs.length > 1 && onMovePartyToDraft && (
                                                <select
                                                  value=""
                                                  aria-label={`Optional move ${grp.partyName} to another Draft`}
                                                  title={`Optional: ${grp.partyName} ko kisi aur Draft Tab me shift karein`}
                                                  onChange={(e) => {
                                                    const targetDraftId = e.target.value;
                                                    if (!targetDraftId) return;
                                                    onMovePartyToDraft({
                                                      token: grp.token,
                                                      seqIdx: grp.seqIdx,
                                                      targetDraftId,
                                                      lineIds: grp.lines.map((l) => l.lineId),
                                                      drCode: grp.drCode,
                                                      agNo: grp.agNo,
                                                      posCode: grp.posCode,
                                                    });
                                                  }}
                                                  className="px-1 py-0 rounded border border-slate-300 bg-white/95 hover:bg-slate-50 text-slate-700 text-[8.5px] font-semibold cursor-pointer max-w-[54px]"
                                                >
                                                  <option value="">⇄</option>
                                                  {draftTabs
                                                    .filter((t) => t.id !== activeDraftTabId)
                                                    .map((t) => (
                                                      <option key={t.id} value={t.id}>
                                                        → {t.vehicleNo.trim() || t.label}
                                                      </option>
                                                    ))}
                                                </select>
                                              )}
                                            </div>
                                          </th>
                                        );
                                      })}
                                      <th className="px-2 py-1.5 text-right font-semibold border border-slate-300 bg-slate-100">
                                        Total
                                      </th>
                                    </tr>
                                  </thead>
                                  <tbody>
                                    {skuMatrixRows.map((row) => {
                                      const matShort = getMaterialShortLabel(
                                        row.materialCode,
                                        shortNameAliases
                                      );
                                      const fgInfo = getPreviewLineFgInfo(row.sampleLine);
                                      const rowEdited = row.totalEffectiveQty !== row.totalMaxAvailQty;
                                      const allRowLines = Array.from(row.byGroup.values()).flatMap(
                                        (c) => c.lines
                                      );
                                      const shortPartyContributors = fgInfo?.isShort
                                        ? visiblePreviewPartyGroups
                                            .map((grp) => {
                                              const c = row.byGroup.get(grp.groupKey);
                                              if (!c || c.effectiveQty <= 0) return null;
                                              const code = grp.posCode
                                                ? grp.posCode
                                                : grp.drCode || (grp.agNo ? `AG${grp.agNo}` : grp.token);
                                              return {
                                                groupKey: grp.groupKey,
                                                seqIdx: grp.seqIdx,
                                                code,
                                                partyName: grp.partyName,
                                                qty: c.effectiveQty,
                                              };
                                            })
                                            .filter((x): x is NonNullable<typeof x> => x !== null)
                                        : [];
                                      const canFitRowToFg = Boolean(
                                        fgInfo?.isShort &&
                                          !fgInfo.pipeCovered &&
                                          fgInfo.readyQty >= 0 &&
                                          row.totalEffectiveQty > fgInfo.readyQty
                                      );
                                      const handleFitRowToFg = () => {
                                        if (!fgInfo) return;
                                        const targetTotal = Math.max(0, Math.round(fgInfo.readyQty));
                                        const activeCells = visiblePreviewPartyGroups
                                          .map((grp) => row.byGroup.get(grp.groupKey))
                                          .filter(
                                            (c): c is NonNullable<typeof c> =>
                                              Boolean(c && c.effectiveQty > 0)
                                          );
                                        const curSum = activeCells.reduce((s, c) => s + c.effectiveQty, 0);
                                        if (curSum <= 0 || activeCells.length === 0) return;
                                        let allocated = 0;
                                        const ratio = Math.min(1, targetTotal / curSum);
                                        const nextPerCell = activeCells.map((c, idx) => {
                                          if (targetTotal === 0) return 0;
                                          if (idx === activeCells.length - 1) {
                                            return Math.max(0, Math.min(c.maxAvailQty, targetTotal - allocated));
                                          }
                                          const portion = Math.min(
                                            c.maxAvailQty,
                                            Math.floor(c.effectiveQty * ratio)
                                          );
                                          allocated += portion;
                                          return portion;
                                        });
                                        activeCells.forEach((c, idx) => {
                                          handleChangeMatrixCellQty(c.lines, nextPerCell[idx]);
                                        });
                                      };
                                      return (
                                        <tr
                                          key={`mtx_row_${row.skuKey}`}
                                          className={
                                            fgInfo?.isShort && !fgInfo.pipeCovered
                                              ? 'bg-rose-50/20 hover:bg-rose-50/40'
                                              : 'hover:bg-slate-50/70'
                                          }
                                        >
                                          <td
                                            className={`sticky left-0 z-10 px-2 py-1.5 max-w-[195px] border border-slate-300 shadow-[2px_0_4px_rgba(15,23,42,0.06)] ${
                                              fgInfo?.isShort && !fgInfo.pipeCovered
                                                ? 'bg-rose-50/95'
                                                : 'bg-white'
                                            }`}
                                          >
                                            <div
                                              className="font-medium text-slate-900 truncate text-[10.5px]"
                                              title={`${row.productDescription} (${row.materialCode})`}
                                            >
                                              {matShort ? `${matShort} · ` : ''}
                                              {row.productDescription}
                                            </div>
                                            <div className="mt-0.5 flex flex-wrap items-center gap-1">
                                              {fgInfo && (
                                                <span
                                                  className={`inline-block px-1 rounded border text-[9px] font-mono-num font-semibold ${
                                                    fgInfo.isShort
                                                      ? fgInfo.pipeCovered
                                                        ? 'bg-amber-50 border-amber-300 text-amber-800'
                                                        : 'bg-red-50 border-red-300 text-red-800'
                                                      : 'bg-emerald-50 border-emerald-300 text-emerald-800'
                                                  }`}
                                                >
                                                  FG {fgInfo.readyQty}{' '}
                                                  {fgInfo.isShort
                                                    ? fgInfo.pipeCovered
                                                      ? 'PIPE'
                                                      : `SHORT −${fgInfo.shortQty}`
                                                    : 'OK'}
                                                </span>
                                              )}
                                              {canFitRowToFg && (
                                                <button
                                                  type="button"
                                                  tabIndex={-1}
                                                  onClick={handleFitRowToFg}
                                                  title={`Is SKU ki sabhi parties ki qty cut karke available FG (${fgInfo?.readyQty}b) me fit karein`}
                                                  className="inline-flex items-center px-1 py-0 rounded border border-red-300 bg-white hover:bg-red-100 text-red-800 text-[8.5px] font-semibold"
                                                >
                                                  Fit FG ({fgInfo?.readyQty}b)
                                                </button>
                                              )}
                                              <button
                                                type="button"
                                                tabIndex={-1}
                                                onClick={() => handleDeletePreviewGroup(allRowLines)}
                                                title={`Is SKU (${row.productDescription}) ko sabhi agencies se delete karein`}
                                                aria-label={`Delete SKU row ${row.productDescription}`}
                                                className="inline-flex items-center gap-0.5 px-1 py-0 rounded border border-rose-200 bg-rose-50 hover:bg-rose-100 text-rose-700 text-[8.5px] font-semibold"
                                              >
                                                <Trash2 className="w-2.5 h-2.5" />
                                                Del SKU
                                              </button>
                                            </div>
                                            {shortPartyContributors.length > 0 && (
                                              <div className="mt-1 flex flex-wrap items-center gap-0.5">
                                                <span className="text-[8.5px] font-semibold text-rose-700 mr-0.5">
                                                  Short in:
                                                </span>
                                                {shortPartyContributors.map((sp) => (
                                                  <button
                                                    key={`sp_${row.skuKey}_${sp.groupKey}`}
                                                    type="button"
                                                    tabIndex={-1}
                                                    title={`${sp.partyName}: ${sp.qty}b — click karke seedha cell edit karein`}
                                                    onClick={() => {
                                                      const inputEl = document.querySelector<HTMLInputElement>(
                                                        `[data-qi-sku-line="mtx_${CSS.escape(
                                                          row.skuKey
                                                        )}_${CSS.escape(sp.groupKey)}"]`
                                                      );
                                                      if (inputEl) {
                                                        inputEl.scrollIntoView({
                                                          behavior: 'smooth',
                                                          block: 'nearest',
                                                          inline: 'center',
                                                        });
                                                        inputEl.focus();
                                                        inputEl.select();
                                                      }
                                                    }}
                                                    className="px-1 py-0 rounded border border-rose-300 bg-white hover:bg-rose-100 text-rose-900 font-mono-num text-[8.5px] font-semibold"
                                                  >
                                                    #{sp.seqIdx} {sp.code}:{sp.qty}b
                                                  </button>
                                                ))}
                                              </div>
                                            )}
                                          </td>
                                          {visiblePreviewPartyGroups.map((grp) => {
                                            const cell = row.byGroup.get(grp.groupKey);
                                            if (!cell) {
                                              return (
                                                <td
                                                  key={`mtx_c_${row.skuKey}_${grp.groupKey}`}
                                                  className="px-1.5 py-1 text-center text-slate-300 font-mono-num border border-slate-300 bg-slate-50/40"
                                                >
                                                  —
                                                </td>
                                              );
                                            }
                                            const cellEdited = cell.effectiveQty !== cell.maxAvailQty;
                                            const isCellOnShortSku = Boolean(
                                              fgInfo?.isShort && cell.effectiveQty > 0
                                            );
                                            return (
                                              <td
                                                key={`mtx_c_${row.skuKey}_${grp.groupKey}`}
                                                className={`px-1 py-1 text-center border border-slate-300 ${
                                                  isCellOnShortSku
                                                    ? fgInfo?.pipeCovered
                                                      ? 'bg-amber-50/70'
                                                      : 'bg-rose-50/75'
                                                    : cellEdited
                                                    ? 'bg-amber-50/70'
                                                    : 'bg-white'
                                                }`}
                                              >
                                                <div className="inline-flex flex-col items-center">
                                                  <div className="inline-flex items-center gap-0.5 font-mono-num">
                                                    <button
                                                      type="button"
                                                      tabIndex={-1}
                                                      onClick={() =>
                                                        handleChangeMatrixCellQty(
                                                          cell.lines,
                                                          Math.max(0, cell.effectiveQty - 10)
                                                        )
                                                      }
                                                      title="−10"
                                                      className="px-1 py-0.5 rounded border border-slate-300 bg-white hover:bg-slate-100 text-slate-700 text-[9px] font-semibold"
                                                    >
                                                      −10
                                                    </button>
                                                    <input
                                                      type="number"
                                                      min={0}
                                                      data-qi-sku-line={`mtx_${row.skuKey}_${grp.groupKey}`}
                                                      data-qi-mtx-col={grp.groupKey}
                                                      data-qi-mtx-row={row.skuKey}
                                                      value={cell.effectiveQty}
                                                      onChange={(e) =>
                                                        handleChangeMatrixCellQty(
                                                          cell.lines,
                                                          Number(e.target.value)
                                                        )
                                                      }
                                                      onKeyDown={handleSkuQtyKeyDown}
                                                      onFocus={(e) => e.currentTarget.select()}
                                                      aria-label={`${row.productDescription} for ${grp.partyName}`}
                                                      className={`w-11 px-1 py-0.5 text-right font-mono-num font-bold text-[11px] border rounded focus:outline-none focus:ring-1 focus:ring-blue-600 ${
                                                        isCellOnShortSku && !fgInfo?.pipeCovered
                                                          ? 'border-rose-400 bg-white text-rose-900'
                                                          : cellEdited
                                                          ? 'border-amber-400 bg-amber-50 text-amber-950'
                                                          : 'border-slate-300 bg-white text-slate-900'
                                                      }`}
                                                    />
                                                    <button
                                                      type="button"
                                                      tabIndex={-1}
                                                      onClick={() =>
                                                        handleChangeMatrixCellQty(
                                                          cell.lines,
                                                          cell.effectiveQty + 10
                                                        )
                                                      }
                                                      title="+10"
                                                      className="px-1 py-0.5 rounded border border-slate-300 bg-white hover:bg-slate-100 text-slate-700 text-[9px] font-semibold"
                                                    >
                                                      +10
                                                    </button>
                                                  </div>
                                                  <div className="mt-0.5 inline-flex items-center gap-1 font-mono-num text-[9px]">
                                                    <span className="text-slate-500">
                                                      Avail {cell.maxAvailQty}
                                                    </span>
                                                    {isCellOnShortSku && (
                                                      <span
                                                        className={`px-1 rounded font-bold text-[8px] ${
                                                          fgInfo?.pipeCovered
                                                            ? 'bg-amber-100 text-amber-900'
                                                            : 'bg-rose-100 text-rose-800'
                                                        }`}
                                                      >
                                                        {fgInfo?.pipeCovered ? 'PIPE' : 'SHORT'}
                                                      </span>
                                                    )}
                                                    {cellEdited && (
                                                      <button
                                                        type="button"
                                                        tabIndex={-1}
                                                        onClick={() =>
                                                          handleMatrixScaleGroup(cell.lines, 'FULL')
                                                        }
                                                        title={`Reset to Full (${cell.maxAvailQty})`}
                                                        className="px-1 py-0 rounded border border-amber-300 bg-amber-50 hover:bg-amber-100 text-amber-900 font-semibold"
                                                      >
                                                        Full
                                                      </button>
                                                    )}
                                                    <button
                                                      type="button"
                                                      tabIndex={-1}
                                                      onClick={() =>
                                                        handleDeletePreviewGroup(cell.lines)
                                                      }
                                                      title={`Delete ${row.productDescription} for ${grp.partyName}`}
                                                      aria-label={`Delete ${row.productDescription} for ${grp.partyName}`}
                                                      className="p-0.5 rounded border border-rose-200 bg-rose-50 hover:bg-rose-100 text-rose-700"
                                                    >
                                                      <Trash2 className="w-2.5 h-2.5" />
                                                    </button>
                                                  </div>
                                                </div>
                                              </td>
                                            );
                                          })}
                                          <td className="px-2 py-1 text-right font-mono-num font-bold border border-slate-300 bg-slate-50/70 whitespace-nowrap">
                                            <div className={rowEdited ? 'text-amber-700' : 'text-blue-800'}>
                                              {row.totalEffectiveQty}b
                                            </div>
                                            {rowEdited && (
                                              <div className="text-[9px] font-normal text-slate-400">
                                                /{row.totalMaxAvailQty}b
                                              </div>
                                            )}
                                          </td>
                                        </tr>
                                      );
                                    })}
                                  </tbody>
                                  <tfoot>
                                    <tr className="bg-slate-100 font-mono-num text-[10.5px] font-bold text-slate-900">
                                      <td className="sticky left-0 z-10 bg-slate-100 px-2 py-1.5 border border-slate-300 shadow-[2px_0_4px_rgba(15,23,42,0.06)]">
                                        Agency Total
                                      </td>
                                      {visiblePreviewPartyGroups.map((grp) => {
                                        const edited = grp.selectedQty !== grp.totalAvailQty;
                                        return (
                                          <td
                                            key={`mtx_tf_${grp.groupKey}`}
                                            className={`px-1.5 py-1.5 text-center border border-slate-300 ${
                                              edited ? 'text-amber-700' : 'text-slate-900'
                                            }`}
                                          >
                                            {grp.selectedQty}b
                                            {edited && (
                                              <span className="text-[9px] font-normal text-slate-400 ml-0.5">
                                                /{grp.totalAvailQty}b
                                              </span>
                                            )}
                                          </td>
                                        );
                                      })}
                                      <td className="px-2 py-1.5 text-right border border-slate-300 text-blue-800">
                                        {visibleSimpleSummary.bags}b
                                      </td>
                                    </tr>
                                  </tfoot>
                                </table>
                              </div>
                              <div
                                role="separator"
                                title="Drag bottom border to resize Matrix Table height (double-click to reset)"
                                onMouseDown={(e) => {
                                  e.preventDefault();
                                  startVerticalDrag(e.clientY, qiAdjust.skuTableHeightPx, 130, 620, 'skuTableHeightPx');
                                }}
                                onDoubleClick={() => updateQiAdjust({ skuTableHeightPx: 240 })}
                                className="h-2.5 flex items-center justify-center cursor-row-resize group bg-[#f3f2f1] border-t border-slate-300 select-none"
                              >
                                <span className="w-12 h-0.5 rounded bg-slate-300 group-hover:bg-[#217346] transition-colors" />
                              </div>
                            </div>
                          )}

                          {skuInspectorViewMode === 'DETAILED' && (
                            <div className="gd-no-table-adjust border border-slate-200 rounded-md overflow-hidden bg-white">
                              <div className="px-2.5 py-1 bg-slate-100 border-b border-slate-200 text-[10px] font-semibold uppercase tracking-wide text-slate-700">
                                Detailed Agency &amp; SKU View
                              </div>
                              <div
                                style={{ maxHeight: `${Math.round(qiAdjust.skuTableHeightPx * 1.35)}px` }}
                                className="overflow-y-auto divide-y divide-slate-200"
                              >
                                {visiblePreviewPartyGroups.map((grp) => {
                                  const pal = getDrGroupPalette(grp.seqIdx);
                                  const allGroupChecked = grp.lines.every(
                                    (ln) => ln.included && ln.effectiveQty > 0
                                  );
                                  const nick = getPartyShortLabel(
                                    grp.drCode || grp.token,
                                    grp.agNo,
                                    shortNameAliases
                                  );
                                  const prevSeqIdx = getPrevDistinctSeqIdx(grp.seqIdx);
                                  const nextSeqIdx = getNextDistinctSeqIdx(grp.seqIdx);
                                  const grpEdited = grp.selectedQty !== grp.totalAvailQty;
                                  return (
                                    <div key={grp.groupKey} className={`bg-white ${pal.leftBorderCls}`}>
                                      <div className={`px-2.5 py-1.5 border-b flex items-center justify-between gap-2 ${pal.groupHeaderCls}`}>
                                        <label className="flex items-center gap-2 min-w-0 cursor-pointer select-none">
                                          <input
                                            type="checkbox"
                                            checked={allGroupChecked}
                                            onChange={() =>
                                              handleTogglePreviewGroup(grp.lines, !allGroupChecked)
                                            }
                                            title="Is poori Agency / DR party ke sabhi SKUs ek sath select / unselect karein"
                                            className="w-3.5 h-3.5 rounded border-slate-400 text-blue-700 focus:ring-blue-600 shrink-0"
                                          />
                                          <span className={`px-1.5 py-0.2 rounded font-mono-num text-[9.5px] font-bold shrink-0 ${pal.badgeCls}`}>
                                            #{grp.seqIdx}
                                          </span>
                                          <span className="font-mono-num font-bold text-slate-900 text-[11px] shrink-0">
                                            {grp.posCode
                                              ? grp.posCode
                                              : grp.agNo
                                              ? `AG ${grp.agNo}`
                                              : grp.drCode || grp.token}
                                          </span>
                                          {grp.drCode && (
                                            <span className="font-mono-num text-[10px] text-slate-600 shrink-0">
                                              {grp.drCode}
                                            </span>
                                          )}
                                          {nick && (
                                            <span className="px-1 py-0.2 rounded bg-violet-100 border border-violet-300 text-violet-900 font-semibold text-[9px] shrink-0">
                                              {nick}
                                            </span>
                                          )}
                                          <span className="truncate text-[11px] font-semibold text-slate-800">
                                            {grp.partyName}
                                          </span>
                                        </label>
                                        <div className="flex items-center gap-1 shrink-0">
                                          {(prevSeqIdx !== null || nextSeqIdx !== null) && (
                                            <div className="inline-flex items-center gap-0.5 mr-0.5">
                                              <button
                                                type="button"
                                                disabled={prevSeqIdx === null}
                                                onClick={() => {
                                                  if (prevSeqIdx !== null) {
                                                    handleMovePreviewGroup(grp.seqIdx, prevSeqIdx);
                                                  }
                                                }}
                                                title="Party unloading sequence ek step upar le jayein"
                                                aria-label={`Move ${grp.partyName} up`}
                                                className="p-0.5 rounded border border-slate-300 bg-white hover:bg-slate-100 text-slate-700 disabled:opacity-35"
                                              >
                                                <ArrowUp className="w-2.5 h-2.5" />
                                              </button>
                                              <button
                                                type="button"
                                                disabled={nextSeqIdx === null}
                                                onClick={() => {
                                                  if (nextSeqIdx !== null) {
                                                    handleMovePreviewGroup(grp.seqIdx, nextSeqIdx);
                                                  }
                                                }}
                                                title="Party unloading sequence ek step niche le jayein"
                                                aria-label={`Move ${grp.partyName} down`}
                                                className="p-0.5 rounded border border-slate-300 bg-white hover:bg-slate-100 text-slate-700 disabled:opacity-35"
                                              >
                                                <ArrowDown className="w-2.5 h-2.5" />
                                              </button>
                                            </div>
                                          )}
                                          <div className="px-1.5 py-0.2 rounded bg-white/90 border border-slate-300/80 font-mono-num text-[11px] font-bold text-right">
                                            <span
                                              className={
                                                grp.selectedQty === 0
                                                  ? 'text-slate-400'
                                                  : grpEdited
                                                  ? 'text-amber-700'
                                                  : pal.qtyTextCls
                                              }
                                            >
                                              {grp.selectedQty}b
                                            </span>
                                            {grpEdited && (
                                              <span className="text-slate-400 font-normal">
                                                /{grp.totalAvailQty}b
                                              </span>
                                            )}
                                          </div>
                                          <button
                                            type="button"
                                            onClick={() => handleDeletePreviewGroup(grp.lines)}
                                            title={`Is poori party (${grp.partyName}) ke sabhi SKUs delete karein`}
                                            aria-label={`Delete all SKUs for ${grp.partyName}`}
                                            className="p-0.5 rounded border border-rose-200 bg-rose-50 hover:bg-rose-100 text-rose-700"
                                          >
                                            <Trash2 className="w-3 h-3" />
                                          </button>
                                        </div>
                                      </div>

                                      <table className="w-full border-collapse text-[11px]">
                                        <tbody className="divide-y divide-slate-100">
                                          {grp.lines.map((ln) => {
                                            const isModified =
                                              !ln.included || ln.effectiveQty !== ln.maxAvailQty;
                                            const matShort = getMaterialShortLabel(
                                              ln.materialCode,
                                              shortNameAliases
                                            );
                                            const fgInfo = getPreviewLineFgInfo(ln);
                                            return (
                                              <tr
                                                key={ln.lineId}
                                                className={
                                                  !ln.included
                                                    ? 'bg-slate-50/80 text-slate-400'
                                                    : isModified
                                                    ? 'bg-amber-50/60'
                                                    : 'hover:bg-blue-50/30'
                                                }
                                              >
                                                <td className="pl-2.5 pr-1 py-1.5 w-6 align-top">
                                                  <input
                                                    type="checkbox"
                                                    checked={ln.included}
                                                    onChange={() => handleTogglePreviewLine(ln)}
                                                    title={
                                                      ln.included
                                                        ? 'Unselect this SKU from demand'
                                                        : 'Select this SKU into demand'
                                                    }
                                                    className="mt-0.5 w-3.5 h-3.5 rounded border-slate-300 text-blue-700 focus:ring-blue-600 cursor-pointer"
                                                  />
                                                </td>
                                                <td className="pr-2 py-1.5 min-w-0">
                                                  <div
                                                    className={`font-medium leading-snug ${
                                                      !ln.included ? 'line-through text-slate-400' : 'text-slate-900'
                                                    }`}
                                                  >
                                                    {matShort && (
                                                      <span className="inline-block mr-1 px-1 py-0.2 rounded bg-violet-100 border border-violet-300 text-violet-900 font-mono-num font-bold text-[9px]">
                                                        {matShort}
                                                      </span>
                                                    )}
                                                    {ln.productDescription}
                                                  </div>
                                                  <div className="text-[10px] font-mono-num text-slate-500 flex flex-wrap items-center gap-x-1.5 mt-0.5">
                                                    <span>{ln.materialCode}</span>
                                                    {ln.salesOrder && <span>· SO {ln.salesOrder}</span>}
                                                    {ln.orderDate && (
                                                      <span>· {formatDisplayDate(ln.orderDate)}</span>
                                                    )}
                                                    {ln.plantCode && <span>· P:{ln.plantCode}</span>}
                                                    {fgInfo && (
                                                      <span
                                                        className={`px-1.5 py-0.2 rounded border text-[9px] font-semibold leading-tight ${
                                                          fgInfo.isShort
                                                            ? fgInfo.pipeCovered
                                                              ? 'bg-amber-50 border-amber-300 text-amber-800'
                                                              : 'bg-red-50 border-red-300 text-red-800'
                                                            : 'bg-emerald-50 border-emerald-300 text-emerald-800'
                                                        }`}
                                                      >
                                                        FG {fgInfo.readyQty}{' '}
                                                        {fgInfo.isShort
                                                          ? fgInfo.pipeCovered
                                                            ? 'PIPE'
                                                            : `SHORT −${fgInfo.shortQty}`
                                                          : 'OK'}
                                                      </span>
                                                    )}
                                                  </div>
                                                </td>
                                                <td className="px-1.5 py-1.5 text-right font-mono-num text-[10px] text-slate-500 whitespace-nowrap align-middle">
                                                  Avail {ln.maxAvailQty}
                                                </td>
                                                <td className="pr-2 pl-1 py-1.5 whitespace-nowrap align-middle">
                                                  <div className="inline-flex items-center gap-0.5 justify-end font-mono-num">
                                                    <button
                                                      type="button"
                                                      tabIndex={-1}
                                                      onClick={() =>
                                                        handleChangePreviewLineQty(
                                                          ln,
                                                          Math.max(0, (ln.included ? ln.effectiveQty : ln.maxAvailQty) - 10)
                                                        )
                                                      }
                                                      title="Qty −10"
                                                      className="px-1 py-0.5 rounded border border-slate-300 bg-white hover:bg-slate-100 text-slate-700 text-[9.5px] font-semibold"
                                                    >
                                                      −10
                                                    </button>
                                                    <input
                                                      type="number"
                                                      min={0}
                                                      data-qi-det-line={ln.lineId}
                                                      value={ln.included ? ln.effectiveQty : 0}
                                                      onChange={(e) =>
                                                        handleChangePreviewLineQty(
                                                          ln,
                                                          Number(e.target.value)
                                                        )
                                                      }
                                                      onKeyDown={handleSkuQtyKeyDown}
                                                      onFocus={(e) => e.currentTarget.select()}
                                                      aria-label={`Modify qty for ${ln.productDescription}`}
                                                      className={`w-12 px-1 py-0.5 text-right font-mono-num font-bold text-[11px] border rounded focus:outline-none focus:ring-1 focus:ring-blue-600 ${
                                                        isModified
                                                          ? 'border-amber-400 bg-amber-50 text-amber-950'
                                                          : 'border-slate-300 bg-white text-slate-900'
                                                      }`}
                                                    />
                                                    <button
                                                      type="button"
                                                      tabIndex={-1}
                                                      onClick={() =>
                                                        handleChangePreviewLineQty(
                                                          ln,
                                                          (ln.included ? ln.effectiveQty : 0) + 10
                                                        )
                                                      }
                                                      title="Qty +10"
                                                      className="px-1 py-0.5 rounded border border-slate-300 bg-white hover:bg-slate-100 text-slate-700 text-[9.5px] font-semibold"
                                                    >
                                                      +10
                                                    </button>
                                                    {isModified && (
                                                      <button
                                                        type="button"
                                                        tabIndex={-1}
                                                        onClick={() => handleResetPreviewLine(ln.lineId)}
                                                        title={`Reset to full ${ln.maxAvailQty}`}
                                                        className="px-1 py-0.5 rounded border border-amber-300 bg-amber-50 hover:bg-amber-100 text-amber-900 text-[9px] font-semibold"
                                                      >
                                                        Full
                                                      </button>
                                                    )}
                                                    <button
                                                      type="button"
                                                      tabIndex={-1}
                                                      onClick={() => handleDeletePreviewLine(ln)}
                                                      title={`Delete ${ln.productDescription} (niche Restore se wapas layein)`}
                                                      aria-label={`Delete ${ln.productDescription}`}
                                                      className="p-0.5 rounded border border-rose-200 bg-rose-50 hover:bg-rose-100 text-rose-700"
                                                    >
                                                      <Trash2 className="w-2.5 h-2.5" />
                                                    </button>
                                                  </div>
                                                </td>
                                              </tr>
                                            );
                                          })}
                                        </tbody>
                                      </table>
                                    </div>
                                  );
                                })}
                              </div>
                            </div>
                          )}
                        </>
                      )}
                    </div>
                  )}

                  {deletedOrderLines.length > 0 && (
                    <div className="mt-2.5 rounded-md border border-rose-200 bg-rose-50/70 overflow-hidden">
                      <div className="px-2.5 py-1.5 bg-rose-100/80 border-b border-rose-200 flex items-center justify-between gap-2 text-[11px]">
                        <span className="font-semibold text-rose-950">
                          Deleted SKUs ({deletedOrderLines.length})
                        </span>
                        <button
                          type="button"
                          onClick={handleRestoreAllPreviewLines}
                          className="gd-chip-btn inline-flex items-center gap-1 px-2 py-0.5 rounded border border-emerald-300 bg-white hover:bg-emerald-50 text-emerald-800 font-semibold text-[10px]"
                        >
                          <RotateCcw className="w-2.5 h-2.5" />
                          Restore All
                        </button>
                      </div>
                      <div className="max-h-36 overflow-y-auto divide-y divide-rose-100">
                        {deletedOrderLines.map((ln) => (
                          <div
                            key={`del_${ln.lineId}`}
                            className="px-2.5 py-1.5 flex items-center justify-between gap-2 text-[11px]"
                          >
                            <div className="min-w-0">
                              <div className="font-medium text-rose-950 truncate">
                                <span className="font-mono-num font-bold mr-1">
                                  {ln.posCode
                                    ? ln.posCode
                                    : ln.agNo
                                    ? `AG ${ln.agNo}`
                                    : ln.drCode || ln.token}
                                </span>
                                · {ln.productDescription}
                              </div>
                              <div className="text-[10px] font-mono-num text-rose-700 truncate">
                                {ln.materialCode}
                                {ln.salesOrder ? ` · SO ${ln.salesOrder}` : ''} · Qty{' '}
                                {ln.effectiveQty > 0 ? ln.effectiveQty : ln.maxAvailQty}
                              </div>
                            </div>
                            <button
                              type="button"
                              onClick={() => handleRestorePreviewLine(ln)}
                              className="gd-chip-btn inline-flex items-center gap-1 px-2 py-0.5 rounded border border-emerald-300 bg-white hover:bg-emerald-50 text-emerald-800 font-semibold text-[10px] shrink-0"
                            >
                              <RotateCcw className="w-2.5 h-2.5" />
                              Restore
                            </button>
                          </div>
                        ))}
                      </div>
                    </div>
                  )}

                  <div className="pt-2.5 mt-2.5 border-t border-slate-100 flex flex-wrap items-center justify-between gap-2">
                    <div className="text-[11px] font-mono-num text-slate-700">
                      {livePreview.totalQty > 0 ? (
                        <>
                          Ready:{' '}
                          <strong className="text-slate-900">
                            {livePreview.totalQty.toLocaleString()} bags
                          </strong>{' '}
                          ({livePreview.totalMt.toFixed(2)} MT)
                        </>
                      ) : (
                        <span className="text-amber-800 font-semibold">
                          Kam se kam 1 SKU active rakhein
                        </span>
                      )}
                    </div>
                    <button
                      type="button"
                      disabled={livePreview.totalQty <= 0}
                      onClick={() => onGenerateDemand()}
                      className="gd-ui-btn inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 disabled:opacity-45 rounded-md transition-colors"
                    >
                      <Play className="w-3.5 h-3.5" />
                      Create Demand ({livePreview.matchedOrderLines} SKUs)
                    </button>
                  </div>
                </>
              )}
            </section>
          ) : (
            <>
              <div className="gd-form-card bg-slate-50 border border-slate-200 rounded-lg px-4 py-2.5 flex items-center justify-between gap-2 text-xs">
                <span className="text-slate-600">
                  Pre-Demand SKU Order Table <strong>OFF</strong> hai
                </span>
                <button
                  type="button"
                  onClick={() => setOrderSkuInspectorEnabled(true)}
                  className="gd-chip-btn inline-flex items-center gap-1 px-2.5 py-1 rounded border border-emerald-300 bg-emerald-50 hover:bg-emerald-100 text-emerald-900 font-semibold text-[11px]"
                >
                  <SlidersHorizontal className="w-3 h-3" />
                  Turn ON SKU Table
                </button>
              </div>
              {dispatchOperationsPanel}
            </>
          )}

          {displaySize.showVariantFgTable !== false && livePreview.variantBreakdown.length > 0 && (
            <section className="gd-form-card bg-white border border-slate-200 rounded-lg p-3.5">
              <div className="flex flex-wrap items-center justify-between gap-2 mb-2">
                <span className="text-[11px] font-semibold uppercase tracking-wide text-slate-700">
                  Variant-Wise Demand Qty{fgStock.length > 0 ? ' vs Live FG + Mill Pipeline' : ''} ({livePreview.variantBreakdown.length} SKUs)
                </span>
                <div className="flex flex-wrap items-center gap-1.5">
                  {fgStock.length > 0 && onChangeFgDeductionMode && (
                    <select
                      aria-label="Live FG Deduction Mode"
                      value={fgDeductionMode}
                      onChange={(e) => onChangeFgDeductionMode(e.target.value as FgDeductionMode)}
                      title="Choose how Live FG subtracts other planned demands"
                      className="px-1.5 py-0.5 text-[10px] font-medium border border-slate-300 rounded bg-white text-slate-700"
                    >
                      <option value="UNPUNCHED">FG: Post-Upload Active</option>
                      <option value="ALL_ARCHIVE">FG: All Post-Upload</option>
                      <option value="NONE">FG: Raw Stock Only</option>
                    </select>
                  )}
                  {fgStock.length > 0 &&
                    onSyncFgBaselineNow &&
                    fgDeductionMode !== 'NONE' &&
                    livePreview.variantBreakdown.some((v) => v.fgCommittedOther > 0) && (
                      <button
                        type="button"
                        onClick={onSyncFgBaselineNow}
                        title="Treat current FG stock as fresh right now so earlier planned demands do not double-deduct"
                        className="px-1.5 py-0.5 rounded border border-amber-300 bg-amber-50 hover:bg-amber-100 text-[10px] font-semibold text-amber-900"
                      >
                        Sync FG Cutoff Now
                      </button>
                    )}
                  {onOpenPipelineHub && (
                    <button
                      type="button"
                      onClick={onOpenPipelineHub}
                      className="text-[11px] font-semibold text-emerald-700 hover:underline whitespace-nowrap"
                    >
                      + Log Mill Prod / Pipeline
                    </button>
                  )}
                  {livePreview.variantBreakdown.length > 5 && (
                    <button
                      type="button"
                      onClick={() => setShowAllVariantsPreview((v) => !v)}
                      className="text-[11px] font-medium text-blue-700 hover:underline whitespace-nowrap"
                    >
                      {showAllVariantsPreview
                        ? 'Show Top 5'
                        : `Show All (${livePreview.variantBreakdown.length})`}
                    </button>
                  )}
                </div>
              </div>
              <div className="overflow-x-auto bg-white border border-slate-200 rounded">
                <table className="w-full border-collapse text-[11px]">
                  <thead>
                    <tr className="bg-slate-100 text-slate-700">
                      <th className="px-2 py-1 text-left font-semibold border-b border-slate-200">
                        Variant / Material
                      </th>
                      <th className="px-2 py-1 text-right font-semibold border-b border-slate-200 whitespace-nowrap">
                        Demand
                      </th>
                      {fgStock.length > 0 && (
                        <>
                          <th className="px-2 py-1 text-right font-semibold border-b border-slate-200 whitespace-nowrap">
                            Ready FG
                          </th>
                          <th className="px-2 py-1 text-right font-semibold border-b border-slate-200 whitespace-nowrap">
                            +Mill Pipe
                          </th>
                          <th className="px-2 py-1 text-right font-semibold border-b border-slate-200 whitespace-nowrap">
                            Status / Substitute
                          </th>
                        </>
                      )}
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {(showAllVariantsPreview
                      ? livePreview.variantBreakdown
                      : livePreview.variantBreakdown.slice(0, 5)
                    ).map((v) => {
                      const subs =
                        v.isShort && liveFgBalances.length > 0
                          ? findStockSubstitutes({
                              shortMaterialCode: v.materialCode,
                              shortDescription: v.productDescription,
                              liveBalances: liveFgBalances,
                              manualRules: skuSubstitutes,
                            })
                          : [];
                      return (
                        <tr
                          key={v.materialCode}
                          className={v.isShort ? 'bg-red-50/80 text-red-950' : ''}
                        >
                          <td className="px-2 py-1">
                            {(() => {
                              const matShort = getMaterialShortLabel(v.materialCode, shortNameAliases);
                              return matShort ? (
                                <span className="inline-block mr-1.5 px-1.5 py-0.2 rounded bg-violet-100 border border-violet-300 text-violet-900 font-mono-num font-bold text-[10px]">
                                  {matShort}
                                </span>
                              ) : null;
                            })()}
                            <span className="font-medium">{v.productDescription}</span>
                            <span className="text-slate-400 font-mono-num ml-1.5">
                              ({v.materialCode})
                            </span>
                          </td>
                          <td className="px-2 py-1 text-right font-mono-num font-semibold">
                            {v.demandQty}
                          </td>
                          {fgStock.length > 0 && (
                            <>
                              <td
                                className="px-2 py-1 text-right font-mono-num"
                                title={`Physical FG: ${v.fgTotalStock ?? 0} − Post-FG Other Committed: ${v.fgCommittedOther} = Ready: ${v.fgAvailableForDemand ?? 0} (After Current ${v.demandQty} = ${(v.fgNetBalance ?? v.fgAvailableForDemand ?? 0) - v.demandQty})`}
                              >
                                {v.fgAvailableForDemand ?? 0}
                                {v.fgNetBalance !== null &&
                                  v.fgNetBalance !== undefined &&
                                  v.fgNetBalance < 0 && (
                                    <span className="text-[10px] font-semibold text-red-700 ml-1">
                                      ({v.fgNetBalance})
                                    </span>
                                  )}
                                {(v.fgProducedToday || 0) > 0 && (
                                  <span className="text-[10px] text-emerald-700 ml-1">
                                    (+{v.fgProducedToday})
                                  </span>
                                )}
                              </td>
                              <td className="px-2 py-1 text-right font-mono-num text-amber-700">
                                {(v.pipelineQty || 0) > 0
                                  ? `+${v.pipelineQty} (${v.pipelineNextEta || 'Today'})`
                                  : '—'}
                              </td>
                              <td
                                className={`px-2 py-1 text-right font-mono-num font-bold whitespace-nowrap ${
                                  !v.isShort
                                    ? 'text-emerald-700'
                                    : (v.trueNetDeficitQty ?? v.shortageQty) === 0
                                    ? 'text-amber-700'
                                    : 'text-red-700'
                                }`}
                              >
                                {!v.isShort
                                  ? 'OK'
                                  : (v.trueNetDeficitQty ?? v.shortageQty) === 0
                                  ? `PIPE COVERS −${v.shortageQty}`
                                  : `SHORT −${v.shortageQty}`}
                                {v.isShort && subs.length > 0 && (
                                  <div className="text-[10px] font-normal text-blue-700">
                                    Alt: {subs[0].productDescription} ({subs[0].readyAvailable})
                                  </div>
                                )}
                              </td>
                            </>
                          )}
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            </section>
          )}

          {displaySize.showVariantFgTable !== false &&
            hasFgStockData &&
            previewPartyGroups.length > 0 && (
              <section className="gd-form-card bg-white border border-slate-200 rounded-lg p-3.5">
                <div className="flex flex-wrap items-center justify-between gap-2 mb-2">
                  <div className="flex flex-wrap items-center gap-2">
                    <span className="text-[11px] font-semibold uppercase tracking-wide text-slate-700">
                      Agency-Wise Short Variant Check ({previewPartyGroups.length} Agencies)
                    </span>
                    {agencyShortVariantBreakdown.rows.length > 0 ? (
                      <span
                        className={`px-1.5 py-0.5 rounded border text-[10px] font-mono-num font-bold ${
                          agencyShortVariantBreakdown.totalNetDeficitBags > 0
                            ? 'bg-rose-50 border-rose-300 text-rose-800'
                            : 'bg-amber-50 border-amber-300 text-amber-800'
                        }`}
                      >
                        {agencyShortVariantBreakdown.affectedAgencyCount} Agency ·{' '}
                        {agencyShortVariantBreakdown.rows.length} Variant Short (−
                        {agencyShortVariantBreakdown.totalShortBags}b)
                      </span>
                    ) : (
                      <span className="px-1.5 py-0.5 rounded border border-emerald-300 bg-emerald-50 text-emerald-800 text-[10px] font-semibold">
                        0 Short · Sabhi Agency Variants FG me Ready
                      </span>
                    )}
                  </div>

                  {agencyShortVariantBreakdown.rows.length > 0 && (
                    <div className="flex flex-wrap items-center gap-1.5">
                      <button
                        type="button"
                        onClick={() => {
                          for (const r of agencyShortVariantBreakdown.rows) {
                            handleChangeMatrixCellQty(r.lines, r.coveredFg);
                          }
                        }}
                        title="Sabhi short agency-variant rows ko sequential Ready FG qty par trim karein"
                        className="px-2 py-0.5 rounded border border-rose-300 bg-rose-50 hover:bg-rose-100 text-rose-900 text-[10px] font-semibold"
                      >
                        Fit All Short to FG
                      </button>
                      {agencyShortVariantBreakdown.rows.length > 8 && (
                        <button
                          type="button"
                          onClick={() => setShowAllAgencyShortVariants((v) => !v)}
                          className="text-[11px] font-medium text-blue-700 hover:underline whitespace-nowrap"
                        >
                          {showAllAgencyShortVariants
                            ? 'Show Top 8'
                            : `Show All (${agencyShortVariantBreakdown.rows.length})`}
                        </button>
                      )}
                    </div>
                  )}
                </div>

                {agencyShortVariantBreakdown.rows.length > 0 ? (
                  <>
                    {agencyShortVariantBreakdown.agencyRollups.length > 1 && (
                      <div className="flex flex-wrap items-center gap-1 mb-2">
                        <button
                          type="button"
                          onClick={() => setAgencyShortFilterGroupKey('ALL')}
                          className={`px-2 py-0.5 rounded border text-[10px] font-semibold transition-colors ${
                            agencyShortFilterGroupKey === 'ALL'
                              ? 'bg-slate-800 text-white border-slate-800'
                              : 'bg-slate-50 text-slate-700 border-slate-300 hover:bg-slate-100'
                          }`}
                        >
                          All Short ({agencyShortVariantBreakdown.rows.length})
                        </button>
                        {agencyShortVariantBreakdown.agencyRollups.map((ag) => {
                          const isSelected = agencyShortFilterGroupKey === ag.groupKey;
                          return (
                            <button
                              key={`ag_short_pill_${ag.groupKey}`}
                              type="button"
                              onClick={() =>
                                setAgencyShortFilterGroupKey((prev) =>
                                  prev === ag.groupKey ? 'ALL' : ag.groupKey
                                )
                              }
                              title={`${ag.partyName}: ${ag.shortVariantCount} variant short (−${ag.totalShortBags} bags)`}
                              className={`px-2 py-0.5 rounded border text-[10px] font-mono-num font-semibold transition-colors ${
                                isSelected
                                  ? 'bg-rose-700 text-white border-rose-700'
                                  : 'bg-rose-50/70 text-rose-900 border-rose-200 hover:bg-rose-100'
                              }`}
                            >
                              #{ag.seqIdx} {ag.partyNick || ag.code} · {ag.shortVariantCount}v (−
                              {ag.totalShortBags}b)
                            </button>
                          );
                        })}
                      </div>
                    )}

                    <div className="overflow-x-auto bg-white border border-slate-200 rounded">
                      <table className="w-full border-collapse text-[11px]">
                        <thead>
                          <tr className="bg-slate-100 text-slate-700">
                            <th className="px-2 py-1 text-left font-semibold border-b border-slate-200 whitespace-nowrap">
                              Agency (Typed Seq)
                            </th>
                            <th className="px-2 py-1 text-left font-semibold border-b border-slate-200">
                              Short Variant / SKU
                            </th>
                            <th className="px-2 py-1 text-right font-semibold border-b border-slate-200 whitespace-nowrap">
                              Need
                            </th>
                            <th className="px-2 py-1 text-right font-semibold border-b border-slate-200 whitespace-nowrap">
                              FG Cover
                            </th>
                            <th className="px-2 py-1 text-right font-semibold border-b border-slate-200 whitespace-nowrap">
                              Short Bags
                            </th>
                            <th className="px-2 py-1 text-right font-semibold border-b border-slate-200 whitespace-nowrap">
                              Quick Fix
                            </th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-100">
                          {(() => {
                            const filtered =
                              agencyShortFilterGroupKey !== 'ALL' &&
                              agencyShortVariantBreakdown.agencyRollups.some(
                                (a) => a.groupKey === agencyShortFilterGroupKey
                              )
                                ? agencyShortVariantBreakdown.rows.filter(
                                    (r) => r.groupKey === agencyShortFilterGroupKey
                                  )
                                : agencyShortVariantBreakdown.rows;
                            const visibleRows = showAllAgencyShortVariants
                              ? filtered
                              : filtered.slice(0, 8);
                            return visibleRows.map((row) => {
                              const isPipeCovered = row.netDeficit === 0 && row.pipeCovered > 0;
                              return (
                                <tr
                                  key={row.id}
                                  className={
                                    isPipeCovered
                                      ? 'bg-amber-50/70 text-amber-950'
                                      : 'bg-rose-50/75 text-rose-950'
                                  }
                                >
                                  <td className="px-2 py-1 align-top">
                                    <div className="font-semibold text-slate-900 leading-tight">
                                      <span className="font-mono-num text-indigo-800 mr-1">
                                        #{row.seqIdx}
                                      </span>
                                      <span>{row.partyNick || row.partyName}</span>
                                    </div>
                                    <div className="text-[10px] text-slate-500 font-mono-num truncate max-w-[175px]">
                                      {row.code}
                                      {row.partyNick ? ` · ${row.partyName}` : ''}
                                    </div>
                                  </td>
                                  <td className="px-2 py-1 align-top">
                                    <div className="font-medium leading-tight">
                                      {row.matShort && (
                                        <span className="inline-block mr-1 px-1 py-0 rounded bg-violet-100 border border-violet-300 text-violet-900 font-mono-num font-bold text-[9.5px]">
                                          {row.matShort}
                                        </span>
                                      )}
                                      {row.productDescription}
                                    </div>
                                    <div className="text-[10px] text-slate-400 font-mono-num">
                                      {row.materialCode} · Total Ready FG: {row.readyTotal}b
                                    </div>
                                  </td>
                                  <td className="px-2 py-1 text-right font-mono-num font-semibold align-top">
                                    {row.needQty}
                                  </td>
                                  <td className="px-2 py-1 text-right font-mono-num text-emerald-800 font-semibold align-top">
                                    {row.coveredFg}
                                  </td>
                                  <td
                                    className={`px-2 py-1 text-right font-mono-num font-bold whitespace-nowrap align-top ${
                                      isPipeCovered ? 'text-amber-700' : 'text-red-700'
                                    }`}
                                  >
                                    −{row.shortQty}b
                                    {row.pipeCovered > 0 && (
                                      <div className="text-[9.5px] font-medium text-amber-800">
                                        {row.netDeficit === 0
                                          ? `Pipe covers +${row.pipeCovered}b`
                                          : `Pipe +${row.pipeCovered}b · Net −${row.netDeficit}b`}
                                      </div>
                                    )}
                                  </td>
                                  <td className="px-2 py-1 text-right align-top whitespace-nowrap">
                                    <button
                                      type="button"
                                      onClick={() =>
                                        handleChangeMatrixCellQty(row.lines, row.coveredFg)
                                      }
                                      title={`${row.partyName} ke ${row.productDescription} ko ${row.needQty}b se ${row.coveredFg}b (Ready FG) par set karein`}
                                      className="px-1.5 py-0.5 rounded border border-rose-300 bg-white hover:bg-rose-100 text-rose-900 font-mono-num text-[10px] font-semibold"
                                    >
                                      {row.coveredFg === 0 ? 'Set 0' : `Fit ${row.coveredFg}b`}
                                    </button>
                                  </td>
                                </tr>
                              );
                            });
                          })()}
                        </tbody>
                      </table>
                    </div>
                  </>
                ) : (
                  <p className="text-[11px] text-emerald-800">
                    Current demand sequence ke sabhi {previewPartyGroups.length} agencies ke variants Ready FG stock se cover ho rahe hain.
                  </p>
                )}
              </section>
            )}
        </div>
      </div>

      {/* Carry-Forward / Postponed Demands Priority Strip */}
      {displaySize.showQueueStrips !== false && yesterdayCarryForwardItems.length > 0 && (
        <div className="no-print bg-amber-50 border border-amber-300 rounded-lg px-4 py-2.5 flex flex-wrap items-center justify-between gap-2 text-xs">
          <div className="flex flex-wrap items-center gap-2">
            <span className="inline-flex items-center gap-1.5 font-semibold text-amber-950">
              <Clock className="w-3.5 h-3.5 text-amber-700" />
              Carry-Forward Queue ({yesterdayCarryForwardItems.length} demands ·{' '}
              {yesterdayCarryForwardItems.reduce((s, x) => s + x.bags, 0).toLocaleString()} bags):
            </span>
            {yesterdayCarryForwardItems.slice(0, 6).map((item) => (
              <button
                key={item.demandId}
                type="button"
                onClick={() => onLoadCarryForwardDemand?.(item.demandId)}
                title={`${item.kind === 'POSTPONED' ? 'Postponed / Hold Truck' : 'Short Cut'} (${item.dateIso}) · Parties: ${item.drTokens.join(', ')}${item.reason ? ` · ${item.reason}` : ''} — Click to assign today's Gaadi`}
                className="gd-chip-btn inline-flex items-center gap-1.5 px-2.5 py-1 rounded bg-white border border-amber-300 hover:bg-amber-100 text-amber-950 font-mono-num font-semibold transition-colors"
              >
                <span>{item.vehicleNo}</span>
                <span className="text-amber-700">· {item.bags}b</span>
              </button>
            ))}
          </div>
          <span className="text-[11px] text-amber-800">
            Click demand to assign today&apos;s Gaadi &amp; bill
          </span>
        </div>
      )}

      {/* Empty Truck Gate Queue Priority Bar (Token #1, #2, #3...) */}
      {displaySize.showQueueStrips !== false && waitingGateQueue.length > 0 && (
        <div className="no-print bg-indigo-50/80 border border-indigo-200 rounded-lg px-4 py-2.5 flex flex-wrap items-center justify-between gap-2 text-xs">
          <div className="flex flex-wrap items-center gap-2">
            <span className="inline-flex items-center gap-1.5 font-semibold text-indigo-950">
              <Truck className="w-3.5 h-3.5 text-indigo-700" />
              Gate Waiting Queue ({waitingGateQueue.length}):
            </span>
            {waitingGateQueue.slice(0, 6).map((q) => (
              <button
                key={q.id}
                type="button"
                onClick={() => {
                  playSoundFx('scanner_beep');
                  if (q.capacityMt && q.capacityMt > 0) setQuickCapMt(q.capacityMt);
                  if (onAssignGateQueueVehicle) onAssignGateQueueVehicle(q);
                  else onChangeVehicleNo(q.vehicleNo);
                }}
                title={`Click to assign Gate Token #${q.tokenNo} (${q.vehicleNo}${
                  q.driverName ? ` · Driver: ${q.driverName}` : ''
                }${q.transporterName ? ` · ${q.transporterName}` : ''})`}
                className="gd-chip-btn inline-flex items-center gap-1.5 px-2.5 py-1 rounded bg-white border border-indigo-300 hover:bg-indigo-100 text-indigo-950 font-mono-num font-semibold transition-colors"
              >
                <span className="px-1 py-0.2 bg-indigo-700 text-white rounded text-[10px]">
                  #{q.tokenNo}
                </span>
                <span>{q.vehicleNo}</span>
                {q.capacityMt ? <span className="text-slate-500">({q.capacityMt}T)</span> : null}
              </button>
            ))}
          </div>
          <span className="text-[11px] text-indigo-800">
            Click earliest token to assign truck &amp; avoid detention
          </span>
        </div>
      )}

      {/* Persistent Background / Watch Folder VL06O Match Result Quick-Open Strip */}
      {lastSapRecoSnapshot && onOpenLastSapReco && (
        <div className="no-print bg-white border border-blue-200 rounded-lg px-4 py-2.5 flex flex-wrap items-center justify-between gap-2 text-xs">
          <div className="flex flex-wrap items-center gap-x-3 gap-y-1 min-w-0">
            <span className="inline-flex items-center gap-1.5 font-semibold text-blue-950">
              <FileSpreadsheet className="w-4 h-4 text-blue-700 shrink-0" />
              <span>
                VL06O Match Ready ({lastSapRecoSnapshot.source === 'WATCH' ? 'Watch Auto-Sync' : 'Last Reco'}):
              </span>
            </span>
            <span className="font-mono-num text-slate-800 font-semibold truncate max-w-[220px]" title={lastSapRecoSnapshot.fileName}>
              {lastSapRecoSnapshot.fileName}
            </span>
            <span className="text-slate-600 font-mono-num">
              Matched <strong className="text-emerald-700">{lastSapRecoSnapshot.result.demandMatches.length}</strong>
              {' · '}
              Mismatches <strong className={lastSapRecoSnapshot.result.mismatches.length > 0 ? 'text-red-700' : 'text-slate-800'}>{lastSapRecoSnapshot.result.mismatches.length}</strong>
              {' · '}
              Unmatched <strong className="text-amber-800">{lastSapRecoSnapshot.result.unmatchedSapRows.length}</strong>
              {(lastSapRecoSnapshot.result.earlierDateUnmatchedBags || 0) > 0 && (
                <>
                  {' · '}
                  Kal Excluded <strong className="text-slate-700">{lastSapRecoSnapshot.result.earlierDateUnmatchedBags}b</strong>
                </>
              )}
            </span>
          </div>
          <div className="flex flex-wrap items-center gap-1.5 shrink-0">
            {lastSapRecoSnapshot.result.mismatches.length > 0 && (
              <button
                type="button"
                onClick={() => onOpenLastSapReco('mismatches')}
                className="gd-chip-btn px-2.5 py-1 rounded border border-red-300 bg-red-50 hover:bg-red-100 text-red-900 font-semibold"
              >
                View Mismatches ({lastSapRecoSnapshot.result.mismatches.length})
              </button>
            )}
            <button
              type="button"
              onClick={() => onOpenLastSapReco('date_summary')}
              className="gd-chip-btn px-2.5 py-1 rounded border border-indigo-300 bg-indigo-50 hover:bg-indigo-100 text-indigo-900 font-semibold"
            >
              Date Reco Sheet
            </button>
            <button
              type="button"
              onClick={() => onOpenLastSapReco('matches')}
              className="gd-chip-btn px-3 py-1 rounded bg-blue-700 hover:bg-blue-800 text-white font-semibold"
            >
              Open Full Match Result →
            </button>
          </div>
        </div>
      )}

      {/* Quantitative KPI Strip */}
      {displaySize.showKpiStrip !== false && (
      <div className="gd-kpi-strip grid grid-cols-2 lg:grid-cols-4 border border-slate-200 bg-white rounded-lg divide-y lg:divide-y-0 lg:divide-x divide-slate-200">
        <div className="gd-kpi-card p-4">
          <div className="gd-kpi-label text-xs font-medium text-slate-500">SAP Open Qty (Pending)</div>
          <div className="mt-1 flex items-baseline gap-2 flex-wrap">
            <span className="gd-kpi-val text-2xl font-semibold text-slate-900 font-mono-num">
              <AnimatedNumber value={metrics.totalSapOpen} />
            </span>
            <span className="text-xs text-slate-500 font-mono-num">
              / {cleanedData.length} lines
            </span>
          </div>
        </div>
        <div className="gd-kpi-card p-4">
          <div className="gd-kpi-label text-xs font-medium text-slate-500">Unplanned Qty Available</div>
          <div className="mt-1 flex items-baseline gap-2 flex-wrap">
            <span className="gd-kpi-val text-2xl font-semibold text-blue-700 font-mono-num">
              <AnimatedNumber value={metrics.totalUnplannedAvail} />
            </span>
            <span className="text-xs text-slate-500">
              {unplannedAgencies.length} parties ready
            </span>
          </div>
        </div>
        <div className={`gd-kpi-card p-4 ${activePlanDateIso !== todayIso ? 'bg-amber-50/45' : ''}`}>
          <div className="gd-kpi-label text-xs font-medium text-slate-500 flex items-center justify-between gap-1">
            <span>
              Archived Planned ({activePlanDateIso === todayIso ? `Today ${formatDisplayDate(todayIso)}` : formatDisplayDate(activePlanDateIso)})
            </span>
          </div>
          <div className="mt-1 flex items-baseline gap-2 flex-wrap">
            <span className="gd-kpi-val text-2xl font-semibold text-slate-900 font-mono-num">
              <AnimatedNumber value={metrics.selectedDateArchivedQty} />
            </span>
            <span className="text-xs text-slate-500 font-mono-num">
              {metrics.selectedDateDemands} demands
            </span>
          </div>
          {metrics.otherDatesDemands > 0 && (
            <div className="text-[11px] text-slate-500 font-mono-num mt-0.5">
              {activePlanDateIso === todayIso
                ? `Other dates: ${metrics.otherDatesArchivedQty.toLocaleString()}b (${metrics.otherDatesDemands})`
                : `Today (${formatDisplayDate(todayIso)}): ${metrics.todayArchivedQty.toLocaleString()}b (${metrics.todayDemands})`}
            </div>
          )}
        </div>
        <div className={`gd-kpi-card p-4 ${activePlanDateIso !== todayIso ? 'bg-amber-50/45' : ''}`}>
          <div className="gd-kpi-label text-xs font-medium text-slate-500">
            Vehicles ({activePlanDateIso === todayIso ? 'Today' : formatDisplayDate(activePlanDateIso)})
          </div>
          <div className="mt-1 flex items-baseline gap-2 flex-wrap">
            <span className="gd-kpi-val text-2xl font-semibold text-slate-900 font-mono-num">
              <AnimatedNumber value={metrics.selectedDateVehicles} />
            </span>
            <span className="text-xs text-slate-500">
              gaadis{metrics.uniqueVehicles !== metrics.selectedDateVehicles ? ` (${metrics.uniqueVehicles} total)` : ''}
            </span>
          </div>
        </div>
      </div>
      )}

      {/* Row 2: Secondary Planning Tools (Load Target, Variant FG Stock & Pending Party Picker) + Dispatch Operations */}
      <div
        ref={bottomSplitContainerRef}
        className="flex flex-col lg:flex-row items-start gap-4 lg:gap-0"
      >
        <section
          className={`gd-form-card ${
            orderSkuInspectorEnabled ? 'gd-qi-bottom-split-left' : 'w-full'
          } min-w-0 bg-white border border-slate-200 rounded-lg p-5 space-y-5`}
        >
            {/* Load Target, FG Stock Check & Smart Dispatch Alerts (placed cleanly below Row 1 inputs) */}
            {(livePreview.totalQty > 0 ||
              displaySize.showOptimizerStrips !== false ||
              holdHits.length > 0 ||
              creditAlertHits.length > 0 ||
              sameDayDoubleHits.length > 0 ||
              duplicatePendingHits.length > 0 ||
              livePreview.unmatchedTokens.length > 0) && (
              <div className="rounded-lg border border-slate-200 bg-slate-50/70 px-3.5 py-2.5 space-y-2.5">
                {displaySize.showOptimizerStrips !== false && (
                  <>
                    <div className="flex flex-wrap items-center justify-between gap-2 text-[11px]">
                      <div className="flex flex-wrap items-center gap-1.5">
                        <span className="text-slate-600 font-medium">Target Truck:</span>
                        {[0, 9, 12, 16, 20, 25].map((cap) => (
                          <button
                            key={cap}
                            type="button"
                            onClick={() => setQuickCapMt(cap)}
                            className={`gd-chip-btn px-2 py-0.5 rounded border font-mono-num ${
                              quickCapMt === cap
                                ? 'bg-slate-900 text-white border-slate-900'
                                : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-100'
                            }`}
                          >
                            {cap === 0 ? 'Auto' : `${cap}T`}
                          </button>
                        ))}
                        <label className="inline-flex items-center gap-1 text-slate-600 ml-1">
                          <span>Max Bags:</span>
                          <input
                            type="number"
                            min={0}
                            step={20}
                            value={quickMaxBags || ''}
                            onChange={(e) => setQuickMaxBags(Math.max(0, Number(e.target.value) || 0))}
                            placeholder="e.g. 340"
                            className="gd-chip-btn w-16 max-w-full px-1.5 py-0.5 border border-slate-300 rounded font-mono-num bg-white"
                          />
                        </label>
                      </div>
                      {liveFgQuickSummary && (
                        <div className="flex flex-wrap items-center gap-2 text-[11px] font-mono-num text-slate-700">
                          <span>
                            Live FG:{' '}
                            <strong className="text-sky-800">
                              {liveFgQuickSummary.liveReadyTotal.toLocaleString()}
                            </strong>
                            {liveFgQuickSummary.committedTotal > 0
                              ? `/${liveFgQuickSummary.physicalTotal.toLocaleString()}`
                              : ''}
                          </span>
                          {onOpenPipelineHub && (
                            <button
                              type="button"
                              onClick={onOpenPipelineHub}
                              className="gd-chip-btn inline-flex items-center gap-1 px-2 py-0.5 rounded border border-emerald-200 bg-white text-[11px] font-semibold text-emerald-800 hover:bg-emerald-50"
                            >
                              Live FG &amp; Mill →
                            </button>
                          )}
                        </div>
                      )}
                    </div>

                    {livePreview.totalMt > 0 && quickCapMt > 0 && (
                      <TruckLoadGauge
                        totalMt={livePreview.totalMt}
                        capacityMt={quickCapMt}
                        totalBags={livePreview.totalQty}
                        maxBags={quickMaxBags}
                      />
                    )}

                    {livePreview.totalMt > 0 && (
                      <TruckCostOptimizerCard
                        totalMt={livePreview.totalMt}
                        totalBags={livePreview.totalQty}
                        vehicleDirectory={vehicleDirectory}
                        compact
                      />
                    )}

                    {(previewPlantItems.length > 0 || previewDistItems.length > 0) && (
                      <div className="flex flex-wrap items-center gap-x-4 gap-y-1.5 pt-1 border-t border-slate-200/70 text-[11px]">
                        {previewPlantItems.length > 0 && (
                          <div className="flex flex-wrap items-center gap-1.5">
                            <span className="text-slate-500 font-medium">Plants:</span>
                            {previewPlantItems.map((p) => (
                              <span
                                key={p.plantCode}
                                style={{
                                  backgroundColor: p.style.bgCss,
                                  color: p.style.textCss,
                                  borderColor: p.style.borderCss,
                                }}
                                className="gd-chip-btn inline-flex items-center gap-1 px-1.5 py-0.5 rounded border font-mono-num font-semibold text-[10px]"
                                title={`Plant ${p.plantCode}: ${p.qty.toLocaleString()} units`}
                              >
                                <span
                                  style={{ backgroundColor: p.style.dotCss }}
                                  className="w-1.5 h-1.5 rounded-sm shrink-0"
                                />
                                {p.style.shortCode}:{p.style.code} · {p.qty.toLocaleString()}
                              </span>
                            ))}
                          </div>
                        )}
                        {previewDistItems.length > 0 && (
                          <div className="flex flex-wrap items-center gap-1.5">
                            <span className="text-slate-500 font-medium">Dist. Chl:</span>
                            {previewDistItems.map((d) => (
                              <span
                                key={d.distChannel}
                                style={{
                                  backgroundColor: d.style.bgCss,
                                  color: d.style.textCss,
                                  borderColor: d.style.borderCss,
                                }}
                                className="gd-chip-btn inline-flex items-center gap-1 px-1.5 py-0.5 rounded border font-mono-num font-semibold text-[10px]"
                                title={`Distribution Channel ${d.distChannel}: ${d.qty.toLocaleString()} units`}
                              >
                                <span
                                  style={{ backgroundColor: d.style.dotCss }}
                                  className="w-1.5 h-1.5 rounded-sm shrink-0"
                                />
                                DC {d.style.code} · {d.qty.toLocaleString()}
                              </span>
                            ))}
                          </div>
                        )}
                      </div>
                    )}
                  </>
                )}

                {holdHits.length > 0 && (
                  <div className="p-2 rounded bg-red-100 border border-red-300 text-[11px] text-red-900 font-medium">
                    <strong>HOLD PARTY ALERT:</strong>{' '}
                    {holdHits.map((h) => `${h.drCode} (${h.note})`).join(' · ')}
                  </div>
                )}

                {creditAlertHits.length > 0 && (
                  <div className="p-2.5 rounded bg-red-50 border border-red-300 text-[11px] text-red-950 font-medium">
                    <strong>SAP CREDIT-BLOCK / OVERDUE ALERT ({creditAlertHits.length}):</strong>{' '}
                    {creditAlertHits
                      .map(
                        (c) =>
                          `${c.drCode || c.partyName} (${c.partyName}): ${c.creditBlock}${
                            c.overdueDays > 0 ? ` · ${c.overdueDays}d overdue` : ''
                          }${c.overdueAmount > 0 ? ` · ₹${c.overdueAmount.toLocaleString()}` : ''}`
                      )
                      .join(' | ')}
                  </div>
                )}

                {sameDayDoubleHits.length > 0 && (
                  <div className="p-2 rounded bg-amber-100 border border-amber-300 text-[11px] text-amber-950 font-medium">
                    <strong>Same-Day Double-Load Check:</strong>{' '}
                    {sameDayDoubleHits
                      .slice(0, 3)
                      .map((h) => `${h.drCode} already on ${h.vehicleNo} (${h.qty} bags today)`)
                      .join(' · ')}
                  </div>
                )}

                {duplicatePendingHits.length > 0 && (
                  <div className="p-2 rounded bg-orange-50 border border-orange-300 text-[11px] text-orange-950 font-medium">
                    <strong>Duplicate Pending Order Alert ({duplicatePendingHits.length}):</strong>{' '}
                    {duplicatePendingHits
                      .map(
                        (d) =>
                          `${d.drCode} (${d.materialCode} · ${d.qtyEach}b same qty in ${d.salesOrders.join(', ')})`
                      )
                      .join(' | ')}
                  </div>
                )}

                {displaySize.showOptimizerStrips !== false && smallBagMergers.length > 0 && (
                  <div className="flex flex-wrap items-center gap-1.5 text-[11px]">
                    <span className="font-semibold text-blue-800">
                      Chhota-Bag Merger (≤20 bags):
                    </span>
                    {smallBagMergers.map((m) => (
                      <button
                        key={m.token + m.drCode}
                        type="button"
                        onClick={() => handleAppendToken(m.token)}
                        className="gd-chip-btn px-2 py-0.5 rounded bg-white border border-blue-200 text-blue-800 hover:bg-blue-50 font-mono-num"
                      >
                        + {m.token} ({m.availQty})
                      </button>
                    ))}
                  </div>
                )}

                {displaySize.showOptimizerStrips !== false && underLoadTopups.length > 0 && (
                  <div className="flex flex-wrap items-center gap-1.5 text-[11px] p-2 rounded bg-emerald-50/80 border border-emerald-200">
                    <span className="font-semibold text-emerald-900">
                      Under-Load Top-up ({(quickCapMt - livePreview.totalMt).toFixed(2)} MT free):
                    </span>
                    {underLoadTopups.map((c) => (
                      <button
                        key={`${c.drCode}_${c.token}`}
                        type="button"
                        onClick={() => handleAppendToken(c.token)}
                        title={`${c.partyName} · Route ${c.route || '—'} · ${c.availBags} bags (${c.availMt.toFixed(2)} MT)`}
                        className="gd-chip-btn px-2 py-0.5 rounded bg-white border border-emerald-300 text-emerald-900 hover:bg-emerald-100 font-mono-num"
                      >
                        + {c.token} · {c.availMt.toFixed(2)}T ({c.availBags}b
                        {c.isAdjacentRoute ? ` · Adj ${c.route}` : c.route ? ` · ${c.route}` : ''})
                      </button>
                    ))}
                  </div>
                )}

                {livePreview.unmatchedTokens.length > 0 && (
                  <div className="text-[11px] text-amber-800 font-medium">
                    Not matched / 0 pending:{' '}
                    <span className="font-mono-num">{livePreview.unmatchedTokens.join(', ')}</span>
                  </div>
                )}
              </div>
            )}

            {/* Interactive Pending Party Picker */}
            <div className="pt-2 border-t border-slate-100">
              <div className="flex flex-wrap items-center justify-between gap-2 mb-2">
                <span className="text-xs font-medium text-slate-600">
                  Unplanned Pending Parties{routeFilter ? ` (Route ${routeFilter})` : ''} — click to append in loading order
                </span>
                <div className="flex flex-wrap items-center gap-2 shrink-0">
                  {unplannedAgencies.length > 0 && (
                    <>
                      <button
                        type="button"
                        onClick={() => setSortByOldest((v) => !v)}
                        title="Sabse purane Pending Sales Order (FIFO) sabse upar dikhayein"
                        className={`gd-ui-btn px-2 py-1 text-[11px] font-semibold rounded border transition-colors whitespace-nowrap ${
                          sortByOldest
                            ? 'bg-amber-700 text-white border-amber-700'
                            : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
                        }`}
                      >
                        Oldest First (FIFO)
                      </button>
                      <div className="relative">
                        <Search className="w-3 h-3 text-slate-400 absolute left-2 top-1/2 -translate-y-1/2" />
                        <input
                          type="text"
                          value={partyPickerSearch}
                          onChange={(e) => setPartyPickerSearch(e.target.value)}
                          placeholder="Search AG / DR / POS..."
                          className="gd-chip-btn pl-6 pr-2 py-1 text-[11px] border border-slate-300 rounded w-36 max-w-full bg-white focus:outline-none focus:ring-1 focus:ring-blue-600"
                        />
                      </div>
                    </>
                  )}
                  {onOpenSkippedDrawer && (
                    <button
                      type="button"
                      onClick={onOpenSkippedDrawer}
                      title="Fast Search & Multi-Select Skipped Orders Drawer [Ctrl+Alt+S]"
                      className="gd-ui-btn inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold text-amber-900 bg-amber-50 hover:bg-amber-100 border border-amber-300 rounded transition-colors whitespace-nowrap"
                    >
                      <ListPlus className="w-3 h-3" />
                      Fast Skipped
                      <kbd className="hidden sm:inline px-1 py-0.2 text-[9px] font-mono-num bg-white border border-amber-300 rounded">
                        Ctrl+Alt+S
                      </kbd>
                    </button>
                  )}
                  {fifoAutoFill.tokens.length > 0 && (
                    <button
                      type="button"
                      onClick={handleAutoFillTruckFifo}
                      title={`1-Click Auto-Fill Truck up to ${effectiveAutoFillCapMt} MT in FIFO order (skips HOLD / Credit-Blocked)`}
                      className="gd-ui-btn inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold text-emerald-900 bg-emerald-50 hover:bg-emerald-100 border border-emerald-300 rounded transition-colors whitespace-nowrap"
                    >
                      <Zap className="w-3.5 h-3.5 text-emerald-700" />
                      <span>
                        Auto-Fill {effectiveAutoFillCapMt}T ({fifoAutoFill.tokens.length} · +
                        {fifoAutoFill.totalAddedMt}T)
                      </span>
                    </button>
                  )}
                  {remainingToQueue.length > 0 && (
                    <button
                      type="button"
                      onClick={handleQueueAllUnplanned}
                      title="Queue all remaining unplanned parties [Ctrl+Alt+N]"
                      className="gd-ui-btn inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold text-blue-700 bg-blue-50 hover:bg-blue-100 border border-blue-200 rounded transition-colors whitespace-nowrap"
                    >
                      <ListPlus className="w-3.5 h-3.5" />
                      {partyPickerSearch.trim()
                        ? `Queue Filtered (${remainingToQueue.length})`
                        : `Queue All (${remainingToQueue.length})`}
                      <kbd className="hidden sm:inline px-1 py-0.2 text-[9px] font-mono-num bg-white border border-blue-200 rounded">
                        Ctrl+Alt+N
                      </kbd>
                    </button>
                  )}
                  {onManualCleanSalesOrders && cleanedData.length > 0 && (
                    <button
                      type="button"
                      onClick={onManualCleanSalesOrders}
                      title="Manual Sale Order Clean: 0 qty / junk rows hatayein, duplicate partial SO clean karein, aur route/date normalize karein"
                      className="gd-ui-btn inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold text-teal-900 bg-teal-50 hover:bg-teal-100 border border-teal-300 rounded transition-colors whitespace-nowrap"
                    >
                      <Sparkles className="w-3 h-3 text-teal-700" />
                      Sale Order Clean
                    </button>
                  )}
                  {onOpenSapSummary && cleanedData.length > 0 && (
                    <button
                      type="button"
                      onClick={() => onOpenSapSummary('summary')}
                      title="Open SAP Clean Summary & Missing Route Fixer"
                      className="gd-ui-btn inline-flex items-center gap-1 px-2 py-1 text-[11px] font-medium text-slate-700 bg-white hover:bg-slate-50 border border-slate-300 rounded transition-colors whitespace-nowrap"
                    >
                      <FileSpreadsheet className="w-3 h-3 text-slate-600" />
                      SAP Summary
                    </button>
                  )}
                  {onOpenMultiSapDrop && (
                    <button
                      type="button"
                      onClick={onOpenMultiSapDrop}
                      title="Drop Pending + FG + VL06O files together for auto-classified sequential sync"
                      className="gd-ui-btn inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold text-blue-900 bg-blue-50 hover:bg-blue-100 border border-blue-300 rounded transition-colors whitespace-nowrap"
                    >
                      <Upload className="w-3 h-3 text-blue-700" />
                      Multi-Drop SAP
                    </button>
                  )}
                  {onOpenDailyAudit && (
                    <button
                      type="button"
                      onClick={onOpenDailyAudit}
                      title="Run 1-Click Daily Dispatch Audit & Sanity Check"
                      className={`gd-ui-btn inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold border rounded transition-colors whitespace-nowrap ${
                        dailyAuditCount > 0
                          ? 'text-red-900 bg-red-50 hover:bg-red-100 border-red-300'
                          : 'text-emerald-900 bg-emerald-50 hover:bg-emerald-100 border-emerald-300'
                      }`}
                    >
                      <ShieldAlert className="w-3 h-3" />
                      Audit ({dailyAuditCount})
                    </button>
                  )}
                  <span className="text-xs text-slate-400 font-mono-num">
                    {visibleUnplannedAgencies.length}
                    {partyPickerSearch.trim() || ageFilter !== 'ALL' ? `/${unplannedAgencies.length}` : ''} available
                  </span>
                </div>
              </div>

              {(unplannedAgeCounts.fresh > 0 ||
                unplannedAgeCounts.aging > 0 ||
                unplannedAgeCounts.urgent > 0) && (
                <div className="mb-2 flex flex-wrap items-center gap-1.5 text-[11px]">
                  <span className="font-semibold text-slate-500">Order Ageing:</span>
                  <button
                    type="button"
                    onClick={() => setAgeFilter('ALL')}
                    className={`gd-chip-btn px-2 py-0.5 rounded border font-medium transition-colors ${
                      ageFilter === 'ALL'
                        ? 'bg-slate-900 text-white border-slate-900'
                        : 'bg-white text-slate-600 border-slate-300 hover:bg-slate-50'
                    }`}
                  >
                    All ({unplannedAgencies.length})
                  </button>
                  <button
                    type="button"
                    onClick={() => setAgeFilter((v) => (v === 'FRESH' ? 'ALL' : 'FRESH'))}
                    className={`gd-chip-btn px-2 py-0.5 rounded border font-semibold transition-colors ${
                      ageFilter === 'FRESH'
                        ? 'bg-emerald-700 text-white border-emerald-700'
                        : 'bg-emerald-50 text-emerald-800 border-emerald-200 hover:bg-emerald-100'
                    }`}
                  >
                    0–1d Fresh ({unplannedAgeCounts.fresh})
                  </button>
                  <button
                    type="button"
                    onClick={() => setAgeFilter((v) => (v === 'AGING' ? 'ALL' : 'AGING'))}
                    className={`gd-chip-btn px-2 py-0.5 rounded border font-semibold transition-colors ${
                      ageFilter === 'AGING'
                        ? 'bg-amber-600 text-white border-amber-600'
                        : 'bg-amber-50 text-amber-900 border-amber-200 hover:bg-amber-100'
                    }`}
                  >
                    2–3d Aging ({unplannedAgeCounts.aging})
                  </button>
                  <button
                    type="button"
                    onClick={() => setAgeFilter((v) => (v === 'URGENT' ? 'ALL' : 'URGENT'))}
                    className={`gd-chip-btn px-2 py-0.5 rounded border font-semibold transition-colors ${
                      ageFilter === 'URGENT'
                        ? 'bg-red-700 text-white border-red-700'
                        : 'bg-red-50 text-red-800 border-red-200 hover:bg-red-100'
                    }`}
                  >
                    4+d Urgent ({unplannedAgeCounts.urgent})
                  </button>
                </div>
              )}

              {selectedPartyOrder.length > 0 && (
                <div className="mb-2 px-3 py-2 rounded-md bg-blue-50 border border-blue-200 flex flex-wrap items-center justify-between gap-2 text-xs">
                  <div className="flex flex-wrap items-center gap-1.5 min-w-0">
                    <span className="font-semibold text-blue-950">Checked Order:</span>
                    {selectedPartyOrder.map((tok, i) => (
                      <span
                        key={`${tok}_${i}`}
                        className="inline-flex items-center gap-1 px-1.5 py-0.5 rounded bg-white border border-blue-200 text-blue-900 font-mono-num text-[11px]"
                      >
                        <span className="text-[9px] text-blue-600 font-bold">#{i + 1}</span>
                        {tok}
                      </span>
                    ))}
                  </div>
                  <div className="flex items-center gap-1.5 shrink-0">
                    <button
                      type="button"
                      onClick={handleAddSelectedPartiesInOrder}
                      className="px-2.5 py-1 text-[11px] font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded transition-colors whitespace-nowrap"
                    >
                      Add Selected ({selectedPartyOrder.length}) in Order
                    </button>
                    <button
                      type="button"
                      onClick={() => setSelectedPartyOrder([])}
                      className="px-2 py-1 text-[11px] font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded transition-colors whitespace-nowrap"
                    >
                      Clear Checks
                    </button>
                  </div>
                </div>
              )}

              {visibleUnplannedAgencies.length === 0 ? (
                <div className="text-xs text-slate-600 p-3 border border-dashed border-slate-300 rounded-md bg-slate-50/60 space-y-2 text-center">
                  {partyPickerSearch.trim() && searchEmptyDiagnostic ? (
                    <>
                      <div className="font-medium text-slate-800">
                        {searchEmptyDiagnostic.status === 'ALREADY_PLANNED' ? (
                          <>
                            <span className="font-mono-num font-bold">{partyPickerSearch.trim()}</span>{' '}
                            {searchEmptyDiagnostic.matchedPartyName
                              ? `(${searchEmptyDiagnostic.matchedPartyName}) `
                              : ''}
                            ka open pending qty 0 hai — pehle hi planned ho chuka hai.
                          </>
                        ) : searchEmptyDiagnostic.status === 'FILTERED_OUT' ? (
                          <>
                            <span className="font-mono-num font-bold">{partyPickerSearch.trim()}</span>{' '}
                            {searchEmptyDiagnostic.matchedPartyName
                              ? `(${searchEmptyDiagnostic.matchedPartyName}) `
                              : ''}
                            pending list me hai par active filter se chhupa hai.
                          </>
                        ) : (
                          <>
                            Order not found in Unplanned list for{' '}
                            <span className="font-mono-num font-bold">"{partyPickerSearch.trim()}"</span>.
                          </>
                        )}
                      </div>
                      {searchEmptyDiagnostic.blockedReasons.length > 0 && (
                        <div className="text-[11px] text-slate-600">
                          {searchEmptyDiagnostic.blockedReasons.join(' · ')}
                        </div>
                      )}
                      <div className="flex flex-wrap items-center justify-center gap-2 pt-0.5">
                        {searchEmptyDiagnostic.status === 'FILTERED_OUT' && routeFilter.trim() && (
                          <button
                            type="button"
                            onClick={() => onChangeRouteFilter('')}
                            className="px-2.5 py-1 text-[11px] font-semibold bg-white border border-sky-300 text-sky-900 hover:bg-sky-50 rounded"
                          >
                            Clear Route Filter ({routeFilter})
                          </button>
                        )}
                        <button
                          type="button"
                          onClick={() => onOpenManualDemand(partyPickerSearch.trim().toUpperCase())}
                          className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold text-white bg-indigo-700 hover:bg-indigo-800 rounded"
                        >
                          <FilePlus2 className="w-3 h-3" />
                          Add "{partyPickerSearch.trim().toUpperCase()}" Manually
                        </button>
                      </div>
                    </>
                  ) : unplannedAgencies.length === 0 ? (
                    'No unplanned pending orders left for this route filter. Import a new pending file or clear the route filter.'
                  ) : (
                    `No unplanned party matched "${partyPickerSearch}".`
                  )}
                </div>
              ) : excelMode ? (
                <div>
                  <div
                    style={{ maxHeight: `${qiAdjust.unplannedTableHeightPx}px` }}
                    className="overflow-y-auto border border-[#bfbfbf] bg-white"
                  >
                  <table className="w-full border-collapse gd-qi-excel-table text-xs">
                    <thead className="sticky top-0 z-10">
                      <tr>
                        <th className="gd-xl-colhdr w-7">#</th>
                        <th className="gd-xl-colhdr w-10">Sel</th>
                        <th className="gd-xl-colhdr text-left">A · Tag</th>
                        <th className="gd-xl-colhdr text-left">B · Code / DR</th>
                        <th className="gd-xl-colhdr text-left">C · Party Name</th>
                        <th className="gd-xl-colhdr text-left">D · Route / SO</th>
                        <th className="gd-xl-colhdr text-right">E · Pending</th>
                        {onOpenPartyHistory && <th className="gd-xl-colhdr w-8">H</th>}
                      </tr>
                    </thead>
                    <tbody>
                      {visibleUnplannedAgencies.map((ag, agRowIdx) => {
                        const isQueued =
                          expandedTypedSet.has(ag.token.toUpperCase()) ||
                          expandedTypedSet.has(ag.drCode.toUpperCase()) ||
                          (ag.posCode ? expandedTypedSet.has(ag.posCode.toUpperCase()) : false);
                        const rule = agencyRules[ag.drCode.toUpperCase()];
                        const creditInfo =
                          creditAlertMap.get(ag.drCode.toUpperCase()) ||
                          creditAlertMap.get(ag.token.toUpperCase()) ||
                          (ag.posCode ? creditAlertMap.get(ag.posCode.toUpperCase()) : undefined);
                        const checkedIdx = selectedPartyOrder.findIndex(
                          (t) => t.toUpperCase() === ag.token.toUpperCase()
                        );
                        const isChecked = checkedIdx !== -1;
                        const nick = getPartyShortLabel(
                          ag.drCode || ag.token,
                          ag.agNo,
                          shortNameAliases
                        );
                        return (
                          <tr
                            key={`${ag.isPos ? 'POS' : 'RET'}_${ag.token}_${ag.drCode}_${ag.posCode}`}
                            onClick={() => handleAppendToken(ag.token)}
                            className={`cursor-pointer ${
                              isChecked
                                ? 'bg-blue-100/75 text-blue-950'
                                : rule?.status === 'HOLD' || creditInfo
                                ? 'bg-red-50/80 text-red-900'
                                : isQueued
                                ? 'bg-[#d9eadf] text-[#145331]'
                                : rule?.status === 'PRIORITY'
                                ? 'bg-emerald-50/70 text-emerald-950'
                                : 'hover:bg-[#eaf4ee] text-slate-800'
                            }`}
                          >
                            <td className="gd-xl-rowhdr font-mono-num">{agRowIdx + 1}</td>
                            <td
                              className="text-center"
                              onClick={(e) => e.stopPropagation()}
                            >
                              <label className="inline-flex items-center justify-center gap-0.5 cursor-pointer">
                                <input
                                  type="checkbox"
                                  checked={isChecked}
                                  onChange={() => togglePartyOrder(ag.token)}
                                  className="w-3.5 h-3.5 rounded-none border-slate-400 text-[#217346]"
                                />
                                {isChecked && (
                                  <span className="font-mono-num text-[9px] font-bold text-[#217346]">
                                    #{checkedIdx + 1}
                                  </span>
                                )}
                              </label>
                            </td>
                            <td className="whitespace-nowrap">
                              <div className="inline-flex items-center gap-1">
                                {ag.isPos && (
                                  <span className="px-1 py-0 text-[9.5px] font-bold bg-sky-700 text-white">
                                    POS
                                  </span>
                                )}
                                {rule?.status === 'HOLD' && (
                                  <span className="px-1 py-0 text-[9.5px] font-bold bg-red-600 text-white">
                                    HOLD
                                  </span>
                                )}
                                {creditInfo && (
                                  <span className="px-1 py-0 text-[9.5px] font-bold bg-rose-700 text-white">
                                    {creditInfo.overdueDays > 0
                                      ? `OD ${creditInfo.overdueDays}d`
                                      : 'BLOCK'}
                                  </span>
                                )}
                                {rule?.status === 'PRIORITY' && (
                                  <span className="px-1 py-0 text-[9.5px] font-bold bg-emerald-600 text-white">
                                    VIP
                                  </span>
                                )}
                                {ag.oldestAgeDays !== null && ag.oldestAgeDays >= 1 && (
                                  <span
                                    className={`px-1 py-0 text-[9.5px] font-mono-num font-bold ${
                                      ag.oldestAgeDays >= 7
                                        ? 'bg-red-100 text-red-800'
                                        : ag.oldestAgeDays >= 3
                                        ? 'bg-amber-100 text-amber-900'
                                        : 'bg-slate-100 text-slate-700'
                                    }`}
                                  >
                                    {ag.oldestAgeDays}d
                                  </span>
                                )}
                              </div>
                            </td>
                            <td className="font-mono-num font-semibold whitespace-nowrap">
                              <span>
                                {ag.isPos
                                  ? ag.posCode || ag.drCode
                                  : ag.agNo
                                  ? `AG ${ag.agNo}`
                                  : ag.drCode}
                              </span>
                              <span className="text-slate-400 mx-1">·</span>
                              <span className="text-slate-600 font-normal">{ag.drCode}</span>
                            </td>
                            <td className="max-w-[210px] truncate font-medium">
                              <span>{ag.partyName}</span>
                              {nick && (
                                <span className="ml-1 px-1 py-0 bg-violet-100 border border-violet-300 text-violet-900 font-semibold text-[9.5px]">
                                  {nick}
                                </span>
                              )}
                            </td>
                            <td className="font-mono-num text-slate-600 whitespace-nowrap">
                              {ag.route || '—'}
                              {ag.soCount.size >= 2 && (
                                <span className="ml-1 text-amber-700 font-semibold">
                                  ({ag.soCount.size} SO)
                                </span>
                              )}
                            </td>
                            <td className="font-mono-num font-bold text-right whitespace-nowrap text-slate-900">
                              {ag.availQty}
                            </td>
                            {onOpenPartyHistory && (
                              <td
                                className="text-center"
                                onClick={(e) => {
                                  e.stopPropagation();
                                  onOpenPartyHistory({
                                    drCode: ag.drCode,
                                    agNo: ag.agNo,
                                    partyName: ag.partyName,
                                  });
                                }}
                              >
                                <button
                                  type="button"
                                  title={`Past Dispatch History for ${ag.partyName}`}
                                  aria-label={`Past history for ${ag.partyName}`}
                                  className="p-0.5 text-slate-500 hover:text-[#217346]"
                                >
                                  <History className="w-3.5 h-3.5" />
                                </button>
                              </td>
                            )}
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                  </div>
                  <div
                    role="separator"
                    title="Drag bottom border to resize Unplanned Pending Parties table height (double-click to reset)"
                    onMouseDown={(e) => {
                      e.preventDefault();
                      startVerticalDrag(
                        e.clientY,
                        qiAdjust.unplannedTableHeightPx,
                        130,
                        580,
                        'unplannedTableHeightPx'
                      );
                    }}
                    onDoubleClick={() => updateQiAdjust({ unplannedTableHeightPx: 224 })}
                    className="h-2.5 flex items-center justify-center cursor-row-resize group bg-[#f3f2f1] border-x border-b border-[#bfbfbf] select-none"
                  >
                    <span className="w-12 h-0.5 rounded bg-[#9ca3af] group-hover:bg-[#217346] transition-colors" />
                  </div>
                </div>
              ) : (
                <div
                  style={{ maxHeight: `${qiAdjust.unplannedTableHeightPx}px` }}
                  className="overflow-y-auto border border-slate-200 rounded-md divide-y divide-slate-100"
                >
                  {visibleUnplannedAgencies.map((ag) => {
                    const isQueued =
                      expandedTypedSet.has(ag.token.toUpperCase()) ||
                      expandedTypedSet.has(ag.drCode.toUpperCase()) ||
                      (ag.posCode ? expandedTypedSet.has(ag.posCode.toUpperCase()) : false);
                    const rule = agencyRules[ag.drCode.toUpperCase()];
                    const creditInfo =
                      creditAlertMap.get(ag.drCode.toUpperCase()) ||
                      creditAlertMap.get(ag.token.toUpperCase()) ||
                      (ag.posCode ? creditAlertMap.get(ag.posCode.toUpperCase()) : undefined);
                    const checkedIdx = selectedPartyOrder.findIndex(
                      (t) => t.toUpperCase() === ag.token.toUpperCase()
                    );
                    const isChecked = checkedIdx !== -1;
                    return (
                      <div
                        key={`${ag.isPos ? 'POS' : 'RET'}_${ag.token}_${ag.drCode}_${ag.posCode}`}
                        className={`w-full flex items-center text-xs transition-colors ${
                          isChecked
                            ? 'bg-blue-100/70 text-blue-950'
                            : rule?.status === 'HOLD' || creditInfo
                            ? 'bg-red-50/80 text-red-900'
                            : isQueued
                            ? 'bg-blue-50/70 text-blue-900'
                            : rule?.status === 'PRIORITY'
                            ? 'bg-emerald-50/60 text-emerald-950'
                            : 'hover:bg-slate-50 text-slate-700'
                        }`}
                      >
                        <label
                          title="Tick multiple parties in loading sequence, then click Add Selected"
                          className="flex items-center gap-1 pl-2.5 pr-1.5 py-2 cursor-pointer shrink-0 select-none"
                        >
                          <input
                            type="checkbox"
                            checked={isChecked}
                            onChange={() => togglePartyOrder(ag.token)}
                            className="w-3.5 h-3.5 rounded border-slate-300 text-blue-700 focus:ring-blue-600"
                          />
                          {isChecked && (
                            <span className="px-1 py-0.2 rounded bg-blue-700 text-white text-[9px] font-mono-num font-bold">
                              #{checkedIdx + 1}
                            </span>
                          )}
                        </label>
                        <button
                          type="button"
                          onClick={() => handleAppendToken(ag.token)}
                          className="flex-1 pr-3 pl-1 py-2 text-left flex items-center justify-between gap-3 min-w-0"
                        >
                          <div className="min-w-0 flex items-center gap-2.5">
                            {ag.isPos && (
                              <span className="px-1.5 py-0.5 rounded text-[10px] font-bold bg-sky-700 text-white shrink-0">
                                POS
                              </span>
                            )}
                            {rule?.status === 'HOLD' && (
                              <span className="px-1.5 py-0.5 rounded text-[10px] font-bold bg-red-600 text-white shrink-0">
                                HOLD
                              </span>
                            )}
                            {creditInfo && (
                              <span
                                title={`${creditInfo.creditBlock}${
                                  creditInfo.overdueDays > 0 ? ` · ${creditInfo.overdueDays} days overdue` : ''
                                }${
                                  creditInfo.overdueAmount > 0
                                    ? ` · ₹${creditInfo.overdueAmount.toLocaleString()}`
                                    : ''
                                }`}
                                className="px-1.5 py-0.5 rounded text-[10px] font-bold bg-rose-700 text-white shrink-0"
                              >
                                {creditInfo.overdueDays > 0
                                  ? `OD ${creditInfo.overdueDays}d`
                                  : 'CREDIT BLOCK'}
                              </span>
                            )}
                            {rule?.status === 'PRIORITY' && (
                              <span className="px-1.5 py-0.5 rounded text-[10px] font-bold bg-emerald-600 text-white shrink-0">
                                VIP
                              </span>
                            )}
                            <span className="font-mono-num font-semibold text-slate-900 shrink-0 min-w-[3.25rem]">
                              {ag.isPos
                                ? ag.posCode || ag.drCode
                                : ag.agNo
                                ? `AG ${ag.agNo}`
                                : ag.drCode}
                            </span>
                            <span className="text-slate-400 shrink-0">·</span>
                            <span className="font-mono-num text-slate-500 shrink-0">
                              {ag.drCode}
                            </span>
                            {ag.posCode && ag.posCode !== ag.token && ag.posCode !== ag.drCode && (
                              <>
                                <span className="text-slate-400 shrink-0">·</span>
                                <span className="font-mono-num font-semibold text-sky-700 shrink-0">
                                  {ag.posCode}
                                </span>
                              </>
                            )}
                            <span className="text-slate-400 shrink-0">·</span>
                            <span className="truncate font-medium text-slate-800">
                              {ag.partyName}
                            </span>
                            {(() => {
                              const nick = getPartyShortLabel(
                                ag.drCode || ag.token,
                                ag.agNo,
                                shortNameAliases
                              );
                              return nick ? (
                                <span className="px-1.5 py-0.5 rounded bg-violet-100 border border-violet-300 text-violet-900 font-semibold text-[10px] shrink-0">
                                  {nick}
                                </span>
                              ) : null;
                            })()}
                          </div>
                          <div className="flex items-center gap-2.5 shrink-0 font-mono-num">
                            {ag.oldestAgeDays !== null && ag.oldestAgeDays >= 1 && (
                              <span
                                title="Oldest Pending Order Age"
                                className={`px-1.5 py-0.5 rounded text-[10px] font-bold ${
                                  ag.oldestAgeDays >= 7
                                    ? 'bg-red-100 text-red-800 border border-red-200'
                                    : ag.oldestAgeDays >= 3
                                    ? 'bg-amber-100 text-amber-900 border border-amber-200'
                                    : 'bg-slate-100 text-slate-700'
                                }`}
                              >
                                {ag.oldestAgeDays}d Old
                              </span>
                            )}
                            <span className="text-slate-500">{ag.route || '—'}</span>
                            {ag.soCount.size >= 2 && (
                              <span className="text-amber-700 font-semibold">
                                {ag.soCount.size} SOs
                              </span>
                            )}
                            <span className="font-semibold text-slate-900 w-14 text-right">
                              Qty {ag.availQty}
                            </span>
                          </div>
                        </button>
                        {onOpenPartyHistory && (
                          <button
                            type="button"
                            onClick={(e) => {
                              e.stopPropagation();
                              onOpenPartyHistory({
                                drCode: ag.drCode,
                                agNo: ag.agNo,
                                partyName: ag.partyName,
                              });
                            }}
                            title={`Past Dispatch History for ${ag.partyName}`}
                            aria-label={`Past history for ${ag.partyName}`}
                            className="px-2 py-2 text-slate-400 hover:text-indigo-700 hover:bg-indigo-50/70 transition-colors shrink-0 border-l border-slate-100"
                          >
                            <History className="w-3.5 h-3.5" />
                          </button>
                        )}
                      </div>
                    );
                  })}
                </div>
              )}
            </div>
        </section>

        {orderSkuInspectorEnabled && (
          <div
            role="separator"
            aria-orientation="vertical"
            title="Drag left/right to resize Unplanned Pending Parties vs Dispatch Operations width (double-click to reset)"
            onMouseDown={(e) => {
              e.preventDefault();
              startPaneSplitDrag(bottomSplitContainerRef, 'bottomLeftPct');
            }}
            onDoubleClick={() => updateQiAdjust({ bottomLeftPct: 58 })}
            className="hidden lg:flex self-stretch w-3.5 shrink-0 cursor-col-resize items-center justify-center group select-none"
          >
            <div className="w-0.5 h-16 rounded bg-[#cbd5e1] group-hover:w-1 group-hover:bg-[#217346] transition-all" />
          </div>
        )}

        {orderSkuInspectorEnabled && (
          <div className="flex-1 w-full lg:w-auto min-w-0">
            {dispatchOperationsPanel}
          </div>
        )}
      </div>

      {showOrderDatePopup && (availableOrderDates.length > 0 || tokenOrderDateGroups.length > 0) && (
        <div
          className="fixed inset-0 z-50 bg-slate-900/55 flex items-center justify-center p-4 no-print"
          role="dialog"
          aria-modal="true"
          aria-label="Select Order Date"
        >
          <div className="bg-white border border-slate-200 rounded-lg shadow-xl max-w-xl w-full max-h-[88vh] flex flex-col overflow-hidden">
            <div className="px-5 py-3.5 border-b border-slate-200 flex items-center justify-between gap-3">
              <div className="min-w-0">
                <h2 className="text-sm font-semibold text-slate-900 flex items-center gap-2">
                  <Calendar className="w-4 h-4 text-indigo-700 shrink-0" />
                  {isPerPartyDateMode
                    ? 'Select Order Date(s) — Party / POS-wise Independent'
                    : 'Select Order Date(s) — Multiple Dates Found'}
                </h2>
                <p className="text-xs text-slate-500 mt-0.5 truncate">
                  {posCode.trim() ? `POS: ${posCode.trim()} · ` : ''}
                  {typedTokens.length > 0 ? `Tokens: ${typedTokens.join(', ')} · ` : ''}
                  {isPerPartyDateMode
                    ? `${tokenOrderDateGroups.length} parties independent`
                    : `${availableOrderDates.length} dates available`}
                </p>
              </div>
              <div className="flex items-center gap-2 shrink-0">
                <button
                  type="button"
                  onClick={() => setOrderDatePopupEnabled((v) => !v)}
                  className={`px-2 py-1 text-[11px] font-semibold rounded border transition-colors ${
                    orderDatePopupEnabled
                      ? 'bg-indigo-700 text-white border-indigo-700'
                      : 'bg-slate-100 text-slate-700 border-slate-300'
                  }`}
                >
                  Auto-Popup: {orderDatePopupEnabled ? 'ON' : 'OFF'}
                </button>
                <button
                  type="button"
                  onClick={() => setShowOrderDatePopup(false)}
                  className="p-1 text-slate-400 hover:text-slate-700 rounded"
                  aria-label="Close date selector"
                >
                  <X className="w-4 h-4" />
                </button>
              </div>
            </div>

            <div className="px-5 py-2.5 bg-slate-50 border-b border-slate-200 flex flex-wrap items-center gap-2 text-xs">
              {isPerPartyDateMode ? (
                <button
                  type="button"
                  onClick={() => setPopupDraftTokenDates({})}
                  className={`px-2.5 py-1 rounded border font-semibold transition-colors ${
                    Object.keys(popupDraftTokenDates).length === 0
                      ? 'bg-slate-900 text-white border-slate-900'
                      : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-100'
                  }`}
                >
                  Include All Dates for All Parties
                </button>
              ) : (
                <>
                  <button
                    type="button"
                    onClick={() => setPopupDraftDates([])}
                    className={`px-2.5 py-1 rounded border font-semibold transition-colors ${
                      popupDraftDates.length === 0
                        ? 'bg-slate-900 text-white border-slate-900'
                        : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-100'
                    }`}
                  >
                    All Dates ({availableOrderDates.reduce((s, d) => s + d.totalBags, 0)} bags)
                  </button>
                  {availableOrderDates.length >= 2 && (
                    <>
                      <button
                        type="button"
                        onClick={() =>
                          setPopupDraftDates([
                            availableOrderDates[availableOrderDates.length - 1].dateIso,
                          ])
                        }
                        className="px-2.5 py-1 rounded border border-indigo-200 bg-white hover:bg-indigo-50 text-indigo-800 font-semibold"
                      >
                        Latest Date Only
                      </button>
                      <button
                        type="button"
                        onClick={() => setPopupDraftDates([availableOrderDates[0].dateIso])}
                        className="px-2.5 py-1 rounded border border-slate-300 bg-white hover:bg-slate-100 text-slate-700 font-semibold"
                      >
                        Oldest Date Only
                      </button>
                    </>
                  )}
                </>
              )}
            </div>

            <div className="p-4 space-y-3 overflow-y-auto flex-1">
              {isPerPartyDateMode ? (
                tokenOrderDateGroups.map((grp) => {
                  const selDates = popupDraftTokenDates[grp.tokenKey] || [];
                  return (
                    <div
                      key={grp.tokenKey}
                      className="rounded-md border border-slate-200 overflow-hidden"
                    >
                      <div className="px-3 py-2 bg-slate-100 border-b border-slate-200 flex items-center justify-between gap-2">
                        <div className="min-w-0 flex items-center gap-2 text-xs">
                          <span
                            className={`px-1.5 py-0.5 rounded font-mono-num font-bold ${
                              grp.isPos
                                ? 'bg-sky-700 text-white'
                                : 'bg-slate-800 text-white'
                            }`}
                          >
                            {grp.isPos ? 'POS' : 'DR'} {grp.rawToken}
                          </span>
                          <span className="font-semibold text-slate-900 truncate">
                            {grp.displayLabel}
                          </span>
                        </div>
                        <button
                          type="button"
                          onClick={() =>
                            setPopupDraftTokenDates((prev) => {
                              const next = { ...prev };
                              delete next[grp.tokenKey];
                              return next;
                            })
                          }
                          className={`px-2 py-0.5 rounded text-[11px] font-semibold border ${
                            selDates.length === 0
                              ? 'bg-slate-900 text-white border-slate-900'
                              : 'bg-white text-slate-700 border-slate-300'
                          }`}
                        >
                          All ({grp.totalBags}b)
                        </button>
                      </div>
                      <div className="p-2.5 space-y-1.5 bg-white">
                        {grp.dates.map((dt) => {
                          const checked = selDates.includes(dt.dateIso);
                          return (
                            <label
                              key={`${grp.tokenKey}_${dt.dateIso}`}
                              className={`flex items-center justify-between gap-3 rounded border px-3 py-2 cursor-pointer transition-colors ${
                                checked
                                  ? 'bg-indigo-50 border-indigo-500'
                                  : 'bg-white border-slate-200 hover:bg-slate-50'
                              }`}
                            >
                              <span className="flex items-center gap-2.5">
                                <input
                                  type="checkbox"
                                  checked={checked}
                                  onChange={() =>
                                    setPopupDraftTokenDates((prev) => {
                                      const cur = prev[grp.tokenKey] || [];
                                      const nextArr = cur.includes(dt.dateIso)
                                        ? cur.filter((x) => x !== dt.dateIso)
                                        : [...cur, dt.dateIso];
                                      const nextMap = { ...prev };
                                      if (nextArr.length > 0) nextMap[grp.tokenKey] = nextArr;
                                      else delete nextMap[grp.tokenKey];
                                      return nextMap;
                                    })
                                  }
                                  className="w-4 h-4 rounded border-slate-300 text-indigo-700 focus:ring-indigo-600"
                                />
                                <span className="text-xs font-semibold font-mono-num text-slate-900">
                                  {dt.label}
                                </span>
                              </span>
                              <span className="text-xs font-mono-num font-semibold text-indigo-900">
                                {dt.orderCount} SO · {dt.totalBags.toLocaleString()} bags ·{' '}
                                {dt.totalMt.toFixed(2)} MT
                              </span>
                            </label>
                          );
                        })}
                      </div>
                    </div>
                  );
                })
              ) : (
                availableOrderDates.map((dt) => {
                  const checked = popupDraftDates.includes(dt.dateIso);
                  return (
                    <label
                      key={dt.dateIso}
                      className={`block rounded-md border p-3 cursor-pointer transition-colors ${
                        checked
                          ? 'bg-indigo-50 border-indigo-500'
                          : 'bg-white border-slate-200 hover:border-slate-300 hover:bg-slate-50'
                      }`}
                    >
                      <div className="flex items-start gap-3">
                        <input
                          type="checkbox"
                          checked={checked}
                          onChange={() =>
                            setPopupDraftDates((prev) =>
                              prev.includes(dt.dateIso)
                                ? prev.filter((x) => x !== dt.dateIso)
                                : [...prev, dt.dateIso]
                            )
                          }
                          className="mt-0.5 w-4 h-4 rounded border-slate-300 text-indigo-700 focus:ring-indigo-600"
                        />
                        <div className="flex-1 min-w-0">
                          <div className="flex flex-wrap items-center justify-between gap-2">
                            <span className="text-sm font-semibold text-slate-900 font-mono-num">
                              {dt.label}
                            </span>
                            <span className="text-xs font-mono-num font-semibold text-indigo-900">
                              {dt.orderCount} SO · {dt.totalBags.toLocaleString()} bags ·{' '}
                              {dt.totalMt.toFixed(2)} MT
                            </span>
                          </div>
                          {dt.partiesSummary && dt.partiesSummary.length > 0 && (
                            <div className="mt-1.5 space-y-0.5 text-[11px] text-slate-600">
                              {dt.partiesSummary.slice(0, 6).map((p, idx) => (
                                <div
                                  key={`${p.drCode}_${p.posCode || ''}_${idx}`}
                                  className="flex items-center justify-between gap-2"
                                >
                                  <span className="truncate">
                                    <span className="font-mono-num font-semibold text-slate-800">
                                      {p.posCode ? `${p.posCode} / ${p.drCode}` : p.drCode}
                                    </span>{' '}
                                    · {p.partyName}
                                  </span>
                                  <span className="font-mono-num text-slate-700 shrink-0">
                                    {p.totalBags}b ({p.totalMt.toFixed(1)}T)
                                  </span>
                                </div>
                              ))}
                              {dt.partiesSummary.length > 6 && (
                                <div className="text-[10px] text-slate-400">
                                  +{dt.partiesSummary.length - 6} more party lines
                                </div>
                              )}
                            </div>
                          )}
                        </div>
                      </div>
                    </label>
                  );
                })
              )}
            </div>

            <div className="px-5 py-3 border-t border-slate-200 bg-slate-50 flex flex-wrap items-center justify-between gap-2">
              <span className="text-[11px] text-slate-500">
                {isPerPartyDateMode
                  ? `${Object.values(popupDraftTokenDates).filter((v) => v.length > 0).length} party/POS custom date filter(s) set`
                  : popupDraftDates.length === 0
                  ? 'No specific date ticked — All dates will load.'
                  : `${popupDraftDates.length} date(s) selected`}
              </span>
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={() => setShowOrderDatePopup(false)}
                  className="px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-100 rounded-md"
                >
                  Cancel
                </button>
                <button
                  type="button"
                  onClick={() => {
                    if (isPerPartyDateMode) {
                      onChangeSelectedOrderDates([]);
                      onChangeTokenOrderDates?.(popupDraftTokenDates);
                    } else {
                      onChangeSelectedOrderDates(popupDraftDates);
                    }
                    setShowOrderDatePopup(false);
                    requestAnimationFrame(() => {
                      partiesInputRef.current?.focus();
                    });
                  }}
                  className="px-4 py-1.5 text-xs font-semibold text-white bg-indigo-700 hover:bg-indigo-800 rounded-md"
                >
                  Apply Date Selection
                </button>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* Upgraded 40-50 Truck Express Grid & Bulk Excel/Text Entry Pad */}
      {showMultiTruckModal && onBatchMultiTruckGenerate && (
        <div
          className="fixed inset-0 z-50 bg-slate-950/55 flex items-center justify-center p-3 sm:p-4"
          onClick={() => setShowMultiTruckModal(false)}
        >
          <div
            className="bg-white border border-slate-200 rounded-lg shadow-2xl w-full max-w-6xl overflow-hidden flex flex-col max-h-[92vh]"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="px-5 py-3.5 border-b border-slate-200 bg-gradient-to-r from-indigo-50 via-white to-emerald-50 flex flex-wrap items-center justify-between gap-3">
              <div>
                <h3 className="text-sm font-bold text-slate-900 flex items-center gap-2">
                  <Layers className="w-4 h-4 text-indigo-700" />
                  40–50 Truck Express Batch Pad (Grid · Excel Paste · Inline SKU Cut)
                </h3>
                <p className="text-[11px] text-slate-600 mt-0.5">
                  Har row me Gaadi No + DR/AG likhein (inline SKU cut: <code className="font-mono-num bg-white px-1 border border-slate-200 rounded">81(DP=30,BGF=20)</code> ya <code className="font-mono-num bg-white px-1 border border-slate-200 rounded">81(-MK)</code>), ya Excel se seedhe copy-paste karein!
                </p>
              </div>
              <div className="flex flex-wrap items-center gap-2">
                {batchSimulation && (
                  <div className="px-2.5 py-1 rounded border border-emerald-300 bg-emerald-50 text-emerald-950 text-[11px] font-mono-num font-bold">
                    Ready: {batchSimulation.readyCount}/{parsedMultiTruckLines.length} Trucks ·{' '}
                    {batchSimulation.totalBags.toLocaleString()}b · {batchSimulation.totalMt.toFixed(2)}T
                  </div>
                )}
                {onOpenHardCopyScanner && (
                  <button
                    type="button"
                    onClick={() => {
                      setShowMultiTruckModal(false);
                      onOpenHardCopyScanner();
                    }}
                    className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold text-indigo-900 bg-white border border-indigo-300 hover:bg-indigo-50 rounded"
                  >
                    <Camera className="w-3.5 h-3.5" />
                    Scan Sheet / PDF
                  </button>
                )}
                <button
                  type="button"
                  onClick={() => setShowMultiTruckModal(false)}
                  className="p-1 text-slate-500 hover:text-slate-900 rounded"
                >
                  <X className="w-4 h-4" />
                </button>
              </div>
            </div>

            <div className="px-4 py-2.5 border-b border-slate-200 bg-slate-50 flex flex-wrap items-center justify-between gap-2 text-xs">
              <div className="flex flex-wrap items-center gap-2">
                <div className="inline-flex rounded-md border border-slate-300 bg-white p-0.5 text-[11px] font-semibold">
                  <button
                    type="button"
                    onClick={() => {
                      if (multiTruckPadTab === 'text') {
                        setBatchGridRows(convertTextToGridRows(multiTruckRawText));
                        setMultiTruckPadTab('grid');
                      }
                    }}
                    className={`px-3 py-1 rounded transition-colors ${
                      multiTruckPadTab === 'grid'
                        ? 'bg-indigo-700 text-white'
                        : 'text-slate-700 hover:bg-slate-100'
                    }`}
                  >
                    Express Spreadsheet Grid
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      if (multiTruckPadTab === 'grid') {
                        const txt = convertGridRowsToText(batchGridRows);
                        setMultiTruckRawText(txt);
                        setMultiTruckPadTab('text');
                      }
                    }}
                    className={`px-3 py-1 rounded transition-colors ${
                      multiTruckPadTab === 'text'
                        ? 'bg-indigo-700 text-white'
                        : 'text-slate-700 hover:bg-slate-100'
                    }`}
                  >
                    Paste Excel / Bulk Text
                  </button>
                </div>

                <input
                  ref={batchExcelInputRef}
                  type="file"
                  accept={getSpreadsheetFileAccept()}
                  className="hidden"
                  onChange={(e) => {
                    const file = e.target.files?.[0];
                    if (file) {
                      void handleImportBatchExcelFile(file);
                    }
                    e.target.value = '';
                  }}
                />
                <button
                  type="button"
                  onClick={() => batchExcelInputRef.current?.click()}
                  title="2-Column Excel (.xlsx / .csv) upload karein: Col A = Gaadi No, Col B = Saare DR Codes"
                  className="inline-flex items-center gap-1.5 px-2.5 py-1 text-[11px] font-semibold text-emerald-900 bg-emerald-50 border border-emerald-300 hover:bg-emerald-100 rounded-md"
                >
                  <Upload className="w-3.5 h-3.5" />
                  Upload 2-Col Excel (.xlsx)
                </button>
                <button
                  type="button"
                  onClick={handleDownloadTwoColExcelTemplate}
                  title="Sample 2-Column Excel file download karein (Col A = Gaadi No, Col B = DR Codes)"
                  className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-100 rounded-md"
                >
                  <Download className="w-3 h-3" />
                  Sample .xlsx
                </button>
              </div>

              {onChangeQuickDemandDate && (
                <div
                  className={`rounded border px-2.5 py-1 flex flex-wrap items-center gap-2 text-[11px] ${
                    activePlanDateIso > todayIso
                      ? 'bg-sky-50 border-sky-300 text-sky-950'
                      : activePlanDateIso < todayIso
                      ? 'bg-amber-50 border-amber-300 text-amber-950'
                      : 'bg-white border-slate-200 text-slate-700'
                  }`}
                >
                  <Calendar className="w-3.5 h-3.5 text-amber-700 shrink-0" />
                  <span className="font-semibold">Batch Date:</span>
                  <input
                    type="date"
                    value={quickDemandDate || todayIso}
                    onChange={(e) => {
                      const val = e.target.value.trim();
                      onChangeQuickDemandDate(!val || val === todayIso ? '' : val);
                    }}
                    className="px-1.5 py-0.5 text-[11px] font-mono-num font-semibold bg-white border border-slate-300 rounded"
                  />
                  <button
                    type="button"
                    onClick={() => onChangeQuickDemandDate(tomorrowIso)}
                    className={`px-2 py-0.5 text-[10px] font-semibold rounded border ${
                      activePlanDateIso === tomorrowIso
                        ? 'bg-sky-700 text-white border-sky-700'
                        : 'bg-white text-slate-700 border-slate-300'
                    }`}
                  >
                    Tomorrow
                  </button>
                  {activePlanDateIso !== todayIso && (
                    <button
                      type="button"
                      onClick={() => onChangeQuickDemandDate('')}
                      className="text-[10px] font-semibold underline text-amber-900"
                    >
                      Today
                    </button>
                  )}
                </div>
              )}
            </div>

            <div className="p-4 space-y-3 overflow-y-auto flex-1">
              <div className="px-3 py-1.5 rounded border border-emerald-200 bg-emerald-50/70 text-[11px] text-emerald-950 flex flex-wrap items-center justify-between gap-2">
                <span>
                  <strong>Easy 2-Column Excel Option:</strong> Excel me{' '}
                  <code className="font-mono-num bg-white px-1 border border-emerald-200 rounded">
                    Col A = Gaadi No (ya 4 digit)
                  </code>{' '}
                  aur{' '}
                  <code className="font-mono-num bg-white px-1 border border-emerald-200 rounded">
                    Col B = Saare DR Codes (81, 14, 205 ya Alt+Enter)
                  </code>{' '}
                  likh kar seedhe <strong>Ctrl+C → Ctrl+V</strong> karein ya <strong>Upload .xlsx</strong> dabayein!
                </span>
              </div>
              {multiTruckPadTab === 'grid' ? (
                <>
                  {unplannedAgencies.length > 0 && (
                    <div className="px-3 py-2 rounded border border-indigo-200 bg-indigo-50/60 space-y-2 text-[11px]">
                      <div className="flex flex-wrap items-center justify-between gap-2">
                        <div className="flex flex-wrap items-center gap-1.5">
                          <span className="font-bold text-indigo-950 flex items-center gap-1">
                            <Zap className="w-3.5 h-3.5 text-indigo-700" />
                            Zero-Typing Auto-Pack:
                          </span>
                          {[16, 20, 25, 30].map((mtOpt) => (
                            <button
                              key={`ap_${mtOpt}`}
                              type="button"
                              onClick={() => setAutoPackTargetMt(mtOpt)}
                              className={`px-1.5 py-0.5 rounded border font-mono-num font-semibold text-[10px] ${
                                autoPackTargetMt === mtOpt
                                  ? 'bg-indigo-700 text-white border-indigo-700'
                                  : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-100'
                              }`}
                            >
                              {mtOpt}T
                            </button>
                          ))}
                          <button
                            type="button"
                            onClick={() => handleAutoPackPendingToBatch(autoPackTargetMt)}
                            className="inline-flex items-center gap-1 px-2.5 py-0.5 rounded bg-indigo-700 hover:bg-indigo-800 text-white font-semibold text-[11px]"
                          >
                            <Sparkles className="w-3 h-3" />
                            1-Click Auto-Pack Pending → Trucks
                          </button>
                        </div>
                        <div className="flex items-center gap-1.5">
                          <div className="relative">
                            <Search className="w-3 h-3 text-slate-400 absolute left-2 top-1/2 -translate-y-1/2 pointer-events-none" />
                            <input
                              type="text"
                              value={batchPartyQuickSearch}
                              onChange={(e) => setBatchPartyQuickSearch(e.target.value)}
                              placeholder="Search DR / Party / Route..."
                              className="pl-6 pr-2 py-0.5 text-[11px] bg-white border border-indigo-200 rounded w-44 focus:outline-none focus:ring-1 focus:ring-indigo-600"
                            />
                          </div>
                          {batchPartyQuickSearch && (
                            <button
                              type="button"
                              onClick={() => setBatchPartyQuickSearch('')}
                              className="text-[10px] font-semibold text-indigo-800 hover:underline"
                            >
                              Clear
                            </button>
                          )}
                        </div>
                      </div>
                      <div className="flex flex-wrap items-center gap-1.5">
                        <span className="font-semibold text-indigo-950 shrink-0">
                          Row #{activeBatchGridRowIdx + 1} me Tap karein:
                        </span>
                        {unplannedAgencies
                          .filter((ag) => {
                            const q = batchPartyQuickSearch.trim().toLowerCase();
                            if (!q) return true;
                            return `${ag.token} ${ag.drCode} ${ag.agNo} ${ag.posCode || ''} ${ag.partyName} ${ag.route}`
                              .toLowerCase()
                              .includes(q);
                          })
                          .slice(0, 22)
                          .map((ag, agIdx) => (
                            <button
                              key={`bpick_${ag.token || ag.drCode || agIdx}`}
                              type="button"
                              onClick={() => {
                                const tok = ag.posCode || ag.agNo || ag.drCode;
                                if (!tok) return;
                                setBatchGridRows((prev) =>
                                  prev.map((r, idx) =>
                                    idx === activeBatchGridRowIdx
                                      ? {
                                          ...r,
                                          partiesText: r.partiesText.trim()
                                            ? `${r.partiesText.trim()} ${tok}`
                                            : tok,
                                        }
                                      : r
                                  )
                                );
                                requestAnimationFrame(() => {
                                  document
                                    .querySelector<HTMLInputElement>(
                                      `[data-batch-cell="parties_${activeBatchGridRowIdx}"]`
                                    )
                                    ?.focus();
                                });
                              }}
                              title={`${ag.partyName} (${ag.drCode || ag.agNo}) — ${ag.availQty} Bags${
                                ag.route ? ` · ${ag.route}` : ''
                              }`}
                              className="px-1.5 py-0.5 rounded border border-indigo-200 bg-white hover:bg-indigo-100 text-indigo-950 font-mono-num font-semibold text-[10px]"
                            >
                              +{ag.posCode || ag.agNo || ag.drCode}
                              <span className="ml-1 text-slate-600 font-sans font-normal">
                                {ag.partyName.slice(0, 10)}
                              </span>
                              <span className="ml-1 text-emerald-700 font-normal">
                                ({ag.availQty}b)
                              </span>
                            </button>
                          ))}
                      </div>
                    </div>
                  )}
                  <div className="border border-slate-200 rounded-md overflow-x-auto max-h-[50vh] overflow-y-auto">
                    <table className="w-full border-collapse text-xs">
                      <thead className="sticky top-0 z-10 bg-slate-900 text-white text-[11px]">
                        <tr>
                          <th className="py-2 px-2 text-center w-9">#</th>
                          <th className="py-2 px-2 text-left w-36">Gaadi No / HOLD</th>
                          <th className="py-2 px-2 text-left min-w-[260px]">
                            DR / AG / POS + Inline SKU Cut (e.g. 81(DP=30) 14)
                          </th>
                          <th className="py-2 px-2 text-left w-28">Freight</th>
                          <th className="py-2 px-2 text-left min-w-[220px]">
                            Live Matched SKUs (No Double-Count)
                          </th>
                          <th className="py-2 px-2 text-center w-24">Action</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-200">
                        {batchGridRows.map((row, rIdx) => {
                          const simIdx = (() => {
                            if (!row.vehicleNo.trim() && !row.partiesText.trim()) return -1;
                            let count = 0;
                            for (let i = 0; i <= rIdx; i += 1) {
                              if (batchGridRows[i].vehicleNo.trim() || batchGridRows[i].partiesText.trim()) {
                                count += 1;
                              }
                            }
                            return count - 1;
                          })();
                          const parsedLn = simIdx >= 0 ? parsedMultiTruckLines[simIdx] : undefined;
                          const simRow =
                            simIdx >= 0 && batchSimulation ? batchSimulation.rows[simIdx] : undefined;

                          return (
                            <tr
                              key={row.id}
                              className={
                                simRow && !simRow.valid
                                  ? 'bg-red-50/40'
                                  : simRow?.valid
                                  ? 'bg-emerald-50/20'
                                  : 'hover:bg-slate-50'
                              }
                            >
                              <td className="py-1 px-2 text-center font-mono-num text-[11px] text-slate-500">
                                {rIdx + 1}
                              </td>
                              <td className="py-1 px-1.5">
                                <input
                                  type="text"
                                  data-batch-cell={`veh_${rIdx}`}
                                  list="qi-vehicle-directory"
                                  value={row.vehicleNo}
                                  onFocus={() => setActiveBatchGridRowIdx(rIdx)}
                                  onPaste={(e) => handleBatchGridPaste(e, rIdx, 'veh')}
                                  onChange={(e) => {
                                    const val = e.target.value.toUpperCase();
                                    setBatchGridRows((prev) =>
                                      prev.map((r, i) => (i === rIdx ? { ...r, vehicleNo: val } : r))
                                    );
                                  }}
                                  onKeyDown={(e) => {
                                    if (e.key === 'Enter' && !e.ctrlKey && !e.metaKey) {
                                      e.preventDefault();
                                      const v = row.vehicleNo.trim().toUpperCase();
                                      if (v === 'H' || v === 'HOLD') {
                                        setBatchGridRows((prev) =>
                                          prev.map((r, i) =>
                                            i === rIdx ? { ...r, vehicleNo: 'HOLD' } : r
                                          )
                                        );
                                      } else if (v.length === 4 && /^\d{4}$/.test(v)) {
                                        const match = knownVehicles.find((kv) =>
                                          kv.vehicleNo.toUpperCase().endsWith(v)
                                        );
                                        if (match) {
                                          setBatchGridRows((prev) =>
                                            prev.map((r, i) =>
                                              i === rIdx
                                                ? { ...r, vehicleNo: match.vehicleNo.toUpperCase() }
                                                : r
                                            )
                                          );
                                        }
                                      }
                                      const nextEl = document.querySelector<HTMLInputElement>(
                                        `[data-batch-cell="parties_${rIdx}"]`
                                      );
                                      nextEl?.focus();
                                    }
                                  }}
                                  placeholder="PB04AA1234 / HOLD"
                                  className="w-full px-2 py-1 border border-slate-300 rounded font-mono-num font-bold text-slate-900 bg-white focus:outline-none focus:ring-1 focus:ring-indigo-600"
                                />
                              </td>
                              <td className="py-1 px-1.5">
                                <input
                                  type="text"
                                  data-batch-cell={`parties_${rIdx}`}
                                  value={row.partiesText}
                                  onFocus={() => setActiveBatchGridRowIdx(rIdx)}
                                  onPaste={(e) => handleBatchGridPaste(e, rIdx, 'parties')}
                                  onChange={(e) => {
                                    const val = e.target.value;
                                    setBatchGridRows((prev) =>
                                      prev.map((r, i) =>
                                        i === rIdx ? { ...r, partiesText: val } : r
                                      )
                                    );
                                  }}
                                  onKeyDown={(e) => {
                                    if (e.key === 'Enter' && !e.ctrlKey && !e.metaKey) {
                                      e.preventDefault();
                                      if (e.shiftKey) {
                                        const nextIdx = rIdx + 1;
                                        if (nextIdx >= batchGridRows.length) {
                                          setBatchGridRows((prev) => [
                                            ...prev,
                                            ...makeBlankBatchRows(5),
                                          ]);
                                        }
                                        requestAnimationFrame(() => {
                                          document
                                            .querySelector<HTMLInputElement>(
                                              `[data-batch-cell="veh_${nextIdx}"]`
                                            )
                                            ?.focus();
                                        });
                                      } else {
                                        document
                                          .querySelector<HTMLInputElement>(
                                            `[data-batch-cell="freight_${rIdx}"]`
                                          )
                                          ?.focus();
                                      }
                                    }
                                  }}
                                  placeholder="81, 14, 205 (ya 81(DP=30) 14)"
                                  className="w-full px-2 py-1 border border-slate-300 rounded font-mono-num text-slate-900 bg-white focus:outline-none focus:ring-1 focus:ring-indigo-600"
                                />
                              </td>
                              <td className="py-1 px-1.5">
                                <input
                                  type="text"
                                  data-batch-cell={`freight_${rIdx}`}
                                  value={row.freightText}
                                  onChange={(e) => {
                                    const val = e.target.value;
                                    setBatchGridRows((prev) =>
                                      prev.map((r, i) =>
                                        i === rIdx ? { ...r, freightText: val } : r
                                      )
                                    );
                                  }}
                                  onKeyDown={(e) => {
                                    if (e.key === 'Enter' && !e.ctrlKey && !e.metaKey) {
                                      e.preventDefault();
                                      const nextIdx = rIdx + 1;
                                      if (nextIdx >= batchGridRows.length) {
                                        setBatchGridRows((prev) => [
                                          ...prev,
                                          ...makeBlankBatchRows(5),
                                        ]);
                                      }
                                      requestAnimationFrame(() => {
                                        document
                                          .querySelector<HTMLInputElement>(
                                            `[data-batch-cell="veh_${nextIdx}"]`
                                          )
                                          ?.focus();
                                      });
                                    }
                                  }}
                                  placeholder="600 MT"
                                  className="w-full px-2 py-1 border border-slate-300 rounded font-mono-num text-slate-800 bg-white focus:outline-none focus:ring-1 focus:ring-indigo-600"
                                />
                              </td>
                              <td className="py-1 px-2 text-[11px]">
                                {!simRow ? (
                                  <span className="text-slate-400">Blank row</span>
                                ) : simRow.valid ? (
                                  <div className="space-y-0.5">
                                    <div className="font-mono-num font-bold text-emerald-800">
                                      {simRow.bags}b · {simRow.mt.toFixed(2)}T · {simRow.matchedParties}P/{simRow.matchedSkus} SKU
                                      {simRow.route ? ` · ${simRow.route}` : ''}
                                    </div>
                                    {simRow.skuSummary && (
                                      <div className="text-[10px] font-mono-num text-slate-600 truncate max-w-[260px]">
                                        {simRow.skuSummary}
                                      </div>
                                    )}
                                    {(batchDiagnosticsByLine.get(simIdx)?.length || 0) > 0 ? (
                                      <div className="space-y-0.5">
                                        {batchDiagnosticsByLine.get(simIdx)!.map((d, dIdx) => (
                                          <div
                                            key={`bdiag_${simIdx}_${d.token}_${dIdx}`}
                                            className="text-[10px] text-amber-900 font-medium flex flex-wrap items-center gap-1"
                                          >
                                            <span className="font-mono-num font-bold">{d.token}:</span>
                                            <span>
                                              {d.status === 'NOT_FOUND'
                                                ? 'Pending me nahi mila'
                                                : d.status === 'ALREADY_PLANNED'
                                                ? `Already Planned${
                                                    d.plannedInVehicles?.[0]
                                                      ? ` (${d.plannedInVehicles[0].vehicleNo})`
                                                      : ''
                                                  }`
                                                : `Filter se chhupa${
                                                    d.matchedRoute ? ` (${d.matchedRoute})` : ''
                                                  }`}
                                            </span>
                                          </div>
                                        ))}
                                      </div>
                                    ) : (
                                      simRow.unmatchedTokens.length > 0 && (
                                        <div className="text-[10px] text-amber-800 font-medium">
                                          Unmatched: {simRow.unmatchedTokens.join(', ')}
                                        </div>
                                      )
                                    )}
                                  </div>
                                ) : (
                                  <div className="space-y-0.5">
                                    <span className="text-red-700 font-medium block">
                                      {simRow.errorReason || parsedLn?.error || 'Not matched'}
                                    </span>
                                    {(batchDiagnosticsByLine.get(simIdx)?.length || 0) > 0 && (
                                      <div className="space-y-0.5">
                                        {batchDiagnosticsByLine.get(simIdx)!.map((d, dIdx) => (
                                          <div
                                            key={`bdiag_err_${simIdx}_${d.token}_${dIdx}`}
                                            className="text-[10px] text-red-900 flex flex-wrap items-center gap-1"
                                          >
                                            <span className="font-mono-num font-bold">{d.token}:</span>
                                            <span>
                                              {d.status === 'NOT_FOUND'
                                                ? 'Pending me nahi mila'
                                                : d.status === 'ALREADY_PLANNED'
                                                ? `Pehle se planned${
                                                    d.plannedInVehicles?.[0]
                                                      ? ` (${d.plannedInVehicles[0].vehicleNo})`
                                                      : ''
                                                  }`
                                                : `Filter se chhupa${
                                                    d.matchedRoute ? ` (${d.matchedRoute})` : ''
                                                  }`}
                                            </span>
                                          </div>
                                        ))}
                                      </div>
                                    )}
                                  </div>
                                )}
                              </td>
                              <td className="py-1 px-2 text-center whitespace-nowrap">
                                <div className="inline-flex items-center gap-1">
                                  {onLoadBatchRowInQuickInput &&
                                    (row.vehicleNo.trim() || row.partiesText.trim()) && (
                                      <button
                                        type="button"
                                        tabIndex={-1}
                                        onClick={() => {
                                          const expanded = shortNameAliases
                                            ? expandAliasTokensInInput(
                                                row.partiesText.trim(),
                                                shortNameAliases
                                              )
                                            : row.partiesText.trim();
                                          onLoadBatchRowInQuickInput({
                                            tokensText: expanded || row.partiesText.trim(),
                                            vehicleNo: row.vehicleNo.trim().toUpperCase(),
                                          });
                                          setShowMultiTruckModal(false);
                                        }}
                                        title="Quick Input + Pre-Demand SKU Table me open karke SKUs check/edit karein"
                                        className="px-1.5 py-0.5 text-[10px] font-semibold bg-indigo-50 hover:bg-indigo-100 text-indigo-900 border border-indigo-200 rounded"
                                      >
                                        SKUs
                                      </button>
                                    )}
                                  <button
                                    type="button"
                                    tabIndex={-1}
                                    onClick={() =>
                                      setBatchGridRows((prev) =>
                                        prev.length <= 1
                                          ? makeBlankBatchRows(5)
                                          : prev.filter((_, i) => i !== rIdx)
                                      )
                                    }
                                    title="Remove row"
                                    className="p-1 text-slate-400 hover:text-red-700 rounded"
                                  >
                                    <Trash2 className="w-3 h-3" />
                                  </button>
                                </div>
                              </td>
                            </tr>
                          );
                        })}
                      </tbody>
                    </table>
                  </div>
                  <div className="flex flex-wrap items-center justify-between gap-2 text-[11px]">
                    <div className="flex flex-wrap items-center gap-2">
                      <button
                        type="button"
                        onClick={() =>
                          setBatchGridRows((prev) => [...prev, ...makeBlankBatchRows(10)])
                        }
                        className="inline-flex items-center gap-1 px-2.5 py-1 font-semibold text-indigo-900 bg-indigo-50 border border-indigo-200 hover:bg-indigo-100 rounded"
                      >
                        <Plus className="w-3 h-3" />
                        + 10 Rows (40–50 Trucks)
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          setBatchGridRows(makeBlankBatchRows(10));
                          setMultiTruckRawText('');
                          setMultiTruckResultNote(null);
                        }}
                        className="px-2.5 py-1 font-medium text-slate-600 bg-white border border-slate-300 hover:bg-slate-100 rounded"
                      >
                        Clear Grid
                      </button>
                    </div>
                    <span className="text-slate-500">
                      Tip: Gaadi me 4 digit daal kar <kbd className="px-1 bg-slate-100 border border-slate-300 rounded font-mono-num">Enter</kbd> dabayein · Parties me <kbd className="px-1 bg-slate-100 border border-slate-300 rounded font-mono-num">Shift+Enter</kbd> agle truck par le jayega.
                    </span>
                  </div>
                </>
              ) : (
                <>
                  <textarea
                    rows={11}
                    value={multiTruckRawText}
                    onChange={(e) => setMultiTruckRawText(e.target.value)}
                    placeholder={`Excel ke 2 columns seedhe Ctrl+C -> Ctrl+V karein (Col A = Gaadi No, Col B = Saare DR Codes):\nPB04AA1446\t81, 14, 205\nPB 04 AB 2211\t105 108 210\t600 MT\n1446\t"81\n14"\nHOLD\t210, 212\n\nYa inline shorthand ke sath:\nUP70AB1234\t81(DP=30,BGF=20) 14\t600 MT`}
                    className="w-full px-3 py-2.5 text-xs font-mono-num border border-slate-300 rounded-md bg-amber-50/30 text-slate-900 focus:outline-none focus:ring-2 focus:ring-indigo-600"
                  />

                  {parsedMultiTruckLines.length > 0 && (
                    <div className="border border-slate-200 rounded-md overflow-hidden">
                      <div className="px-3 py-1.5 bg-slate-100 text-[11px] font-semibold text-slate-700 flex items-center justify-between">
                        <span>
                          Live Batch Simulation ({batchSimulation?.readyCount || 0}/
                          {parsedMultiTruckLines.length} matched ·{' '}
                          {batchSimulation?.totalBags.toLocaleString() || 0} Bags ·{' '}
                          {(batchSimulation?.totalMt || 0).toFixed(2)} MT)
                        </span>
                        <span className="text-slate-500">
                          Cumulative check — no double count
                        </span>
                      </div>
                      <div className="divide-y divide-slate-100 max-h-48 overflow-y-auto text-[11px] font-mono-num">
                        {parsedMultiTruckLines.map((ln, idx) => {
                          const simRow = batchSimulation?.rows[idx];
                          return (
                            <div
                              key={`${ln.lineNo}_${ln.rawLine}`}
                              className={`px-3 py-1.5 flex items-center justify-between gap-2 ${
                                simRow && !simRow.valid
                                  ? 'bg-red-50 text-red-900'
                                  : 'bg-white text-slate-800'
                              }`}
                            >
                              <div className="truncate">
                                <span className="font-bold">
                                  #{ln.lineNo} {ln.vehicleNo}
                                </span>
                                {ln.isHoldPlaceholder && (
                                  <span className="ml-1.5 text-amber-700 font-semibold">[HOLD]</span>
                                )}
                                <span className="mx-1.5 text-slate-400">→</span>
                                <span>{ln.partiesText || '—'}</span>
                                {ln.freightRate > 0 && (
                                  <span className="ml-2 text-emerald-700">
                                    ₹{ln.freightRate}/
                                    {ln.freightMode === 'PER_BAG'
                                      ? 'Bag'
                                      : ln.freightMode === 'PER_MT'
                                      ? 'MT'
                                      : 'Fix'}
                                  </span>
                                )}
                              </div>
                              <span
                                className={`shrink-0 font-semibold ${
                                  simRow?.valid ? 'text-emerald-700' : 'text-red-700'
                                }`}
                              >
                                {simRow?.valid
                                  ? `${simRow.bags}b · ${simRow.mt.toFixed(1)}T`
                                  : simRow?.errorReason || ln.error || 'Unmatched'}
                              </span>
                            </div>
                          );
                        })}
                      </div>
                    </div>
                  )}
                </>
              )}

              {multiTruckResultNote && (
                <div className="p-2.5 rounded border border-emerald-300 bg-emerald-50 text-xs text-emerald-950 font-medium">
                  {multiTruckResultNote}
                </div>
              )}
            </div>

            <div className="px-5 py-3 border-t border-slate-200 bg-slate-50 flex flex-wrap items-center justify-between gap-2">
              <div className="text-[11px] text-slate-600">
                Supports <code className="font-mono-num">81(DP=30,BGF=20)</code>,{' '}
                <code className="font-mono-num">81(-MK)</code>, <code className="font-mono-num">81=100</code>, Excel tabs &amp; <code className="font-mono-num">HOLD</code>.
              </div>
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={() => setShowMultiTruckModal(false)}
                  className="px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-100 rounded-md"
                >
                  Close
                </button>
                <button
                  type="button"
                  disabled={
                    parsedMultiTruckLines.filter((l, i) =>
                      !l.error && (batchSimulation ? batchSimulation.rows[i]?.valid : true)
                    ).length === 0
                  }
                  onClick={() => {
                    const valid = parsedMultiTruckLines.filter((l, i) =>
                      !l.error && (batchSimulation ? batchSimulation.rows[i]?.valid : true)
                    );
                    if (valid.length === 0) return;
                    const res = onBatchMultiTruckGenerate(valid);
                    if (res.createdCount > 0) {
                      setMultiTruckResultNote(
                        `${res.createdCount} Demand(s) generate aur Archive me save ho gayin!${
                          res.failedTokens.length > 0
                            ? ` Failed: ${res.failedTokens.join(', ')}`
                            : ''
                        }`
                      );
                      if (res.failedTokens.length === 0) {
                        setMultiTruckRawText('');
                        setBatchGridRows(makeBlankBatchRows(10));
                      }
                    } else {
                      setMultiTruckResultNote(
                        `Koi demand generate nahi ho saki — check DR/AG codes (${res.failedTokens.join(', ')}).`
                      );
                    }
                  }}
                  className="inline-flex items-center gap-1.5 px-4 py-1.5 text-xs font-semibold text-white bg-indigo-700 hover:bg-indigo-800 disabled:opacity-40 rounded-md"
                >
                  <Zap className="w-3.5 h-3.5" />
                  Generate All ({batchSimulation?.readyCount ?? parsedMultiTruckLines.filter((l) => !l.error).length}) Demands
                </button>
              </div>
            </div>
          </div>
        </div>
      )}
    </div>
  );
});
