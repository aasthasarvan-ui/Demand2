import React, { useDeferredValue, useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  Archive,
  Calendar,
  CheckCircle2,
  ClipboardList,
  Clock,
  Code2,
  DatabaseBackup,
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
  RefreshCw,
  RotateCcw,
  Route as RouteIcon,
  Save,
  Scale,
  Search,
  ShieldAlert,
  Sparkles,
  Trash2,
  Truck,
  Upload,
  X,
  Zap,
} from 'lucide-react';
import {
  buildDemandPlantStyleMap,
  getDistributionChannelStyle,
  getPlantCodeStyle,
  normalizeBadgePlantCode,
} from '../utils/colorEngine';
import { TruckCostOptimizerCard } from './TruckCostOptimizerCard';
import { AnimatedNumber, TruckLoadGauge } from './VisualEffects';
import { playSoundFx } from '../utils/soundFx';
import {
  AdjacentRoutePair,
  AgencyRule,
  ArchiveRecord,
  CleanedOrderRow,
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
  QuickInputTokenDiagnostic,
  QuickPlanMode,
  ShortNameAliases,
  SkuSubstituteRule,
  VehicleDirectoryEntry,
  VehicleWarningEntry,
} from '../types/demand';
import {
  detectDuplicatePendingOrders,
  expandAliasTokensInInput,
  getMaterialShortLabel,
  getPartyShortLabel,
  getVehicleWarning,
  nextHoldPlaceholderVehicle,
  parseMultiTruckBatchText,
} from '../utils/dispatchExtras';
import {
  buildOrderPlanKey,
  buildPlannedQtyMap,
  collectAvailableOrderDatesForInput,
  computeOrderAgeDays,
  diagnoseQuickInputTokens,
  extractAgency,
  isPosOrderRow,
  lookupSearchTermStatusInPending,
  parseUnitWeightKg,
  pickFifoPartiesForCapacity,
  previewQuickInputDemand,
  routeMatches,
  tokenizeInSequence,
} from '../utils/demandEngine';
import {
  buildCreditAlertLookup,
  buildLiveFgBalanceRows,
  CreditAlertInfo,
  detectSameDayDoubleLoads,
  enrichVariantShortagesWithPipeline,
  findLastTripForVehicle,
  findSmallBagMergers,
  findStockSubstitutes,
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
  quickFreightMode: '' | 'FIXED' | 'PER_BAG' | 'PER_MT';
  quickFreightRate: string;
  defaultQuickFreightMode?: '' | 'FIXED' | 'PER_BAG' | 'PER_MT';
  recentFreightPresets?: Array<{ mode: 'FIXED' | 'PER_BAG' | 'PER_MT'; rate: number }>;
  lastUnmatchedTokens: string[];
  onChangeVehicleNo: (val: string) => void;
  onChangeRawParties: (val: string) => void;
  onChangeRouteFilter: (val: string) => void;
  onChangePlanMode: (mode: QuickPlanMode) => void;
  onChangePosCode: (val: string) => void;
  onChangeSelectedOrderDates: (dates: string[]) => void;
  onChangeQuickFreightMode: (mode: '' | 'FIXED' | 'PER_BAG' | 'PER_MT') => void;
  onChangeQuickFreightRate: (val: string) => void;
  onChangeDefaultQuickFreightMode?: (mode: '' | 'FIXED' | 'PER_BAG' | 'PER_MT') => void;
  onRemoveRecentFreightPreset?: (idx: number) => void;
  onOpenManualDemand: (prefillDr?: string) => void;
  onOpenManualExcelUpload: () => void;
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  currentMatrix: DemandMatrixData | null;
  hasUnsavedEdits: boolean;
  onGenerateDemand: () => void;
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

export const QuickInputView: React.FC<QuickInputViewProps> = ({
  vehicleNo,
  rawParties,
  routeFilter,
  planMode,
  posCode,
  selectedOrderDates,
  quickFreightMode,
  quickFreightRate,
  defaultQuickFreightMode = '',
  recentFreightPresets = [],
  lastUnmatchedTokens,
  onChangeVehicleNo,
  onChangeRawParties,
  onChangeRouteFilter,
  onChangePlanMode,
  onChangePosCode,
  onChangeSelectedOrderDates,
  onChangeQuickFreightMode,
  onChangeQuickFreightRate,
  onChangeDefaultQuickFreightMode,
  onRemoveRecentFreightPreset,
  onOpenManualDemand,
  onOpenManualExcelUpload,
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
  yesterdayCarryForwardItems = [],
  onLoadCarryForwardDemand,
}) => {
  const [partyPickerSearch, setPartyPickerSearch] = useState('');
  const [sortByOldest, setSortByOldest] = useState(false);
  const [ageFilter, setAgeFilter] = useState<'ALL' | 'FRESH' | 'AGING' | 'URGENT'>('ALL');
  const [showAllVariantsPreview, setShowAllVariantsPreview] = useState(false);
  const [quickCapMt, setQuickCapMt] = useState<number>(16);
  const [quickMaxBags, setQuickMaxBags] = useState<number>(0);
  const [selectedPartyOrder, setSelectedPartyOrder] = useState<string[]>([]);
  const [voiceField, setVoiceField] = useState<'vehicle' | 'rate' | 'parties' | null>(null);
  const [showMultiTruckModal, setShowMultiTruckModal] = useState(false);
  const [multiTruckRawText, setMultiTruckRawText] = useState('');
  const [multiTruckResultNote, setMultiTruckResultNote] = useState<string | null>(null);
  const [orderDatePopupEnabled, setOrderDatePopupEnabled] = useState<boolean>(() => {
    try {
      const saved = localStorage.getItem('gd_order_date_popup_enabled');
      return saved === null ? true : saved === 'true';
    } catch {
      return true;
    }
  });
  const [showOrderDatePopup, setShowOrderDatePopup] = useState(false);
  const [popupDraftDates, setPopupDraftDates] = useState<string[]>([]);
  const lastAutoDatePopupSigRef = useRef<string>('');
  const vehicleInputRef = useRef<HTMLInputElement | null>(null);
  const freightRateInputRef = useRef<HTMLInputElement | null>(null);
  const partiesInputRef = useRef<HTMLTextAreaElement | null>(null);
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
      }),
    [expandedDeferredParties, routeFilter, cleanedData, archive, planMode, posCode, defaultBagWeightKg]
  );

  useEffect(() => {
    try {
      localStorage.setItem('gd_order_date_popup_enabled', String(orderDatePopupEnabled));
    } catch {
      // ignore storage errors
    }
  }, [orderDatePopupEnabled]);

  useEffect(() => {
    if (selectedOrderDates.length === 0) return;
    const valid = new Set(availableOrderDates.map((d) => d.dateIso));
    const filtered = selectedOrderDates.filter((d) => valid.has(d));
    if (filtered.length !== selectedOrderDates.length) {
      onChangeSelectedOrderDates(filtered);
    }
  }, [availableOrderDates, selectedOrderDates, onChangeSelectedOrderDates]);

  const multiDatePopupSignature = useMemo(() => {
    if (availableOrderDates.length < 2) return '';
    return [
      expandedDeferredParties.trim().toUpperCase(),
      posCode.trim().toUpperCase(),
      routeFilter.trim().toUpperCase(),
      planMode,
      availableOrderDates.map((d) => `${d.dateIso}:${d.totalBags}`).join(','),
    ].join('|');
  }, [availableOrderDates, expandedDeferredParties, posCode, routeFilter, planMode]);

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
      setShowOrderDatePopup(true);
    }, 650);
    return () => window.clearTimeout(timer);
  }, [multiDatePopupSignature, orderDatePopupEnabled, selectedOrderDates]);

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

  const openOrderDatePopupNow = () => {
    if (availableOrderDates.length === 0) return;
    if (multiDatePopupSignature) {
      lastAutoDatePopupSigRef.current = multiDatePopupSignature;
    }
    setPopupDraftDates(selectedOrderDates);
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
      defaultBagWeightKg,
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
    defaultBagWeightKg,
  ]);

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

  const activeVehicleWarning = useMemo(
    () => getVehicleWarning(vehicleNo, vehicleWarnings),
    [vehicleNo, vehicleWarnings]
  );

  const parsedMultiTruckLines = useMemo(
    () =>
      showMultiTruckModal
        ? parseMultiTruckBatchText(multiTruckRawText, archive, defaultQuickFreightMode)
        : [],
    [showMultiTruckModal, multiTruckRawText, archive, defaultQuickFreightMode]
  );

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

  const liveFgBalances = useMemo(() => {
    if (livePreview.shortVariantCount === 0) return [];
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
    livePreview.shortVariantCount,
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

  const matchedVehicleEntry = useMemo(() => {
    const vehKey = vehicleNo.trim().toUpperCase().replace(/\s+/g, '');
    if (!vehKey) return null;
    return (
      vehicleDirectory.find(
        (v) => v.vehicleNo.trim().toUpperCase().replace(/\s+/g, '') === vehKey
      ) || null
    );
  }, [vehicleDirectory, vehicleNo]);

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
    const totalArchivedQty = archive.reduce((s, r) => s + (Number(r.qty) || 0), 0);
    const uniqueDemands = new Set(archive.map((r) => r.demandId)).size;
    const uniqueVehicles = new Set(archive.map((r) => r.vehicleNo)).size;
    const totalUnplannedAvail = unplannedAgencies.reduce((s, a) => s + a.availQty, 0);
    return {
      totalSapOpen,
      totalArchivedQty,
      uniqueDemands,
      uniqueVehicles,
      totalUnplannedAvail,
    };
  }, [cleanedData, archive, unplannedAgencies]);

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

  const handleToggleVoice = (target: 'vehicle' | 'rate' | 'parties') => {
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
      } else if (act === 'focus-vehicle') {
        vehicleInputRef.current?.focus();
        vehicleInputRef.current?.select();
      } else if (act === 'focus-rate') {
        freightRateInputRef.current?.focus();
        freightRateInputRef.current?.select();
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

  return (
    <div className="space-y-6">
      {/* Demo Data Notice Banner — lets users remove demo data in 1 click */}
      {isDemoData && (
        <div className="no-print bg-amber-50 border border-amber-200 rounded-lg px-4 py-2.5 flex flex-wrap items-center justify-between gap-3">
          <div className="text-xs text-amber-950">
            <strong>Demo Data Loaded:</strong> Sample SAP pending orders testing ke liye load hain.
            Apni asli file import karein ya demo data hata dein.
          </div>
          <div className="flex items-center gap-2 shrink-0">
            <button
              type="button"
              onClick={onRemoveDemoData}
              title="Remove Demo Data from workspace"
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-red-800 bg-white border border-red-300 hover:bg-red-50 rounded-md transition-colors whitespace-nowrap"
            >
              <Trash2 className="w-3.5 h-3.5" />
              Remove Demo Data
            </button>
            <button
              type="button"
              onClick={onTriggerImportFile}
              title="Import Pending Order File [Alt+I]"
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md transition-colors whitespace-nowrap"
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
          <div className="flex items-center gap-2">
            <Clock className="w-3.5 h-3.5 text-sky-700 shrink-0" />
            <span>
              <strong>Draft Restored:</strong> Pichhla unsaved Quick Input draft automatic recover ho gaya hai (Clear dabane par reset hoga).
            </span>
          </div>
          {onDismissAutoDraftBanner && (
            <button
              type="button"
              onClick={onDismissAutoDraftBanner}
              className="px-2 py-0.5 text-[11px] font-medium text-sky-800 hover:bg-sky-100 rounded border border-sky-200"
            >
              Dismiss
            </button>
          )}
        </div>
      )}

      {/* Carry-Forward / Postponed Demands Priority Strip */}
      {yesterdayCarryForwardItems.length > 0 && (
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
                className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded bg-white border border-amber-300 hover:bg-amber-100 text-amber-950 font-mono-num font-semibold transition-colors"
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
      {waitingGateQueue.length > 0 && (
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
                className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded bg-white border border-indigo-300 hover:bg-indigo-100 text-indigo-950 font-mono-num font-semibold transition-colors"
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

      {/* Unboxed Quantitative Strip */}
      <div className="grid grid-cols-2 lg:grid-cols-4 border border-slate-200 bg-white rounded-lg divide-y lg:divide-y-0 lg:divide-x divide-slate-200">
        <div className="p-4">
          <div className="text-xs font-medium text-slate-500">SAP Open Qty (Pending)</div>
          <div className="mt-1 flex items-baseline gap-2">
            <span className="text-2xl font-semibold text-slate-900 font-mono-num">
              <AnimatedNumber value={metrics.totalSapOpen} />
            </span>
            <span className="text-xs text-slate-500 font-mono-num">
              / {cleanedData.length} lines
            </span>
          </div>
        </div>
        <div className="p-4">
          <div className="text-xs font-medium text-slate-500">Unplanned Qty Available</div>
          <div className="mt-1 flex items-baseline gap-2">
            <span className="text-2xl font-semibold text-blue-700 font-mono-num">
              <AnimatedNumber value={metrics.totalUnplannedAvail} />
            </span>
            <span className="text-xs text-slate-500">
              {unplannedAgencies.length} parties ready
            </span>
          </div>
        </div>
        <div className="p-4">
          <div className="text-xs font-medium text-slate-500">Archived Planned Qty</div>
          <div className="mt-1 flex items-baseline gap-2">
            <span className="text-2xl font-semibold text-slate-900 font-mono-num">
              <AnimatedNumber value={metrics.totalArchivedQty} />
            </span>
            <span className="text-xs text-slate-500">
              {metrics.uniqueDemands} demands
            </span>
          </div>
        </div>
        <div className="p-4">
          <div className="text-xs font-medium text-slate-500">Vehicles Dispatched</div>
          <div className="mt-1 flex items-baseline gap-2">
            <span className="text-2xl font-semibold text-slate-900 font-mono-num">
              <AnimatedNumber value={metrics.uniqueVehicles} />
            </span>
            <span className="text-xs text-slate-500">active gaadis</span>
          </div>
        </div>
      </div>

      {/* Main 2-Column Workspace */}
      <div className="grid grid-cols-1 lg:grid-cols-12 gap-6 items-stretch">
        {/* Left: Quick Input Sheet Form */}
        <section className="lg:col-span-7 min-w-0 bg-white border border-slate-200 rounded-lg p-6 flex flex-col justify-between">
          <div className="space-y-5">
            <div className="flex items-start justify-between gap-4 border-b border-slate-100 pb-4">
              <div>
                <h1 className="text-xl font-semibold text-slate-900 tracking-tight">
                  Quick Input — Typed Sequence Demand
                </h1>
                <p className="text-sm text-slate-500 mt-1">
                  Enter Vehicle No and party sequence (AG No, DR Code, or Sales Order). Already
                  planned orders are automatically excluded to prevent double dispatch.
                </p>
              </div>
              <div className="flex flex-wrap items-center gap-2 shrink-0">
                {onOpenMasterSheet && (
                  <button
                    type="button"
                    onClick={onOpenMasterSheet}
                    title="Open Vehicle & DR/Agency/Route Master Sheet [Ctrl+Alt+V]"
                    className="inline-flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-semibold text-teal-800 bg-teal-50 border border-teal-300 hover:bg-teal-100 rounded-md transition-colors whitespace-nowrap"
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
                    title="Ek sath 10-20 gaadiyan paste/enter karke saari demands 1 click me generate karein"
                    className="inline-flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-semibold text-indigo-900 bg-indigo-50 border border-indigo-300 hover:bg-indigo-100 rounded-md transition-colors whitespace-nowrap"
                  >
                    <Layers className="w-3.5 h-3.5" />
                    Multi-Truck Pad
                  </button>
                )}
                {onOpenWhatsAppParser && (
                  <button
                    type="button"
                    onClick={onOpenWhatsAppParser}
                    title="Shortcut: Alt + W"
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-emerald-800 bg-emerald-50 border border-emerald-300 hover:bg-emerald-100 rounded-md transition-colors whitespace-nowrap"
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
                  onClick={() => {
                    onClearQuickInput();
                    requestAnimationFrame(() => {
                      vehicleInputRef.current?.focus();
                      vehicleInputRef.current?.select();
                    });
                  }}
                  title="Clear Quick Input [Alt+Shift+Backspace]"
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-600 hover:text-slate-900 border border-slate-200 rounded-md hover:bg-slate-50 transition-colors whitespace-nowrap"
                >
                  <RotateCcw className="w-3.5 h-3.5" />
                  Clear
                  <kbd className="hidden sm:inline px-1 py-0.5 text-[10px] font-mono-num bg-slate-100 text-slate-600 border border-slate-300 rounded">
                    Alt+⇧+⌫
                  </kbd>
                </button>
              </div>
            </div>

            {/* Live Quick Input Running Total & Uploaded FG Stock Variant Shortage Check */}
            <div
              className={`rounded-lg border px-4 py-3 space-y-2.5 ${
                livePreview.shortVariantCount > 0
                  ? 'bg-red-50/60 border-red-200'
                  : livePreview.totalQty > 0
                  ? 'bg-blue-50/60 border-blue-200'
                  : 'bg-slate-50 border-slate-200'
              }`}
            >
              <div className="flex flex-wrap items-center justify-between gap-3">
                <div className="flex flex-wrap items-center gap-x-5 gap-y-1 text-xs">
                  <div>
                    <span className="text-slate-500">Live Demand Total: </span>
                    <strong className="text-base font-bold text-slate-900 font-mono-num">
                      {livePreview.totalQty.toLocaleString()}
                    </strong>
                    <span className="text-slate-600 ml-1">units</span>
                  </div>
                  <div className="font-mono-num text-slate-700">
                    Est. Load: <strong className="text-slate-900">{livePreview.totalMt.toFixed(2)} MT</strong>
                  </div>
                  <div className="font-mono-num text-slate-700">
                    Parties: <strong className="text-slate-900">{livePreview.matchedPartiesCount}</strong>
                    <span className="text-slate-400 mx-1">·</span>
                    Lines: <strong className="text-slate-900">{livePreview.matchedOrderLines}</strong>
                  </div>
                </div>

                <div className="flex flex-wrap items-center gap-2 text-xs">
                  {fgStock.length > 0 && livePreview.variantBreakdown.length > 0 ? (
                    <>
                      {livePreview.shortVariantCount > 0 ? (
                        <span className="inline-flex items-center gap-1.5 font-semibold text-red-800">
                          <AlertTriangle className="w-3.5 h-3.5 text-red-600 shrink-0" />
                          {livePreview.shortVariantCount} Variant Short (−{livePreview.totalShortQty.toLocaleString()} units)
                        </span>
                      ) : (
                        <span className="inline-flex items-center gap-1.5 font-semibold text-emerald-800">
                          <CheckCircle2 className="w-3.5 h-3.5 text-emerald-600 shrink-0" />
                          All {livePreview.variantBreakdown.length} Variants Available in FG Stock
                        </span>
                      )}
                      {onOpenPipelineHub && (
                        <button
                          type="button"
                          onClick={onOpenPipelineHub}
                          className="inline-flex items-center gap-1 px-2 py-0.5 rounded border border-emerald-200 bg-white text-[11px] font-semibold text-emerald-800 hover:bg-emerald-50"
                        >
                          Live FG &amp; Mill →
                        </button>
                      )}
                    </>
                  ) : fgStock.length === 0 && onOpenRoutePlanner ? (
                    <button
                      type="button"
                      onClick={onOpenRoutePlanner}
                      className="inline-flex items-center gap-1 text-[11px] font-medium text-sky-700 hover:underline"
                    >
                      <Package className="w-3 h-3" />
                      Upload FG Stock for live shortage check
                    </button>
                  ) : (
                    <span className="text-[11px] text-slate-500">
                      Type AG / DR / SO below for live demand total
                    </span>
                  )}
                </div>
              </div>

              <div className="flex flex-wrap items-center justify-between gap-2 text-[11px] pt-1 border-t border-slate-200/70">
                <div className="flex flex-wrap items-center gap-2">
                  <span className="text-slate-600 font-medium">Target Truck:</span>
                  {[0, 9, 12, 16, 20, 25].map((cap) => (
                    <button
                      key={cap}
                      type="button"
                      onClick={() => setQuickCapMt(cap)}
                      className={`px-2 py-0.5 rounded border font-mono-num ${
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
                      className="w-16 px-1.5 py-0.5 border border-slate-300 rounded font-mono-num bg-white"
                    />
                  </label>
                </div>
                {quickCapMt > 0 && livePreview.totalMt > 0 && (
                  <div className="font-mono-num font-semibold">
                    {livePreview.totalMt > quickCapMt ? (
                      <span className="text-red-700">
                        Over by +{(livePreview.totalMt - quickCapMt).toFixed(2)} MT
                      </span>
                    ) : (
                      <span className="text-emerald-700">
                        {(quickCapMt - livePreview.totalMt).toFixed(2)} MT space left (
                        {Math.round((livePreview.totalMt / quickCapMt) * 100)}%)
                      </span>
                    )}
                    {quickMaxBags > 0 && (
                      <span
                        className={`ml-2 ${
                          livePreview.totalQty > quickMaxBags ? 'text-red-700' : 'text-slate-600'
                        }`}
                      >
                        · {livePreview.totalQty}/{quickMaxBags} bags
                      </span>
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
                          className="inline-flex items-center gap-1 px-1.5 py-0.5 rounded border font-mono-num font-semibold text-[10px]"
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
                          className="inline-flex items-center gap-1 px-1.5 py-0.5 rounded border font-mono-num font-semibold text-[10px]"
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

              {smallBagMergers.length > 0 && (
                <div className="flex flex-wrap items-center gap-1.5 text-[11px]">
                  <span className="font-semibold text-blue-800">
                    Chhota-Bag Merger (≤20 bags):
                  </span>
                  {smallBagMergers.map((m) => (
                    <button
                      key={m.token + m.drCode}
                      type="button"
                      onClick={() => handleAppendToken(m.token)}
                      className="px-2 py-0.5 rounded bg-white border border-blue-200 text-blue-800 hover:bg-blue-50 font-mono-num"
                    >
                      + {m.token} ({m.availQty})
                    </button>
                  ))}
                </div>
              )}

              {underLoadTopups.length > 0 && (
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
                      className="px-2 py-0.5 rounded bg-white border border-emerald-300 text-emerald-900 hover:bg-emerald-100 font-mono-num"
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

              {livePreview.variantBreakdown.length > 0 && (
                <div className="border-t border-slate-200/80 pt-2">
                  <div className="flex items-center justify-between gap-2 mb-1.5">
                    <span className="text-[11px] font-semibold uppercase tracking-wide text-slate-600">
                      Variant-Wise Demand Qty{fgStock.length > 0 ? ' vs Live FG + Mill Pipeline' : ''} ({livePreview.variantBreakdown.length} SKUs)
                    </span>
                    <div className="flex items-center gap-3">
                      {onOpenPipelineHub && (
                        <button
                          type="button"
                          onClick={onOpenPipelineHub}
                          className="text-[11px] font-semibold text-emerald-700 hover:underline"
                        >
                          + Log Mill Prod / Pipeline
                        </button>
                      )}
                      {livePreview.variantBreakdown.length > 5 && (
                        <button
                          type="button"
                          onClick={() => setShowAllVariantsPreview((v) => !v)}
                          className="text-[11px] font-medium text-blue-700 hover:underline"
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
                                  <td className="px-2 py-1 text-right font-mono-num">
                                    {v.fgAvailableForDemand ?? 0}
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
                </div>
              )}
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-2 xl:grid-cols-12 gap-3.5 items-start">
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
                      className="px-1.5 py-0.5 text-[10px] font-semibold rounded border border-amber-300 bg-amber-50 hover:bg-amber-100 text-amber-900"
                    >
                      Hold Gaadi
                    </button>
                    {speechSupported && (
                      <button
                        type="button"
                        onClick={() => handleToggleVoice('vehicle')}
                        title="Bolkar Gaadi No ya last 4 digit likhein (e.g. '1446' ya 'HR 38 X 1446')"
                        className={`inline-flex items-center gap-1 px-1.5 py-0.5 text-[10px] font-semibold rounded border transition-colors ${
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
                    if (e.key === 'Enter' && !e.ctrlKey && !e.metaKey && !e.altKey) {
                      e.preventDefault();
                      if (suffixVehicleMatch) {
                        applyFullVehicle(
                          suffixVehicleMatch.vehicleNo,
                          suffixVehicleMatch.defaultCapacityMt,
                          suffixVehicleMatch.maxBags,
                          suffixVehicleMatch.lastRoute
                        );
                      }
                      requestAnimationFrame(() => {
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
                  placeholder="Type last 4 digits e.g. 1446 + Enter"
                  className="w-full px-3.5 py-2.5 text-sm font-mono-num uppercase bg-amber-50/40 border border-slate-300 rounded-md text-slate-900 placeholder:text-slate-400 focus:outline-none focus:ring-2 focus:ring-blue-600 focus:border-blue-600"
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
                      className="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-blue-600 hover:bg-blue-700 text-white font-mono-num font-semibold"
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
                      className="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-teal-50 hover:bg-teal-100 text-teal-900 border border-teal-300 font-mono-num font-semibold"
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
                        className="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-indigo-50 hover:bg-indigo-100 text-indigo-900 border border-indigo-300 font-semibold transition-colors"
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
                        className="px-1.5 py-0.5 text-[10px] font-mono-num font-semibold bg-slate-100 hover:bg-blue-50 text-slate-700 hover:text-blue-800 border border-slate-300 rounded transition-colors"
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
                        className={`inline-flex items-center gap-1 px-1.5 py-0.5 text-[10px] font-semibold rounded border transition-colors ${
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
                <div className="flex items-stretch gap-1.5">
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
                        const ch = e.key.toLowerCase();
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
                    className={`w-28 sm:w-32 px-3 py-2.5 text-sm font-mono-num font-semibold border rounded-md text-slate-900 placeholder:text-slate-400 focus:outline-none focus:ring-2 focus:ring-blue-600 focus:border-blue-600 ${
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
                        className={`px-2 py-1.5 text-[11px] font-semibold transition-colors whitespace-nowrap ${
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
                <div className="mt-1 text-[10px] font-mono-num leading-snug">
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
                              className={`px-1.5 py-0.5 rounded font-semibold transition-colors ${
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
                                className="px-1.5 py-0.5 font-semibold"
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
                    className="w-full min-w-0 px-3 py-2.5 text-sm font-mono-num bg-amber-50/40 border border-slate-300 rounded-md text-slate-900 placeholder:text-slate-400 focus:outline-none focus:ring-2 focus:ring-blue-600 focus:border-blue-600"
                  />
                  {routesAvailable.length > 0 && (
                    <select
                      aria-label="Pick route"
                      value={routesAvailable.includes(routeFilter) ? routeFilter : ''}
                      onChange={(e) => onChangeRouteFilter(e.target.value)}
                      className="px-2 py-2.5 text-sm border border-slate-300 rounded-md bg-white text-slate-700 focus:outline-none focus:ring-2 focus:ring-blue-600"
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
                  className={`w-full px-3 py-2.5 text-sm font-mono-num uppercase border rounded-md text-slate-900 placeholder:text-slate-400 focus:outline-none focus:ring-2 focus:ring-blue-600 focus:border-blue-600 ${
                    planMode === 'POS'
                      ? 'bg-sky-50 border-sky-400'
                      : 'bg-amber-50/40 border-slate-300'
                  }`}
                />
              </div>
            </div>

            {/* Demand Plan Channel Mode Selector */}
            <div>
              <div className="flex items-center justify-between mb-1.5">
                <span className="text-xs font-semibold uppercase tracking-wide text-slate-600">
                  Demand Plan Mode (Standard / POS / Open Market / Self Pickup Ex-Factory)
                </span>
              </div>
              <div className="grid grid-cols-2 sm:grid-cols-5 gap-2">
                {(
                  [
                    { id: 'ALL', label: 'All / Auto', active: 'bg-slate-900 text-white border-slate-900' },
                    { id: 'STANDARD', label: 'Standard', active: 'bg-blue-700 text-white border-blue-700' },
                    { id: 'POS', label: 'POS + DR Code', active: 'bg-sky-700 text-white border-sky-700' },
                    { id: 'OPEN_MARKET', label: 'Open Market + DR', active: 'bg-emerald-700 text-white border-emerald-700' },
                    { id: 'SELF_PICKUP', label: 'Self Pickup (Tempo)', active: 'bg-teal-700 text-white border-teal-700' },
                  ] as const
                ).map((opt) => (
                  <button
                    key={opt.id}
                    type="button"
                    onClick={() => onChangePlanMode(opt.id)}
                    className={`px-3 py-2 text-xs font-semibold rounded-md border transition-colors whitespace-nowrap ${
                      planMode === opt.id
                        ? opt.active
                        : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
                    }`}
                  >
                    {opt.label}
                  </button>
                ))}
              </div>
            </div>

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
                    className={`inline-flex items-center gap-1 px-2 py-0.5 text-[10px] font-semibold rounded border transition-colors whitespace-nowrap ${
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
                      className={`inline-flex items-center gap-1 px-2 py-0.5 text-[10px] font-semibold rounded border transition-colors ${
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
                      className="inline-flex items-center gap-1 px-2 py-0.5 text-[10px] font-semibold text-red-700 bg-red-50 hover:bg-red-100 border border-red-200 rounded transition-colors"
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
                          className="px-2 py-0.5 rounded bg-indigo-50 hover:bg-indigo-100 text-indigo-900 border border-indigo-200 font-medium transition-colors"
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
                        className={`px-1.5 py-0.5 rounded border font-mono-num ${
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
                          className={`px-1.5 py-0.5 rounded border font-mono-num transition-colors ${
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
                value={rawParties}
                onChange={(e) => onChangeRawParties(e.target.value)}
                placeholder="Type Agency No, DR Code, POS Code, Nickname, or Sales Order separated by space/comma (e.g. 81 14 205)"
                className="w-full px-3.5 py-2.5 text-sm font-mono-num bg-amber-50/40 border border-slate-300 rounded-md text-slate-900 placeholder:text-slate-400 focus:outline-none focus:ring-2 focus:ring-blue-600 focus:border-blue-600"
              />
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
              {availableOrderDates.length > 0 && (
                <div
                  className={`mt-2 rounded-md border px-3 py-2 text-xs ${
                    availableOrderDates.length >= 2 || selectedOrderDates.length > 0
                      ? 'bg-indigo-50/80 border-indigo-200'
                      : 'bg-slate-50 border-slate-200'
                  }`}
                >
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <span className="inline-flex items-center gap-1.5 font-semibold text-slate-800">
                      <Calendar className="w-3.5 h-3.5 text-indigo-700" />
                      {availableOrderDates.length >= 2
                        ? `Multiple Order Dates Found (${availableOrderDates.length}) — Date Filter:`
                        : `Order Date:`}
                    </span>
                    <div className="flex flex-wrap items-center gap-2">
                      {availableOrderDates.length >= 2 && (
                        <button
                          type="button"
                          onClick={openOrderDatePopupNow}
                          className="inline-flex items-center gap-1 px-2 py-0.5 rounded border border-indigo-300 bg-white hover:bg-indigo-100 text-[11px] font-semibold text-indigo-800 transition-colors"
                        >
                          <Calendar className="w-3 h-3" />
                          Choose in Popup
                        </button>
                      )}
                      {selectedOrderDates.length > 0 && (
                        <button
                          type="button"
                          onClick={() => onChangeSelectedOrderDates([])}
                          className="text-[11px] font-semibold text-indigo-700 hover:underline"
                        >
                          Reset (Include All Dates)
                        </button>
                      )}
                    </div>
                  </div>
                  <div className="mt-1.5 flex flex-wrap items-center gap-1.5">
                    {availableOrderDates.length >= 2 && (
                      <button
                        type="button"
                        onClick={() => onChangeSelectedOrderDates([])}
                        className={`px-2 py-1 rounded border text-[11px] font-semibold transition-colors whitespace-nowrap ${
                          selectedOrderDates.length === 0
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
                          className={`px-2 py-1 rounded border text-[11px] font-mono-num font-semibold transition-colors whitespace-nowrap ${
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
                      className={`px-2 py-0.5 rounded border text-left transition-colors ${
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
                            className="px-2 py-0.5 text-[11px] font-semibold bg-white border border-amber-400 text-amber-950 hover:bg-amber-100 rounded"
                          >
                            Clear Route Filter ({routeFilter})
                          </button>
                        )}
                        {planMode !== 'ALL' && (
                          <button
                            type="button"
                            onClick={() => onChangePlanMode('ALL')}
                            className="px-2 py-0.5 text-[11px] font-semibold bg-white border border-amber-400 text-amber-950 hover:bg-amber-100 rounded"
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
                        className={`px-2 py-1 text-[11px] font-semibold rounded border transition-colors whitespace-nowrap ${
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
                          className="pl-6 pr-2 py-1 text-[11px] border border-slate-300 rounded w-36 bg-white focus:outline-none focus:ring-1 focus:ring-blue-600"
                        />
                      </div>
                    </>
                  )}
                  {onOpenSkippedDrawer && (
                    <button
                      type="button"
                      onClick={onOpenSkippedDrawer}
                      title="Fast Search & Multi-Select Skipped Orders Drawer [Ctrl+Alt+S]"
                      className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold text-amber-900 bg-amber-50 hover:bg-amber-100 border border-amber-300 rounded transition-colors whitespace-nowrap"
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
                      className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold text-emerald-900 bg-emerald-50 hover:bg-emerald-100 border border-emerald-300 rounded transition-colors whitespace-nowrap"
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
                      className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold text-blue-700 bg-blue-50 hover:bg-blue-100 border border-blue-200 rounded transition-colors whitespace-nowrap"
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
                      className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold text-teal-900 bg-teal-50 hover:bg-teal-100 border border-teal-300 rounded transition-colors whitespace-nowrap"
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
                      className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-medium text-slate-700 bg-white hover:bg-slate-50 border border-slate-300 rounded transition-colors whitespace-nowrap"
                    >
                      <FileSpreadsheet className="w-3 h-3 text-slate-600" />
                      SAP Summary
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
                    className={`px-2 py-0.5 rounded border font-medium transition-colors ${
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
                    className={`px-2 py-0.5 rounded border font-semibold transition-colors ${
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
                    className={`px-2 py-0.5 rounded border font-semibold transition-colors ${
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
                    className={`px-2 py-0.5 rounded border font-semibold transition-colors ${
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
              ) : (
                <div className="max-h-48 overflow-y-auto border border-slate-200 rounded-md divide-y divide-slate-100">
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
          </div>

          {/* Primary Action Footer */}
          <div className="pt-5 mt-5 border-t border-slate-100 flex flex-wrap items-center justify-between gap-3">
            <div className="flex flex-wrap items-center gap-2">
              <button
                type="button"
                onClick={onGenerateDemand}
                title="Shortcut: Ctrl+Enter or Alt+G"
                className="inline-flex items-center justify-center gap-2 px-5 py-2.5 text-sm font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md transition-colors whitespace-nowrap shrink-0 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-offset-2 focus-visible:ring-blue-600"
              >
                <Play className="w-4 h-4" />
                1. Generate Demand
                <kbd className="px-1.5 py-0.5 text-[10px] font-mono-num bg-blue-800/80 text-blue-100 border border-blue-500 rounded">
                  Ctrl+↵
                </kbd>
              </button>

              <button
                type="button"
                onClick={() => onOpenManualDemand()}
                title="Shortcut: Alt+M"
                className="inline-flex items-center justify-center gap-1.5 px-3.5 py-2.5 text-xs font-semibold text-indigo-800 bg-indigo-50 border border-indigo-300 hover:bg-indigo-100 rounded-md transition-colors whitespace-nowrap shrink-0"
              >
                <FilePlus2 className="w-4 h-4 text-indigo-700" />
                Manual / Missing Order Entry
                <kbd className="px-1 py-0.5 text-[10px] font-mono-num bg-white/80 text-indigo-900 border border-indigo-200 rounded">
                  Alt+M
                </kbd>
              </button>

              <button
                type="button"
                onClick={onOpenManualExcelUpload}
                title="Shortcut: Alt+X"
                className="inline-flex items-center justify-center gap-1.5 px-3.5 py-2.5 text-xs font-semibold text-teal-800 bg-teal-50 border border-teal-300 hover:bg-teal-100 rounded-md transition-colors whitespace-nowrap shrink-0"
              >
                <FileSpreadsheet className="w-4 h-4 text-teal-700" />
                Upload Manual Excel (FG500014)
                <kbd className="px-1 py-0.5 text-[10px] font-mono-num bg-white/80 text-teal-900 border border-teal-200 rounded">
                  Alt+X
                </kbd>
              </button>
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <button
                type="button"
                onClick={onOpenExcelMacroModal}
                title="Shortcut: Alt+Shift+V"
                className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold text-teal-800 bg-teal-50 border border-teal-300 hover:bg-teal-100 rounded-md transition-colors whitespace-nowrap shrink-0"
              >
                <Code2 className="w-4 h-4 text-teal-700" />
                Excel + VBA Macro Kit
                <kbd className="px-1 py-0.5 text-[10px] font-mono-num bg-white/80 text-teal-900 border border-teal-200 rounded">
                  Alt+⇧+V
                </kbd>
              </button>
              <button
                type="button"
                onClick={onExportWorkbook}
                title="Shortcut: Alt+E"
                className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md transition-colors whitespace-nowrap shrink-0"
              >
                <FileSpreadsheet className="w-4 h-4 text-emerald-700" />
                Export .xlsx
                <kbd className="px-1 py-0.5 text-[10px] font-mono-num bg-slate-100 text-slate-700 border border-slate-300 rounded">
                  Alt+E
                </kbd>
              </button>
            </div>
          </div>
        </section>

        {/* Right: 13-Action Command Operations Panel */}
        <section className="lg:col-span-5 min-w-0 bg-white border border-slate-200 rounded-lg p-6 flex flex-col">
          <div className="border-b border-slate-100 pb-3 mb-3 flex items-center justify-between">
            <div>
              <h2 className="text-base font-semibold text-slate-900">Dispatch Operations</h2>
              <p className="text-xs text-slate-500 mt-0.5">
                All dispatch commands synced across every sheet
              </p>
            </div>
            <Archive className="w-4 h-4 text-slate-400" />
          </div>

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
                  className={`w-full py-2.5 px-2.5 -mx-2.5 rounded-md flex items-center justify-between gap-3 text-left transition-colors ${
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
                      <div className="text-sm font-medium leading-tight truncate">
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
        </section>
      </div>

      {showOrderDatePopup && availableOrderDates.length > 0 && (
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
                  Select Order Date(s) — Multiple Dates Found
                </h2>
                <p className="text-xs text-slate-500 mt-0.5 truncate">
                  {posCode.trim() ? `POS: ${posCode.trim()} · ` : ''}
                  {typedTokens.length > 0 ? `Tokens: ${typedTokens.join(', ')} · ` : ''}
                  {availableOrderDates.length} dates available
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
            </div>

            <div className="p-4 space-y-2.5 overflow-y-auto flex-1">
              {availableOrderDates.map((dt) => {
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
              })}
            </div>

            <div className="px-5 py-3 border-t border-slate-200 bg-slate-50 flex flex-wrap items-center justify-between gap-2">
              <span className="text-[11px] text-slate-500">
                {popupDraftDates.length === 0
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
                    onChangeSelectedOrderDates(popupDraftDates);
                    setShowOrderDatePopup(false);
                    requestAnimationFrame(() => {
                      partiesInputRef.current?.focus();
                    });
                  }}
                  className="px-4 py-1.5 text-xs font-semibold text-white bg-indigo-700 hover:bg-indigo-800 rounded-md"
                >
                  {popupDraftDates.length === 0
                    ? 'Apply (All Dates)'
                    : `Apply ${popupDraftDates.length} Selected Date(s)`}
                </button>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* Easy 1 & 2: Fast Multi-Truck Bulk Entry Modal */}
      {showMultiTruckModal && onBatchMultiTruckGenerate && (
        <div
          className="fixed inset-0 z-50 bg-slate-950/55 flex items-center justify-center p-4"
          onClick={() => setShowMultiTruckModal(false)}
        >
          <div
            className="bg-white border border-slate-200 rounded-lg shadow-2xl w-full max-w-2xl overflow-hidden flex flex-col max-h-[88vh]"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="px-5 py-3.5 border-b border-slate-200 bg-slate-50 flex items-center justify-between gap-3">
              <div>
                <h3 className="text-sm font-bold text-slate-900 flex items-center gap-2">
                  <Layers className="w-4 h-4 text-indigo-700" />
                  Fast Multi-Truck Hard-Copy Entry Pad
                </h3>
                <p className="text-[11px] text-slate-500 mt-0.5">
                  Har line par 1 gaadi likhein — Format: <code className="font-mono-num">GaadiNo : DR1 DR2 | Rate Unit</code> ya <code className="font-mono-num">HOLD : DR3 DR4</code>
                </p>
              </div>
              <button
                type="button"
                onClick={() => setShowMultiTruckModal(false)}
                className="p-1 text-slate-500 hover:text-slate-900 rounded"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="p-4 space-y-3 overflow-y-auto flex-1">
              <textarea
                rows={7}
                value={multiTruckRawText}
                onChange={(e) => setMultiTruckRawText(e.target.value)}
                placeholder={`UP70AB1234 : 81 14 205 | 600 MT\nHR38X9912 : DR105 DR108 | 30 Bag\nHOLD : DR210 DR212`}
                className="w-full px-3 py-2.5 text-xs font-mono-num border border-slate-300 rounded-md bg-amber-50/30 text-slate-900 focus:outline-none focus:ring-2 focus:ring-indigo-600"
              />

              {parsedMultiTruckLines.length > 0 && (
                <div className="border border-slate-200 rounded-md overflow-hidden">
                  <div className="px-3 py-1.5 bg-slate-100 text-[11px] font-semibold text-slate-700 flex items-center justify-between">
                    <span>
                      Preview ({parsedMultiTruckLines.filter((l) => !l.error).length}/
                      {parsedMultiTruckLines.length} ready)
                    </span>
                    <span className="text-slate-500">
                      HOLD lines automatic PLAN-HOLD banengi
                    </span>
                  </div>
                  <div className="divide-y divide-slate-100 max-h-44 overflow-y-auto text-[11px] font-mono-num">
                    {parsedMultiTruckLines.map((ln) => {
                      const expandedParties = shortNameAliases
                        ? expandAliasTokensInInput(ln.partiesText, shortNameAliases)
                        : ln.partiesText;
                      const didExpand =
                        Boolean(expandedParties) && expandedParties !== ln.partiesText;
                      return (
                        <div
                          key={`${ln.lineNo}_${ln.rawLine}`}
                          className={`px-3 py-1.5 flex items-center justify-between gap-2 ${
                            ln.error ? 'bg-red-50 text-red-900' : 'bg-white text-slate-800'
                          }`}
                        >
                          <div className="truncate">
                            <div>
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
                            {didExpand && (
                              <div className="text-[10px] text-violet-700 truncate">
                                Alias → {expandedParties}
                              </div>
                            )}
                          </div>
                          <span
                            className={`shrink-0 ${
                              ln.error ? 'text-red-700 font-semibold' : 'text-emerald-700'
                            }`}
                          >
                            {ln.error || 'Ready'}
                          </span>
                        </div>
                      );
                    })}
                  </div>
                </div>
              )}

              {multiTruckResultNote && (
                <div className="p-2.5 rounded border border-emerald-300 bg-emerald-50 text-xs text-emerald-950 font-medium">
                  {multiTruckResultNote}
                </div>
              )}
            </div>

            <div className="px-5 py-3 border-t border-slate-200 bg-slate-50 flex items-center justify-between gap-2">
              <button
                type="button"
                onClick={() => {
                  setMultiTruckRawText('');
                  setMultiTruckResultNote(null);
                }}
                className="px-3 py-1.5 text-xs font-medium text-slate-600 hover:text-slate-900 border border-slate-300 bg-white rounded-md"
              >
                Clear Text
              </button>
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
                  disabled={parsedMultiTruckLines.filter((l) => !l.error).length === 0}
                  onClick={() => {
                    const valid = parsedMultiTruckLines.filter((l) => !l.error);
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
                      }
                    } else {
                      setMultiTruckResultNote(
                        `Koi demand generate nahi ho saki — check DR/AG codes (${res.failedTokens.join(', ')}).`
                      );
                    }
                  }}
                  className="px-4 py-1.5 text-xs font-semibold text-white bg-indigo-700 hover:bg-indigo-800 disabled:opacity-40 rounded-md"
                >
                  Generate All ({parsedMultiTruckLines.filter((l) => !l.error).length}) Demands
                </button>
              </div>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
