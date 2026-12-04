import React, { useDeferredValue, useMemo, useState } from 'react';
import {
  AlertTriangle,
  Archive,
  CheckCircle2,
  ClipboardList,
  Code2,
  DatabaseBackup,
  FilePlus2,
  FileSpreadsheet,
  FolderSearch,
  ListPlus,
  MessageSquare,
  MinusCircle,
  Package,
  Play,
  RefreshCw,
  RotateCcw,
  Route as RouteIcon,
  Save,
  Scale,
  Search,
  Trash2,
  Truck,
  Upload,
} from 'lucide-react';
import { TruckCostOptimizerCard } from './TruckCostOptimizerCard';
import {
  AdjacentRoutePair,
  AgencyRule,
  ArchiveRecord,
  CleanedOrderRow,
  DemandMatrixData,
  FgDeductionMode,
  FgProductionReceipt,
  FgStockItem,
  MillPipelineBatch,
  QuickPlanMode,
  SkuSubstituteRule,
  VehicleDirectoryEntry,
} from '../types/demand';
import {
  buildOrderPlanKey,
  buildPlannedQtyMap,
  computeOrderAgeDays,
  extractAgency,
  previewQuickInputDemand,
  routeMatches,
  tokenizeInSequence,
} from '../utils/demandEngine';
import {
  buildLiveFgBalanceRows,
  detectSameDayDoubleLoads,
  enrichVariantShortagesWithPipeline,
  findSmallBagMergers,
  findStockSubstitutes,
  suggestUnderLoadTopupParties,
} from '../utils/opsEngine';

interface QuickInputViewProps {
  vehicleNo: string;
  rawParties: string;
  routeFilter: string;
  planMode: QuickPlanMode;
  posCode: string;
  lastUnmatchedTokens: string[];
  onChangeVehicleNo: (val: string) => void;
  onChangeRawParties: (val: string) => void;
  onChangeRouteFilter: (val: string) => void;
  onChangePlanMode: (mode: QuickPlanMode) => void;
  onChangePosCode: (val: string) => void;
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
  isDemoData: boolean;
  onRemoveDemoData: () => void;
}

export const QuickInputView: React.FC<QuickInputViewProps> = ({
  vehicleNo,
  rawParties,
  routeFilter,
  planMode,
  posCode,
  lastUnmatchedTokens,
  onChangeVehicleNo,
  onChangeRawParties,
  onChangeRouteFilter,
  onChangePlanMode,
  onChangePosCode,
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
  isDemoData,
  onRemoveDemoData,
}) => {
  const [partyPickerSearch, setPartyPickerSearch] = useState('');
  const [sortByOldest, setSortByOldest] = useState(false);
  const [showAllVariantsPreview, setShowAllVariantsPreview] = useState(false);
  const [quickCapMt, setQuickCapMt] = useState<number>(16);
  const [quickMaxBags, setQuickMaxBags] = useState<number>(0);
  const deferredRawParties = useDeferredValue(rawParties);
  const deferredPartySearch = useDeferredValue(partyPickerSearch);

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
        partyName: string;
        route: string;
        availQty: number;
        soCount: Set<string>;
        oldestAgeDays: number | null;
      }
    >();

    for (const row of cleanedData) {
      if (row.openQuantity <= 0) continue;
      if (!routeMatches(row.route, routeFilter)) continue;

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

      const ag = extractAgency(row.agency, row.partyName);
      const token = ag || pos || dr;
      const key = `${token}||${dr}||${pos}`;
      const rowAge = computeOrderAgeDays(row.orderDate);
      const existing = agencySummary.get(key);
      if (!existing) {
        agencySummary.set(key, {
          token,
          agNo: ag,
          drCode: dr,
          posCode: pos,
          partyName: row.partyName,
          route: row.route,
          availQty: avail,
          soCount: new Set(so ? [so] : []),
          oldestAgeDays: rowAge,
        });
      } else {
        existing.availQty += avail;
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
  }, [cleanedData, archive, routeFilter, agencyRules, sortByOldest]);

  const typedTokens = useMemo(() => tokenizeInSequence(rawParties), [rawParties]);
  const typedSet = useMemo(
    () => new Set(typedTokens.map((t) => t.toUpperCase())),
    [typedTokens]
  );

  const livePreview = useMemo(() => {
    const base = previewQuickInputDemand({
      rawParties: deferredRawParties,
      routeFilter,
      cleanedData,
      archive,
      fgStock,
      fgDeductionMode,
      fgBaselineAt,
      posCodeInput: posCode,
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
    deferredRawParties,
    routeFilter,
    cleanedData,
    archive,
    fgStock,
    openingFgStock,
    productionReceipts,
    millPipeline,
    fgDeductionMode,
    fgBaselineAt,
    posCode,
    defaultBagWeightKg,
  ]);

  const queuedDrCodes = useMemo(() => {
    const drs: string[] = [];
    for (const ag of unplannedAgencies) {
      if (
        typedSet.has(ag.token.toUpperCase()) ||
        typedSet.has(ag.drCode.toUpperCase()) ||
        (ag.posCode && typedSet.has(ag.posCode.toUpperCase()))
      ) {
        if (ag.drCode) drs.push(ag.drCode);
      }
    }
    return drs;
  }, [unplannedAgencies, typedSet]);

  const holdHits = useMemo(
    () =>
      queuedDrCodes
        .map((dr) => agencyRules[dr.toUpperCase()])
        .filter((r): r is AgencyRule => Boolean(r && r.status === 'HOLD')),
    [queuedDrCodes, agencyRules]
  );

  const sameDayDoubleHits = useMemo(
    () => detectSameDayDoubleLoads({ drCodesInDraft: queuedDrCodes, archive }),
    [queuedDrCodes, archive]
  );

  const smallBagMergers = useMemo(() => {
    if (!routeFilter && typedTokens.length === 0) return [];
    return findSmallBagMergers({
      routeFilter,
      alreadyTypedTokens: typedSet,
      cleanedData,
      archive,
      maxBagsThreshold: 20,
    }).slice(0, 5);
  }, [routeFilter, typedTokens.length, typedSet, cleanedData, archive]);

  const underLoadTopups = useMemo(() => {
    if (quickCapMt <= 0 || livePreview.totalMt <= 0) return [];
    return suggestUnderLoadTopupParties({
      cleanedData,
      archive,
      excludedDrTokens: [
        ...typedTokens,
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
    typedTokens,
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

  const matchedVehicleEntry = useMemo(
    () =>
      vehicleDirectory.find(
        (v) => v.vehicleNo.toUpperCase() === vehicleNo.trim().toUpperCase()
      ) || null,
    [vehicleDirectory, vehicleNo]
  );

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

  const visibleUnplannedAgencies = useMemo(() => {
    const q = deferredPartySearch.trim().toLowerCase();
    if (!q) return unplannedAgencies;
    return unplannedAgencies.filter(
      (ag) =>
        ag.token.toLowerCase().includes(q) ||
        ag.agNo.toLowerCase().includes(q) ||
        ag.drCode.toLowerCase().includes(q) ||
        ag.posCode.toLowerCase().includes(q) ||
        ag.partyName.toLowerCase().includes(q) ||
        ag.route.toLowerCase().includes(q)
    );
  }, [unplannedAgencies, deferredPartySearch]);

  const remainingToQueue = useMemo(() => {
    const tokens: string[] = [];
    const seen = new Set<string>(typedSet);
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
  }, [visibleUnplannedAgencies, typedSet]);

  const handleQueueAllUnplanned = () => {
    if (remainingToQueue.length === 0) return;
    const trimmed = rawParties.trim();
    const joined = remainingToQueue.join(' ');
    onChangeRawParties(trimmed ? `${trimmed} ${joined}` : joined);
  };

  const commandActions = [
    {
      num: '2',
      label: 'Save Edited Demand',
      desc: hasUnsavedEdits
        ? 'Unsaved edits ready in Demand View'
        : 'Persist Demand View changes into Archive',
      icon: Save,
      onClick: onSaveEditedDemand,
      highlight: hasUnsavedEdits,
      disabled: !currentMatrix || currentMatrix.isMultiDemand,
    },
    {
      num: '3',
      label: 'Preview Saved Demand',
      desc: 'Search by Colour Code, Gaadi No, ID or ALL',
      icon: FolderSearch,
      onClick: onOpenPreviewModal,
      disabled: archive.length === 0,
    },
    {
      num: '4',
      label: 'SAP Punch List',
      desc: 'Generate row-wise OBD_Punch_Sheet',
      icon: ClipboardList,
      onClick: onExportSapPunch,
      disabled: !currentMatrix,
    },
    {
      num: '5',
      label: 'Backup Archive',
      desc: 'Save snapshot & download .xlsx backup',
      icon: DatabaseBackup,
      onClick: onOpenBackupModal,
    },
    {
      num: '6',
      label: 'Deduct Archived Qty',
      desc: 'Subtract planned qty from Cleaned Data',
      icon: MinusCircle,
      onClick: onDeductArchived,
      disabled: archive.length === 0 || cleanedData.length === 0,
    },
    {
      num: '7',
      label: 'Delete Demand & Sync',
      desc: 'Remove wrong Demand ID & rebuild sheets',
      icon: Trash2,
      onClick: onOpenDeleteModal,
      disabled: archive.length === 0,
    },
    {
      num: '8',
      label: 'Daily Summary & Clear',
      desc: 'Vehicle-wise totals & optional input reset',
      icon: Truck,
      onClick: onOpenDailySummary,
      disabled: archive.length === 0,
    },
    {
      num: '9',
      label: 'Mark SAP OBD / Punched',
      desc: 'Record OBD / Billing No for a Demand ID',
      icon: CheckCircle2,
      onClick: onOpenMarkObdModal,
      disabled: archive.length === 0,
    },
    {
      num: '10',
      label: 'Remaining Balance',
      desc: 'Compare SAP Open Qty vs Planned Qty',
      icon: Scale,
      onClick: onOpenRemainingBalance,
      disabled: cleanedData.length === 0,
    },
    {
      num: '11',
      label: 'Import Pending File',
      desc: 'Load new .xlsx / .xls / .csv order export',
      icon: Upload,
      onClick: onTriggerImportFile,
    },
    {
      num: '12',
      label: 'Apply All & Sync Everything',
      desc: 'Normalize IDs, unique Colour Codes & views',
      icon: RefreshCw,
      onClick: onApplyAllAndSync,
    },
    {
      num: '19',
      label: 'Manual / POS / Open Market Entry',
      desc: 'Add missing agency, POS or open market lines manually',
      icon: FilePlus2,
      onClick: () => onOpenManualDemand(),
    },
    ...(onOpenRoutePlanner
      ? [
          {
            num: '20',
            label: 'Route-Wise Plan & FG Stock',
            desc: 'Separate sheet per route based on Current FG Stock',
            icon: RouteIcon,
            onClick: onOpenRoutePlanner,
          },
        ]
      : []),
    {
      num: '21',
      label: 'Manual Demand Excel (FG500014)',
      desc: 'Upload Route Excel (no DR/Party safe + FG500014 auto-map)',
      icon: FileSpreadsheet,
      onClick: onOpenManualExcelUpload,
    },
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
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-red-800 bg-white border border-red-300 hover:bg-red-50 rounded-md transition-colors whitespace-nowrap"
            >
              <Trash2 className="w-3.5 h-3.5" />
              Remove Demo Data
            </button>
            <button
              type="button"
              onClick={onTriggerImportFile}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md transition-colors whitespace-nowrap"
            >
              <Upload className="w-3.5 h-3.5" />
              Import Your File
            </button>
          </div>
        </div>
      )}

      {/* Unboxed Quantitative Strip */}
      <div className="grid grid-cols-2 lg:grid-cols-4 border border-slate-200 bg-white rounded-lg divide-y lg:divide-y-0 lg:divide-x divide-slate-200">
        <div className="p-4">
          <div className="text-xs font-medium text-slate-500">SAP Open Qty (Pending)</div>
          <div className="mt-1 flex items-baseline gap-2">
            <span className="text-2xl font-semibold text-slate-900 font-mono-num">
              {metrics.totalSapOpen.toLocaleString()}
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
              {metrics.totalUnplannedAvail.toLocaleString()}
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
              {metrics.totalArchivedQty.toLocaleString()}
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
              {metrics.uniqueVehicles}
            </span>
            <span className="text-xs text-slate-500">active gaadis</span>
          </div>
        </div>
      </div>

      {/* Main 2-Column Workspace */}
      <div className="grid grid-cols-1 lg:grid-cols-12 gap-6 items-stretch">
        {/* Left: Quick Input Sheet Form */}
        <section className="lg:col-span-7 bg-white border border-slate-200 rounded-lg p-6 flex flex-col justify-between">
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
              <div className="flex items-center gap-2 shrink-0">
                {onOpenWhatsAppParser && (
                  <button
                    type="button"
                    onClick={onOpenWhatsAppParser}
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-emerald-800 bg-emerald-50 border border-emerald-300 hover:bg-emerald-100 rounded-md transition-colors whitespace-nowrap"
                  >
                    <MessageSquare className="w-3.5 h-3.5" />
                    Paste WhatsApp Msg
                  </button>
                )}
                <button
                  type="button"
                  onClick={onClearQuickInput}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-600 hover:text-slate-900 border border-slate-200 rounded-md hover:bg-slate-50 transition-colors whitespace-nowrap"
                >
                  <RotateCcw className="w-3.5 h-3.5" />
                  Clear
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

              {livePreview.totalMt > 0 && (
                <TruckCostOptimizerCard
                  totalMt={livePreview.totalMt}
                  totalBags={livePreview.totalQty}
                  vehicleDirectory={vehicleDirectory}
                  compact
                />
              )}

              {holdHits.length > 0 && (
                <div className="p-2 rounded bg-red-100 border border-red-300 text-[11px] text-red-900 font-medium">
                  <strong>HOLD PARTY ALERT:</strong>{' '}
                  {holdHits.map((h) => `${h.drCode} (${h.note})`).join(' · ')}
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

            <div className="grid grid-cols-1 sm:grid-cols-3 gap-4">
              <div>
                <label
                  htmlFor="gaadi-number"
                  className="block text-sm font-medium text-slate-700 mb-1.5"
                >
                  Gaadi Number
                </label>
                <input
                  id="gaadi-number"
                  list="qi-vehicle-directory"
                  type="text"
                  value={vehicleNo}
                  onChange={(e) => {
                    const nextVal = e.target.value.toUpperCase();
                    onChangeVehicleNo(nextVal);
                    const hit = vehicleDirectory.find(
                      (v) => v.vehicleNo.toUpperCase() === nextVal.trim()
                    );
                    if (hit) {
                      if (hit.defaultCapacityMt > 0) setQuickCapMt(hit.defaultCapacityMt);
                      if (hit.maxBags > 0) setQuickMaxBags(hit.maxBags);
                    }
                  }}
                  placeholder="e.g. HR38X1446 or 1446"
                  className="w-full px-3.5 py-2.5 text-sm font-mono-num uppercase bg-amber-50/40 border border-slate-300 rounded-md text-slate-900 placeholder:text-slate-400 focus:outline-none focus:ring-2 focus:ring-blue-600 focus:border-blue-600"
                />
                {matchedVehicleEntry && (
                  <div className="text-[10px] text-emerald-700 mt-1 font-medium">
                    {matchedVehicleEntry.transporterName || 'Saved Truck'} · {matchedVehicleEntry.driverName}{' '}
                    ({matchedVehicleEntry.defaultCapacityMt}T)
                  </div>
                )}
                <datalist id="qi-vehicle-directory">
                  {vehicleDirectory.map((v) => (
                    <option key={v.id} value={v.vehicleNo}>
                      {v.transporterName} ({v.defaultCapacityMt} MT)
                    </option>
                  ))}
                </datalist>
              </div>

              <div>
                <label
                  htmlFor="route-filter"
                  className="block text-sm font-medium text-slate-700 mb-1.5"
                >
                  Route (Optional)
                </label>
                <div className="flex gap-2">
                  <input
                    id="route-filter"
                    type="text"
                    value={routeFilter}
                    onChange={(e) => onChangeRouteFilter(e.target.value)}
                    placeholder="All routes (or R-1, 1)"
                    className="w-full px-3.5 py-2.5 text-sm font-mono-num bg-amber-50/40 border border-slate-300 rounded-md text-slate-900 placeholder:text-slate-400 focus:outline-none focus:ring-2 focus:ring-blue-600 focus:border-blue-600"
                  />
                  {routesAvailable.length > 0 && (
                    <select
                      aria-label="Pick route"
                      value={routesAvailable.includes(routeFilter) ? routeFilter : ''}
                      onChange={(e) => onChangeRouteFilter(e.target.value)}
                      className="px-2.5 py-2.5 text-sm border border-slate-300 rounded-md bg-white text-slate-700 focus:outline-none focus:ring-2 focus:ring-blue-600"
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

              <div>
                <label
                  htmlFor="pos-code-input"
                  className="block text-sm font-medium text-slate-700 mb-1.5"
                >
                  POS Code (POS / Market)
                </label>
                <input
                  id="pos-code-input"
                  type="text"
                  value={posCode}
                  onChange={(e) => onChangePosCode(e.target.value.toUpperCase())}
                  placeholder="Optional e.g. POS-101"
                  className={`w-full px-3.5 py-2.5 text-sm font-mono-num uppercase border rounded-md text-slate-900 placeholder:text-slate-400 focus:outline-none focus:ring-2 focus:ring-blue-600 focus:border-blue-600 ${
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
              <div className="flex items-center justify-between mb-1.5">
                <label
                  htmlFor="parties-sequence"
                  className="block text-sm font-medium text-slate-700"
                >
                  Parties (Exact Typed Order)
                </label>
                <span className="text-xs text-slate-500 font-mono-num">
                  {typedTokens.length} {typedTokens.length === 1 ? 'token' : 'tokens'} queued
                </span>
              </div>
              <textarea
                id="parties-sequence"
                rows={3}
                value={rawParties}
                onChange={(e) => onChangeRawParties(e.target.value)}
                placeholder="Type Agency No, DR Code, POS Code, or Sales Order separated by space, comma, or newline (e.g. 81 14 205)"
                className="w-full px-3.5 py-2.5 text-sm font-mono-num bg-amber-50/40 border border-slate-300 rounded-md text-slate-900 placeholder:text-slate-400 focus:outline-none focus:ring-2 focus:ring-blue-600 focus:border-blue-600"
              />
              <p className="text-xs text-slate-500 mt-1.5">
                Exact matching active: typing <span className="font-mono-num text-slate-700">81</span>{' '}
                matches only Agency 81 (never 815 or 181). Import file ka <strong>Column AA (DR / POS)</strong> bhi auto-match hota hai — <span className="font-mono-num text-slate-700">POS1717</span> yahan ya POS Code box mein daal sakte hain.
              </p>

              {lastUnmatchedTokens.length > 0 && (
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
                  {remainingToQueue.length > 0 && (
                    <button
                      type="button"
                      onClick={handleQueueAllUnplanned}
                      className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold text-blue-700 bg-blue-50 hover:bg-blue-100 border border-blue-200 rounded transition-colors whitespace-nowrap"
                    >
                      <ListPlus className="w-3.5 h-3.5" />
                      {partyPickerSearch.trim()
                        ? `Queue Filtered (${remainingToQueue.length})`
                        : `Queue All (${remainingToQueue.length})`}
                    </button>
                  )}
                  <span className="text-xs text-slate-400 font-mono-num">
                    {visibleUnplannedAgencies.length}
                    {partyPickerSearch.trim() ? `/${unplannedAgencies.length}` : ''} available
                  </span>
                </div>
              </div>

              {visibleUnplannedAgencies.length === 0 ? (
                <div className="text-xs text-slate-500 py-3 border border-dashed border-slate-200 rounded-md text-center">
                  {unplannedAgencies.length === 0
                    ? 'No unplanned pending orders left for this route filter. Import a new pending file or clear the route filter.'
                    : `No unplanned party matched "${partyPickerSearch}".`}
                </div>
              ) : (
                <div className="max-h-48 overflow-y-auto border border-slate-200 rounded-md divide-y divide-slate-100">
                  {visibleUnplannedAgencies.map((ag) => {
                    const isQueued =
                      typedSet.has(ag.token.toUpperCase()) ||
                      typedSet.has(ag.drCode.toUpperCase()) ||
                      (ag.posCode ? typedSet.has(ag.posCode.toUpperCase()) : false);
                    const rule = agencyRules[ag.drCode.toUpperCase()];
                    return (
                      <button
                        key={`${ag.token}_${ag.drCode}_${ag.posCode}`}
                        type="button"
                        onClick={() => handleAppendToken(ag.token)}
                        className={`w-full px-3 py-2 text-left flex items-center justify-between gap-3 text-xs transition-colors ${
                          rule?.status === 'HOLD'
                            ? 'bg-red-50/80 text-red-900'
                            : isQueued
                            ? 'bg-blue-50/70 text-blue-900'
                            : rule?.status === 'PRIORITY'
                            ? 'bg-emerald-50/60 text-emerald-950'
                            : 'hover:bg-slate-50 text-slate-700'
                        }`}
                      >
                        <div className="min-w-0 flex items-center gap-2.5">
                          {rule?.status === 'HOLD' && (
                            <span className="px-1.5 py-0.5 rounded text-[10px] font-bold bg-red-600 text-white shrink-0">
                              HOLD
                            </span>
                          )}
                          {rule?.status === 'PRIORITY' && (
                            <span className="px-1.5 py-0.5 rounded text-[10px] font-bold bg-emerald-600 text-white shrink-0">
                              VIP
                            </span>
                          )}
                          <span className="font-mono-num font-semibold text-slate-900 shrink-0 min-w-[3.25rem]">
                            {ag.agNo ? `AG ${ag.agNo}` : ag.posCode || ag.drCode}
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
                className="inline-flex items-center justify-center gap-2 px-5 py-2.5 text-sm font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md transition-colors whitespace-nowrap shrink-0 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-offset-2 focus-visible:ring-blue-600"
              >
                <Play className="w-4 h-4" />
                1. Generate Demand
              </button>

              <button
                type="button"
                onClick={() => onOpenManualDemand()}
                className="inline-flex items-center justify-center gap-1.5 px-3.5 py-2.5 text-xs font-semibold text-indigo-800 bg-indigo-50 border border-indigo-300 hover:bg-indigo-100 rounded-md transition-colors whitespace-nowrap shrink-0"
              >
                <FilePlus2 className="w-4 h-4 text-indigo-700" />
                Manual / Missing Order Entry
              </button>

              <button
                type="button"
                onClick={onOpenManualExcelUpload}
                className="inline-flex items-center justify-center gap-1.5 px-3.5 py-2.5 text-xs font-semibold text-teal-800 bg-teal-50 border border-teal-300 hover:bg-teal-100 rounded-md transition-colors whitespace-nowrap shrink-0"
              >
                <FileSpreadsheet className="w-4 h-4 text-teal-700" />
                Upload Manual Excel (FG500014)
              </button>
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <button
                type="button"
                onClick={onOpenExcelMacroModal}
                className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold text-teal-800 bg-teal-50 border border-teal-300 hover:bg-teal-100 rounded-md transition-colors whitespace-nowrap shrink-0"
              >
                <Code2 className="w-4 h-4 text-teal-700" />
                Excel + VBA Macro Kit
              </button>
              <button
                type="button"
                onClick={onExportWorkbook}
                className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md transition-colors whitespace-nowrap shrink-0"
              >
                <FileSpreadsheet className="w-4 h-4 text-emerald-700" />
                Export .xlsx
              </button>
            </div>
          </div>
        </section>

        {/* Right: 13-Action Command Operations Panel */}
        <section className="lg:col-span-5 bg-white border border-slate-200 rounded-lg p-6 flex flex-col">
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
                </button>
              );
            })}
          </div>
        </section>
      </div>
    </div>
  );
};
