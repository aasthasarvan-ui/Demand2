import React, { useDeferredValue, useEffect, useMemo, useRef, useState } from 'react';
import {
  Activity,
  AlertTriangle,
  ArrowRightLeft,
  CheckCircle2,
  ClipboardCheck,
  Copy,
  Factory,
  FileSpreadsheet,
  Layers,
  MessageSquare,
  Package,
  PackageCheck,
  Plus,
  Route as RouteIcon,
  ShieldAlert,
  Sparkles,
  Trash2,
  Truck,
  Upload,
} from 'lucide-react';
import {
  AgencyRuleStatus,
  ArchiveRecord,
  CleanedOrderRow,
  DemandLogisticsMeta,
  DemandMatrixData,
  FgDeductionMode,
  FgDiffSummary,
  FgProductionReceipt,
  FgStockItem,
  MillPipelineBatch,
  MultiTruckPackPlan,
  PendingDiffSummary,
  QuickPlanMode,
  VehicleDirectoryEntry,
  WorkspaceOpsConfig,
} from '../types/demand';
import { copyTextToClipboard } from '../utils/clipboard';
import {
  formatDisplayDateTime,
  getDemandMetaEntry,
  getUniqueCatalogProducts,
  normalizeSkuKey,
} from '../utils/demandEngine';
import {
  buildEffectiveFgStock,
  buildLiveFgBalanceRows,
  buildMillProductionPriorityList,
  buildShiftHandoverText,
  computeAdjacentRouteSuggestions,
  computeDealerAnomalyAndSilentRadar,
  computeRouteStarvationList,
  findStockSubstitutes,
  packRouteIntoBalancedTrucks,
  parseWhatsAppOrderMessage,
  todayDateIso,
} from '../utils/opsEngine';
import { getSpreadsheetFileAccept } from '../utils/watchFolderSync';

export type OpsHubSubTab =
  | 'fg_pipeline'
  | 'smart_dispatch'
  | 'radars_diff'
  | 'masters'
  | 'shift_eod';

interface FgPipelineAndOpsHubProps {
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  openingFgStock: FgStockItem[];
  currentMatrix?: DemandMatrixData | null;
  fgDeductionMode: FgDeductionMode;
  onChangeFgDeductionMode?: (mode: FgDeductionMode) => void;
  onSyncFgBaselineNow?: () => void;
  defaultBagWeightKg: number;
  demandMeta: Record<string, DemandLogisticsMeta>;
  opsConfig: WorkspaceOpsConfig;
  vehicleDirectory?: VehicleDirectoryEntry[];
  pendingDiff: PendingDiffSummary | null;
  fgDiff?: FgDiffSummary | null;
  initialSubTab?: OpsHubSubTab;
  onUpdateOpsConfig: (updater: (prev: WorkspaceOpsConfig) => WorkspaceOpsConfig) => void;
  onImportOpeningFgFile: (file: File) => void;
  onOpenCurrentDemand?: () => void;
  onToast?: (
    tone: 'success' | 'info' | 'warning' | 'error',
    title: string,
    message: string
  ) => void;
  onLoadQuickInputWithDraft: (params: {
    tokensText: string;
    vehicleNo?: string;
    routeFilter?: string;
    planMode?: QuickPlanMode;
    posCode?: string;
  }) => void;
  onCreateMultiplePackTrucks: (plans: MultiTruckPackPlan[], vehicleNames: Record<number, string>) => void;
  onOpenRouteForPlanner: (route: string) => void;
  onOpenEodWizard: () => void;
  onOpenBulkObdModal: () => void;
  onOpenSapBillingReconciler?: () => void;
}

export const FgPipelineAndOpsHub: React.FC<FgPipelineAndOpsHubProps> = React.memo(({
  cleanedData,
  archive,
  openingFgStock,
  currentMatrix = null,
  fgDeductionMode,
  onChangeFgDeductionMode,
  onSyncFgBaselineNow,
  defaultBagWeightKg,
  demandMeta,
  opsConfig,
  vehicleDirectory = [],
  pendingDiff,
  fgDiff = null,
  initialSubTab = 'fg_pipeline',
  onUpdateOpsConfig,
  onImportOpeningFgFile,
  onOpenCurrentDemand,
  onToast,
  onLoadQuickInputWithDraft,
  onCreateMultiplePackTrucks,
  onOpenRouteForPlanner,
  onOpenEodWizard,
  onOpenBulkObdModal,
  onOpenSapBillingReconciler,
}) => {
  const [subTab, setSubTab] = useState<OpsHubSubTab>(initialSubTab);
  const fgUploadRef = useRef<HTMLInputElement | null>(null);

  useEffect(() => {
    setSubTab(initialSubTab);
  }, [initialSubTab]);

  // Daytime Production & Pipeline forms
  const [fgSearch, setFgSearch] = useState('');
  const [showCurrentDemandOnly, setShowCurrentDemandOnly] = useState(false);
  const [showMillPriority, setShowMillPriority] = useState(true);
  const deferredFgSearch = useDeferredValue(fgSearch);
  const [prodSku, setProdSku] = useState('');
  const [prodQty, setProdQty] = useState('');
  const [prodLine, setProdLine] = useState('Mill-1');
  const [prodBatch, setProdBatch] = useState('');

  const [pipeSku, setPipeSku] = useState('');
  const [pipeQty, setPipeQty] = useState('');
  const [pipeEta, setPipeEta] = useState('14:30');
  const [pipeLine, setPipeLine] = useState('Mill-1');
  const [pipeBatch, setPipeBatch] = useState('');

  // WhatsApp parser state
  const [waRawText, setWaRawText] = useState('');

  // Multi-Truck Auto-Packer state
  const [packRoute, setPackRoute] = useState('ALL');
  const [packCapacitiesText, setPackCapacitiesText] = useState('16, 16');
  const [packVehicleOverrides, setPackVehicleOverrides] = useState<Record<number, string>>({});

  // Master form states
  const [agDr, setAgDr] = useState('');
  const [agStatus, setAgStatus] = useState<AgencyRuleStatus>('HOLD');
  const [agNote, setAgNote] = useState('');

  const [vehNo, setVehNo] = useState('');
  const [vehTpt, setVehTpt] = useState('');
  const [vehDriver, setVehDriver] = useState('');
  const [vehMobile, setVehMobile] = useState('');
  const [vehCap, setVehCap] = useState('16');
  const [vehMaxBags, setVehMaxBags] = useState('340');
  const [vehFreight, setVehFreight] = useState('');
  const [vehFreightMode, setVehFreightMode] = useState<'FIXED' | 'PER_MT' | 'PER_BAG'>('FIXED');

  const [subSrcSku, setSubSrcSku] = useState('');
  const [subAltSku, setSubAltSku] = useState('');
  const [subNote, setSubNote] = useState('');

  const [slocSku, setSlocSku] = useState('');
  const [slocCode, setSlocCode] = useState('FG02');

  const [pairA, setPairA] = useState('');
  const [pairB, setPairB] = useState('');

  const catalogProducts = useMemo(
    () => getUniqueCatalogProducts(cleanedData, archive),
    [cleanedData, archive]
  );

  const effectiveFgStock = useMemo(
    () => buildEffectiveFgStock(openingFgStock, opsConfig.productionReceipts),
    [openingFgStock, opsConfig.productionReceipts]
  );

  const liveFgBalances = useMemo(
    () =>
      buildLiveFgBalanceRows({
        cleanedData,
        archive,
        openingFgStock,
        productionReceipts: opsConfig.productionReceipts,
        millPipeline: opsConfig.millPipeline,
        fgDeductionMode,
        fgBaselineAt: opsConfig.fgBaselineAt,
        materialSlocs: opsConfig.materialSlocs,
        currentMatrix,
      }),
    [
      cleanedData,
      archive,
      openingFgStock,
      opsConfig.productionReceipts,
      opsConfig.millPipeline,
      opsConfig.fgBaselineAt,
      fgDeductionMode,
      opsConfig.materialSlocs,
      currentMatrix,
    ]
  );

  const currentDemandRows = useMemo(
    () => liveFgBalances.filter((r) => r.currentDemandQty > 0),
    [liveFgBalances]
  );

  const currentDemandSummary = useMemo(() => {
    const totalBags = currentDemandRows.reduce((s, r) => s + r.currentDemandQty, 0);
    const totalLivePhysicalBags = currentDemandRows.reduce((s, r) => s + r.livePhysicalStock, 0);
    const totalAvailBags = currentDemandRows.reduce((s, r) => s + r.availForCurrentDemand, 0);
    const totalReadyAfterBags = currentDemandRows.reduce((s, r) => s + r.readyAvailable, 0);
    const totalShortBags = currentDemandRows.reduce((s, r) => s + r.currentDemandShortQty, 0);
    const shortSkuCount = currentDemandRows.filter((r) => r.currentDemandShortQty > 0).length;
    return {
      totalBags,
      totalLivePhysicalBags,
      totalAvailBags,
      totalReadyAfterBags,
      totalShortBags,
      shortSkuCount,
    };
  }, [currentDemandRows]);

  const filteredBalances = useMemo(() => {
    const q = deferredFgSearch.trim().toLowerCase();
    return liveFgBalances.filter((b) => {
      if (showCurrentDemandOnly && currentDemandRows.length > 0 && b.currentDemandQty <= 0) {
        return false;
      }
      if (!q) return true;
      return (
        b.materialCode.toLowerCase().includes(q) ||
        b.productDescription.toLowerCase().includes(q) ||
        b.sloc.toLowerCase().includes(q)
      );
    });
  }, [liveFgBalances, deferredFgSearch, showCurrentDemandOnly, currentDemandRows.length]);

  const totalOpeningBags = useMemo(
    () => liveFgBalances.reduce((s, r) => s + r.openingStock, 0),
    [liveFgBalances]
  );
  const totalProducedBags = useMemo(
    () => opsConfig.productionReceipts.reduce((s, r) => s + (Number(r.producedQty) || 0), 0),
    [opsConfig.productionReceipts]
  );
  const totalCommittedBags = useMemo(
    () => liveFgBalances.reduce((s, r) => s + r.committedQty, 0),
    [liveFgBalances]
  );
  const totalLiveReadyBags = useMemo(
    () => liveFgBalances.reduce((s, r) => s + r.readyAvailable, 0),
    [liveFgBalances]
  );
  const totalPipelineBags = useMemo(
    () =>
      opsConfig.millPipeline
        .filter((b) => b.status === 'SCHEDULED' || b.status === 'MILLING')
        .reduce((s, b) => s + Math.max(0, b.expectedQty - b.receivedQty), 0),
    [opsConfig.millPipeline]
  );
  const deficitCount = useMemo(
    () => liveFgBalances.filter((r) => r.deficitNow > 0).length,
    [liveFgBalances]
  );

  const availableRoutes = useMemo(() => {
    const set = new Set<string>();
    cleanedData.forEach((r) => {
      if ((Number(r.openQuantity) || 0) > 0 && r.route.trim()) set.add(r.route.trim());
    });
    return Array.from(set).sort();
  }, [cleanedData]);

  // Smart Dispatch computations (computed lazily only when smart_dispatch or radars_diff active)
  const waParsed = useMemo(() => {
    if (subTab !== 'smart_dispatch' || !waRawText.trim()) return null;
    return parseWhatsAppOrderMessage(waRawText, cleanedData, archive, {
      vehicleDirectory: opsConfig.vehicleDirectory,
      defaultBagWeightKg,
    });
  }, [subTab, waRawText, cleanedData, archive, opsConfig.vehicleDirectory, defaultBagWeightKg]);

  const multiTruckPacks = useMemo(() => {
    if (subTab !== 'smart_dispatch') return [];
    const caps = packCapacitiesText
      .split(/[,\s/]+/)
      .map((x) => Number(x.trim()))
      .filter((n) => !Number.isNaN(n) && n > 0);
    if (caps.length === 0) return [];
    return packRouteIntoBalancedTrucks({
      cleanedData,
      archive,
      effectiveFgStock,
      routeFilter: packRoute,
      capacitiesMt: caps,
      fgDeductionMode,
      fgBaselineAt: opsConfig.fgBaselineAt,
      defaultBagWeightKg,
      agencyRules: opsConfig.agencyRules,
    });
  }, [
    subTab,
    packCapacitiesText,
    cleanedData,
    archive,
    effectiveFgStock,
    packRoute,
    fgDeductionMode,
    opsConfig.fgBaselineAt,
    defaultBagWeightKg,
    opsConfig.agencyRules,
  ]);

  const starvationRows = useMemo(() => {
    if (subTab !== 'smart_dispatch' && subTab !== 'radars_diff') return [];
    return computeRouteStarvationList({ cleanedData, archive, defaultBagWeightKg });
  }, [subTab, cleanedData, archive, defaultBagWeightKg]);

  const adjacentSuggestions = useMemo(() => {
    if (subTab !== 'smart_dispatch') return [];
    return computeAdjacentRouteSuggestions({
      starvationRows,
      pairs: opsConfig.adjacentRoutePairs,
    });
  }, [subTab, starvationRows, opsConfig.adjacentRoutePairs]);

  const dealerRadars = useMemo(() => {
    if (subTab !== 'radars_diff') return [];
    return computeDealerAnomalyAndSilentRadar({ cleanedData, archive });
  }, [subTab, cleanedData, archive]);

  const resolveSkuDesc = (code: string) => {
    const up = code.trim().toUpperCase();
    const cat = catalogProducts.find((c) => c.productCode.toUpperCase() === up);
    if (cat) return cat.productDescription;
    const fg = openingFgStock.find((f) => f.materialCode.toUpperCase() === up);
    return fg?.productDescription || up;
  };

  const handleAddDaytimeProduction = (e: React.FormEvent) => {
    e.preventDefault();
    const qty = Math.max(0, Math.round(Number(prodQty) || 0));
    const sku = prodSku.trim().toUpperCase();
    if (!sku || qty <= 0) return;
    const desc = resolveSkuDesc(sku);
    const nowIso = new Date().toISOString();
    const receipt: FgProductionReceipt = {
      id: `prod_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
      dateIso: todayDateIso(),
      createdAt: nowIso,
      materialCode: sku,
      productDescription: desc,
      producedQty: qty,
      batchRef: prodBatch.trim() || `B-${new Date().getHours()}${new Date().getMinutes()}`,
      millLine: prodLine.trim() || 'Mill-1',
      source: 'MANUAL',
    };
    onUpdateOpsConfig((prev) => ({
      ...prev,
      productionReceipts: [receipt, ...prev.productionReceipts],
      activityLog: [
        {
          id: `act_${Date.now()}`,
          timestampIso: nowIso,
          type: 'PRODUCTION_ADDED' as const,
          title: 'Daytime Mill Production Added',
          detail: `+${qty} bags of ${desc} (${sku}) [${receipt.millLine}]`,
        },
        ...prev.activityLog,
      ].slice(0, 220),
    }));
    setProdQty('');
    setProdBatch('');
  };

  const handleAddPipelineBatch = (e: React.FormEvent) => {
    e.preventDefault();
    const qty = Math.max(0, Math.round(Number(pipeQty) || 0));
    const sku = pipeSku.trim().toUpperCase();
    if (!sku || qty <= 0) return;
    const desc = resolveSkuDesc(sku);
    const nowIso = new Date().toISOString();
    const batch: MillPipelineBatch = {
      id: `pipe_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
      materialCode: sku,
      productDescription: desc,
      expectedQty: qty,
      receivedQty: 0,
      etaTime: pipeEta.trim() || 'Today',
      millLine: pipeLine.trim() || 'Mill-1',
      batchRef: pipeBatch.trim() || `PIPE-${new Date().getHours()}${new Date().getMinutes()}`,
      status: 'SCHEDULED',
      createdAt: nowIso,
    };
    onUpdateOpsConfig((prev) => ({
      ...prev,
      millPipeline: [batch, ...prev.millPipeline],
      activityLog: [
        {
          id: `act_${Date.now()}`,
          timestampIso: nowIso,
          type: 'PIPELINE_UPDATED' as const,
          title: 'Mill Pipeline Batch Scheduled',
          detail: `${qty} bags of ${desc} (${sku}) ETA ${batch.etaTime}`,
        },
        ...prev.activityLog,
      ].slice(0, 220),
    }));
    setPipeQty('');
    setPipeBatch('');
  };

  const handleReceivePipelineBatch = (batch: MillPipelineBatch) => {
    const rem = Math.max(0, batch.expectedQty - batch.receivedQty);
    if (rem <= 0) return;
    const nowIso = new Date().toISOString();
    const receipt: FgProductionReceipt = {
      id: `prod_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
      dateIso: todayDateIso(),
      createdAt: nowIso,
      materialCode: batch.materialCode,
      productDescription: batch.productDescription,
      producedQty: rem,
      batchRef: batch.batchRef,
      millLine: batch.millLine,
      source: 'PIPELINE',
      pipelineBatchId: batch.id,
    };
    onUpdateOpsConfig((prev) => ({
      ...prev,
      productionReceipts: [receipt, ...prev.productionReceipts],
      millPipeline: prev.millPipeline.map((b) =>
        b.id === batch.id ? { ...b, receivedQty: b.expectedQty, status: 'READY' } : b
      ),
      activityLog: [
        {
          id: `act_${Date.now()}`,
          timestampIso: nowIso,
          type: 'PRODUCTION_ADDED' as const,
          title: 'Pipeline Batch Moved to Live FG',
          detail: `+${rem} bags of ${batch.productDescription} (${batch.batchRef}) now ready in FG`,
        },
        ...prev.activityLog,
      ].slice(0, 220),
    }));
  };

  return (
    <div className="space-y-4">
      <input
        ref={fgUploadRef}
        type="file"
        accept={getSpreadsheetFileAccept()}
        className="hidden"
        onChange={(e) => {
          const f = e.target.files?.[0];
          if (f) onImportOpeningFgFile(f);
          e.target.value = '';
        }}
      />

      {/* Top Hub Header & Sub-tab Strip */}
      <div className="no-print bg-white border border-slate-200 rounded-lg px-4 py-3 space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div>
            <h1 className="text-base font-semibold text-slate-900 flex items-center gap-2">
              <Factory className="w-4 h-4 text-emerald-700" />
              Live FG Production, Mill Pipeline &amp; Smart Dispatch Ops
            </h1>
            <p className="text-xs text-slate-500 mt-0.5">
              Subah ka Opening FG + Din bhar ka Mill Production + Pipeline + Smart Dispatch tools
              — Pending Orders upload karne par bhi stock safe rehta hai.
            </p>
          </div>
          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={() => fgUploadRef.current?.click()}
              className="gd-ui-btn inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md"
            >
              <Upload className="w-3.5 h-3.5 text-blue-700" />
              Import / Refresh FG Stock (.xlsx)
            </button>
            <button
              type="button"
              onClick={onOpenBulkObdModal}
              className="gd-ui-btn inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-emerald-800 bg-emerald-50 border border-emerald-300 hover:bg-emerald-100 rounded-md"
            >
              <ClipboardCheck className="w-3.5 h-3.5" />
              SAP Bulk OBD Paste
            </button>
            {onOpenSapBillingReconciler && (
              <button
                type="button"
                onClick={onOpenSapBillingReconciler}
                className="gd-ui-btn inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-blue-800 bg-blue-50 border border-blue-300 hover:bg-blue-100 rounded-md"
              >
                <FileSpreadsheet className="w-3.5 h-3.5" />
                Reconcile SAP VL06O
              </button>
            )}
            <button
              type="button"
              onClick={onOpenEodWizard}
              className="gd-ui-btn inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md"
            >
              <CheckCircle2 className="w-3.5 h-3.5" />
              EOD Closing Wizard
            </button>
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-1.5 border-t border-slate-100 pt-2.5">
          {[
            { id: 'fg_pipeline' as OpsHubSubTab, label: '1. Live FG & Mill Pipeline', icon: Factory },
            { id: 'smart_dispatch' as OpsHubSubTab, label: '2. WhatsApp Parser, Multi-Truck & Clubbing', icon: Sparkles },
            { id: 'radars_diff' as OpsHubSubTab, label: '3. Pending Diff, Starvation & Anomaly Radar', icon: AlertTriangle },
            { id: 'masters' as OpsHubSubTab, label: '4. Hold/Priority, Vehicles, Substitutes & SLoc', icon: ShieldAlert },
            { id: 'shift_eod' as OpsHubSubTab, label: '5. Shift Activity Log & Handover', icon: Activity },
          ].map((tab) => {
            const Icon = tab.icon;
            const active = subTab === tab.id;
            return (
              <button
                key={tab.id}
                type="button"
                onClick={() => setSubTab(tab.id)}
                className={`gd-subtab-btn inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-md border transition-colors ${
                  active
                    ? 'bg-slate-900 text-white border-slate-900'
                    : 'bg-slate-50 text-slate-700 border-slate-200 hover:bg-slate-100'
                }`}
              >
                <Icon className="w-3.5 h-3.5" />
                {tab.label}
              </button>
            );
          })}
        </div>
      </div>

      {/* =========================================================
          SUB-TAB 1: LIVE FG STOCK + DAYTIME PRODUCTION + PIPELINE
         ========================================================= */}
      {subTab === 'fg_pipeline' && (
        <div className="space-y-4">
          {fgDiff && (
            <div className="no-print bg-emerald-50/70 border border-emerald-200 rounded-lg px-4 py-2.5 flex flex-wrap items-center justify-between gap-2 text-xs">
              <div className="flex flex-wrap items-center gap-2">
                <span className="font-bold text-emerald-950">
                  Last FG Sync Diff ({fgDiff.fileName}):
                </span>
                <span className="font-mono-num text-slate-700">
                  {fgDiff.prevTotalBags.toLocaleString()} → <b>{fgDiff.newTotalBags.toLocaleString()}</b> bags
                </span>
                <span
                  className={`px-2 py-0.5 rounded font-mono-num font-bold text-[11px] border ${
                    fgDiff.netDeltaBags >= 0
                      ? 'bg-emerald-100 text-emerald-800 border-emerald-300'
                      : 'bg-rose-100 text-rose-800 border-rose-300'
                  }`}
                >
                  {fgDiff.netDeltaBags >= 0 ? `+${fgDiff.netDeltaBags.toLocaleString()}` : fgDiff.netDeltaBags.toLocaleString()} bags
                </span>
                <span className="text-[11px] text-slate-600">
                  ({fgDiff.increasedCount} ↑ · {fgDiff.decreasedCount} ↓ · +{fgDiff.addedSkuCount} new · -{fgDiff.removedSkuCount} removed SKUs)
                </span>
              </div>
              <div className="flex flex-wrap items-center gap-2 text-[11px] text-slate-600">
                <span>
                  File Save Time: <b className="font-mono-num">{formatDisplayDateTime(fgDiff.fileTimestampIso)}</b>
                </span>
                {((fgDiff.skippedOtherPlantCount || 0) > 0 || (fgDiff.skippedOtherSlocCount || 0) > 0) && (
                  <span className="px-1.5 py-0.5 rounded bg-white border border-slate-300 text-[10px] font-medium">
                    Filtered: -{fgDiff.skippedOtherPlantCount || 0} other plant, -{fgDiff.skippedOtherSlocCount || 0} other SLoc
                  </span>
                )}
              </div>
            </div>
          )}

          {/* KPI Strip */}
          <div className="grid grid-cols-2 md:grid-cols-3 xl:grid-cols-6 border border-slate-200 bg-white rounded-lg divide-y md:divide-y-0 md:divide-x divide-slate-200">
            <div className="p-3.5">
              <div className="text-[11px] text-slate-500">Morning Opening FG</div>
              <div className="font-mono-num text-xl font-bold text-slate-900">
                {totalOpeningBags.toLocaleString()}
              </div>
            </div>
            <div className="p-3.5">
              <div className="text-[11px] text-emerald-700">+ Daytime Mill Produced</div>
              <div className="font-mono-num text-xl font-bold text-emerald-700">
                +{totalProducedBags.toLocaleString()}
              </div>
            </div>
            <div className="p-3.5">
              <div className="text-[11px] text-amber-700">− Demands Committed</div>
              <div className="font-mono-num text-xl font-bold text-amber-700">
                −{totalCommittedBags.toLocaleString()}
              </div>
            </div>
            <div className="p-3.5 bg-blue-50/40">
              <div className="text-[11px] text-blue-800 font-semibold">Live Ready FG Stock</div>
              <div className="font-mono-num text-xl font-bold text-blue-700">
                {totalLiveReadyBags.toLocaleString()}
              </div>
              <div className="text-[10px] font-mono-num text-slate-500">
                Physical {(totalOpeningBags + totalProducedBags).toLocaleString()}
              </div>
            </div>
            <div className="p-3.5">
              <div className="text-[11px] text-amber-700">In Mill Pipeline (Incoming)</div>
              <div className="font-mono-num text-xl font-bold text-amber-700">
                +{totalPipelineBags.toLocaleString()}
              </div>
            </div>
            <div className="p-3.5">
              <div className="text-[11px] text-red-700">SKUs Currently Short</div>
              <div className="font-mono-num text-xl font-bold text-red-700">
                {deficitCount} SKUs
              </div>
            </div>
          </div>

          {/* 2-Column Add Daytime Production & Mill Pipeline Scheduler */}
          <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
            {/* + Log Daytime Mill Production */}
            <form
              onSubmit={handleAddDaytimeProduction}
              className="min-w-0 bg-white border border-slate-200 rounded-lg p-4 space-y-3 text-xs"
            >
              <div className="flex items-center justify-between border-b border-slate-100 pb-2">
                <h2 className="font-semibold text-slate-900 flex items-center gap-1.5">
                  <PackageCheck className="w-4 h-4 text-emerald-700" />
                  + Add Daytime Production (Seedhe Live FG me Jodein)
                </h2>
                <span className="text-[11px] text-slate-500">
                  {opsConfig.productionReceipts.length} batches today
                </span>
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-12 gap-2">
                <div className="sm:col-span-5">
                  <label className="block text-[11px] text-slate-600 mb-1">Material / SKU</label>
                  <input
                    list="ops-sku-list"
                    value={prodSku}
                    onChange={(e) => setProdSku(e.target.value)}
                    placeholder="Select or type SKU..."
                    className="w-full px-2.5 py-1.5 border border-slate-300 rounded font-mono-num"
                  />
                </div>
                <div className="sm:col-span-2">
                  <label className="block text-[11px] text-slate-600 mb-1">+ Bags</label>
                  <input
                    type="number"
                    min={1}
                    value={prodQty}
                    onChange={(e) => setProdQty(e.target.value)}
                    placeholder="150"
                    className="w-full px-2.5 py-1.5 border border-slate-300 rounded font-mono-num"
                  />
                </div>
                <div className="sm:col-span-2">
                  <label className="block text-[11px] text-slate-600 mb-1">Mill Line</label>
                  <input
                    type="text"
                    value={prodLine}
                    onChange={(e) => setProdLine(e.target.value)}
                    placeholder="Mill-1"
                    className="w-full px-2.5 py-1.5 border border-slate-300 rounded"
                  />
                </div>
                <div className="sm:col-span-3 flex items-end">
                  <button
                    type="submit"
                    disabled={!prodSku.trim() || !(Number(prodQty) > 0)}
                    className="w-full inline-flex items-center justify-center gap-1 px-3 py-1.5 font-semibold text-white bg-emerald-700 hover:bg-emerald-800 rounded disabled:opacity-45"
                  >
                    <Plus className="w-3.5 h-3.5" />
                    Add to FG
                  </button>
                </div>
              </div>

              {opsConfig.productionReceipts.length > 0 && (
                <div className="max-h-36 overflow-y-auto border border-slate-200 rounded divide-y divide-slate-100">
                  {opsConfig.productionReceipts.slice(0, 12).map((r) => (
                    <div key={r.id} className="px-2.5 py-1.5 flex items-center justify-between gap-2">
                      <div className="min-w-0">
                        <strong className="font-mono-num text-emerald-700">+{r.producedQty}</strong>{' '}
                        <span className="font-medium text-slate-800">{r.productDescription}</span>{' '}
                        <span className="font-mono-num text-slate-400">
                          ({r.millLine} · {r.batchRef})
                        </span>
                      </div>
                      <button
                        type="button"
                        onClick={() =>
                          onUpdateOpsConfig((prev) => ({
                            ...prev,
                            productionReceipts: prev.productionReceipts.filter((x) => x.id !== r.id),
                          }))
                        }
                        className="text-slate-400 hover:text-red-600 p-0.5"
                        title="Remove entry"
                      >
                        <Trash2 className="w-3.5 h-3.5" />
                      </button>
                    </div>
                  ))}
                </div>
              )}
            </form>

            {/* Mill Pipeline Incoming Queue */}
            <form
              onSubmit={handleAddPipelineBatch}
              className="min-w-0 bg-white border border-slate-200 rounded-lg p-4 space-y-3 text-xs"
            >
              <div className="flex items-center justify-between border-b border-slate-100 pb-2">
                <h2 className="font-semibold text-slate-900 flex items-center gap-1.5">
                  <Factory className="w-4 h-4 text-amber-600" />
                  Mill Production Pipeline (Aaj Aane Wala Maal)
                </h2>
                <span className="text-[11px] text-slate-500">
                  {opsConfig.millPipeline.filter((b) => b.status !== 'READY' && b.status !== 'CANCELLED').length} active
                </span>
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-12 gap-2">
                <div className="sm:col-span-4">
                  <label className="block text-[11px] text-slate-600 mb-1">Material / SKU</label>
                  <input
                    list="ops-sku-list"
                    value={pipeSku}
                    onChange={(e) => setPipeSku(e.target.value)}
                    placeholder="Select SKU..."
                    className="w-full px-2.5 py-1.5 border border-slate-300 rounded font-mono-num"
                  />
                </div>
                <div className="sm:col-span-2">
                  <label className="block text-[11px] text-slate-600 mb-1">Exp. Bags</label>
                  <input
                    type="number"
                    min={1}
                    value={pipeQty}
                    onChange={(e) => setPipeQty(e.target.value)}
                    placeholder="200"
                    className="w-full px-2.5 py-1.5 border border-slate-300 rounded font-mono-num"
                  />
                </div>
                <div className="sm:col-span-3">
                  <label className="block text-[11px] text-slate-600 mb-1">Ready ETA</label>
                  <input
                    type="text"
                    value={pipeEta}
                    onChange={(e) => setPipeEta(e.target.value)}
                    placeholder="14:30 / Shift-2"
                    className="w-full px-2.5 py-1.5 border border-slate-300 rounded font-mono-num"
                  />
                </div>
                <div className="sm:col-span-3 flex items-end">
                  <button
                    type="submit"
                    disabled={!pipeSku.trim() || !(Number(pipeQty) > 0)}
                    className="w-full inline-flex items-center justify-center gap-1 px-3 py-1.5 font-semibold text-white bg-amber-600 hover:bg-amber-700 rounded disabled:opacity-45"
                  >
                    <Plus className="w-3.5 h-3.5" />
                    Schedule
                  </button>
                </div>
              </div>

              {opsConfig.millPipeline.length > 0 && (
                <div className="max-h-36 overflow-y-auto border border-slate-200 rounded divide-y divide-slate-100">
                  {opsConfig.millPipeline.map((b) => {
                    const rem = Math.max(0, b.expectedQty - b.receivedQty);
                    const done = b.status === 'READY' || rem === 0;
                    return (
                      <div
                        key={b.id}
                        className="px-2.5 py-1.5 flex flex-wrap items-center justify-between gap-2"
                      >
                        <div className="min-w-0">
                          <span
                            className={`inline-block px-1.5 py-0.5 rounded text-[10px] font-bold mr-1.5 ${
                              done
                                ? 'bg-emerald-100 text-emerald-800'
                                : b.status === 'MILLING'
                                ? 'bg-blue-100 text-blue-800'
                                : 'bg-amber-100 text-amber-800'
                            }`}
                          >
                            {done ? 'IN FG' : b.status}
                          </span>
                          <span className="font-medium text-slate-900">{b.productDescription}</span>{' '}
                          <span className="font-mono-num text-slate-500">
                            ({rem}/{b.expectedQty} · ETA {b.etaTime})
                          </span>
                        </div>
                        <div className="flex items-center gap-1.5 shrink-0">
                          {!done && b.status === 'SCHEDULED' && (
                            <button
                              type="button"
                              onClick={() =>
                                onUpdateOpsConfig((prev) => ({
                                  ...prev,
                                  millPipeline: prev.millPipeline.map((x) =>
                                    x.id === b.id ? { ...x, status: 'MILLING' } : x
                                  ),
                                }))
                              }
                              className="px-2 py-0.5 text-[10px] font-semibold bg-blue-50 text-blue-700 border border-blue-200 rounded"
                            >
                              Milling
                            </button>
                          )}
                          {!done && (
                            <button
                              type="button"
                              onClick={() => handleReceivePipelineBatch(b)}
                              className="px-2 py-0.5 text-[10px] font-semibold bg-emerald-600 hover:bg-emerald-700 text-white rounded"
                            >
                              Mark Produced → FG
                            </button>
                          )}
                          <button
                            type="button"
                            onClick={() =>
                              onUpdateOpsConfig((prev) => ({
                                ...prev,
                                millPipeline: prev.millPipeline.filter((x) => x.id !== b.id),
                              }))
                            }
                            className="text-slate-400 hover:text-red-600 p-0.5"
                            title="Delete pipeline row"
                          >
                            <Trash2 className="w-3.5 h-3.5" />
                          </button>
                        </div>
                      </div>
                    );
                  })}
                </div>
              )}
            </form>
          </div>

          <datalist id="ops-sku-list">
            {catalogProducts.map((p) => (
              <option key={p.productCode} value={p.productCode}>
                {p.productDescription}
              </option>
            ))}
            {openingFgStock.map((f) => (
              <option key={`fg_${f.materialCode}`} value={f.materialCode}>
                {f.productDescription}
              </option>
            ))}
          </datalist>

          {/* Current Demand Live FG Stock Strip */}
          {currentMatrix && currentDemandRows.length > 0 && (
            <div
              className={`border rounded-lg px-4 py-2.5 flex flex-wrap items-center justify-between gap-3 text-xs ${
                currentDemandSummary.shortSkuCount > 0
                  ? 'bg-red-50/70 border-red-200 text-red-950'
                  : 'bg-blue-50/70 border-blue-200 text-blue-950'
              }`}
            >
              <div className="flex flex-wrap items-center gap-2">
                <Truck className="w-4 h-4 shrink-0" />
                <span>
                  <strong>Current Demand:</strong>{' '}
                  <span className="font-mono-num font-bold">{currentMatrix.vehicleNo}</span>{' '}
                  <span className="text-slate-600 font-mono-num">({currentMatrix.demandId})</span>
                </span>
                <span className="text-slate-300">·</span>
                <span className="font-mono-num font-semibold">
                  {currentDemandRows.length} SKUs · Demand {currentDemandSummary.totalBags.toLocaleString()} bags
                </span>
                <span className="text-slate-300">·</span>
                <span className="font-mono-num text-slate-700">
                  Live FG: <strong>{currentDemandSummary.totalLivePhysicalBags.toLocaleString()}</strong> · Avail:{' '}
                  <strong>{currentDemandSummary.totalAvailBags.toLocaleString()}</strong> · Bal After:{' '}
                  <strong>{currentDemandSummary.totalReadyAfterBags.toLocaleString()}</strong>
                </span>
                <span className="text-slate-300">·</span>
                {currentDemandSummary.shortSkuCount > 0 ? (
                  <span className="font-bold text-red-700">
                    Short −{currentDemandSummary.totalShortBags} bags ({currentDemandSummary.shortSkuCount}{' '}
                    SKU{currentDemandSummary.shortSkuCount === 1 ? '' : 's'})
                  </span>
                ) : (
                  <span className="font-bold text-emerald-700">
                    100% Stock Available in Fresh FG
                  </span>
                )}
              </div>
              <div className="flex flex-wrap items-center gap-2">
                <button
                  type="button"
                  onClick={() => setShowCurrentDemandOnly((prev) => !prev)}
                  className={`px-2.5 py-1 rounded border text-[11px] font-semibold transition-colors ${
                    showCurrentDemandOnly
                      ? 'bg-slate-900 text-white border-slate-900'
                      : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
                  }`}
                >
                  {showCurrentDemandOnly
                    ? `Showing Current Demand SKUs (${currentDemandRows.length})`
                    : `Show Only Current Demand (${currentDemandRows.length})`}
                </button>
                {onOpenCurrentDemand && (
                  <button
                    type="button"
                    onClick={onOpenCurrentDemand}
                    className="px-2.5 py-1 rounded border border-blue-300 bg-white text-blue-800 hover:bg-blue-50 text-[11px] font-semibold"
                  >
                    Open Demand View →
                  </button>
                )}
              </div>
            </div>
          )}

          {/* Mill Production Priority Planner (Shortage Auto-Ranking) */}
          {(() => {
            const millPriorityRows = buildMillProductionPriorityList({
              cleanedData,
              fgStock: openingFgStock,
              archive,
              opsConfig,
              fgDeductionMode,
            });
            if (millPriorityRows.length === 0) return null;
            const handleCopyMillWhatsapp = async () => {
              const lines = [
                `🏭 *MILL PRODUCTION PRIORITY (${todayDateIso()})*`,
                `Short SKUs blocking trucks/parties:`,
                ...millPriorityRows.slice(0, 15).map(
                  (r, i) =>
                    `${i + 1}. *${r.productDescription}* (${r.materialCode}) — Short *${r.shortBags} bags*, Produce Net *${r.netToProduceBags} bags* (${r.blockedVehiclesCount} trucks · ${r.blockedPartiesCount} parties)`
                ),
              ];
              const ok = await copyTextToClipboard(lines.join('\n'), 'Mill Production Priority WhatsApp');
              if (ok) {
                onToast?.('success', 'Mill Priority Copied', 'WhatsApp ready priority list clipboard me copy ho gayi.');
              }
            };
            return (
              <div className="min-w-0 bg-white border border-amber-300 rounded-lg overflow-hidden">
                <div className="px-4 py-2.5 bg-amber-50 border-b border-amber-200 flex flex-wrap items-center justify-between gap-2">
                  <div className="flex items-center gap-2">
                    <Factory className="w-4 h-4 text-amber-800 shrink-0" />
                    <div>
                      <div className="text-xs font-bold text-amber-950">
                        Mill Production Priority List ({millPriorityRows.length} Short SKU Blocking Dispatch)
                      </div>
                      <div className="text-[11px] text-amber-800">
                        Jo SKUs khadi gaadiyon aur urgent parties ko rok rahe hain — priority score ke hisaab se ranked
                      </div>
                    </div>
                  </div>
                  <div className="flex items-center gap-2">
                    <button
                      type="button"
                      onClick={() => void handleCopyMillWhatsapp()}
                      className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold text-white bg-emerald-700 hover:bg-emerald-800 rounded"
                    >
                      <Copy className="w-3 h-3" />
                      Copy WhatsApp Mill Priority
                    </button>
                    <button
                      type="button"
                      onClick={() => setShowMillPriority((v) => !v)}
                      className="px-2 py-1 text-[11px] font-medium text-amber-950 bg-white border border-amber-300 rounded hover:bg-amber-100"
                    >
                      {showMillPriority ? 'Hide' : 'Show'}
                    </button>
                  </div>
                </div>
                {showMillPriority && (
                  <div className="overflow-x-auto max-h-60">
                    <table className="w-full border-collapse text-xs">
                      <thead>
                        <tr className="bg-amber-900 text-white">
                          <th className="px-3 py-1.5 text-center">#</th>
                          <th className="px-3 py-1.5 text-left">Material / SKU</th>
                          <th className="px-3 py-1.5 text-right">Ready Avail</th>
                          <th className="px-3 py-1.5 text-right">Pending Orders</th>
                          <th className="px-3 py-1.5 text-right">Short Bags</th>
                          <th className="px-3 py-1.5 text-right">Pipeline / Net Produce</th>
                          <th className="px-3 py-1.5 text-right">Trucks / Parties</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-amber-100">
                        {millPriorityRows.slice(0, 20).map((r, i) => (
                          <tr key={r.materialCode} className="hover:bg-amber-50/50">
                            <td className="px-3 py-1.5 text-center font-mono-num font-bold text-amber-900">
                              {i + 1}
                            </td>
                            <td className="px-3 py-1.5">
                              <div className="font-semibold text-slate-900">{r.productDescription}</div>
                              <div className="font-mono-num text-[10px] text-slate-500">{r.materialCode}</div>
                            </td>
                            <td className="px-3 py-1.5 text-right font-mono-num">{r.readyAvailable}</td>
                            <td className="px-3 py-1.5 text-right font-mono-num">{r.pendingOrderBags}</td>
                            <td className="px-3 py-1.5 text-right font-mono-num font-bold text-red-700">
                              −{r.shortBags}
                            </td>
                            <td className="px-3 py-1.5 text-right font-mono-num text-slate-800">
                              +{r.pipelineExpected} pipe → <strong>{r.netToProduceBags}</strong>
                            </td>
                            <td className="px-3 py-1.5 text-right font-mono-num font-semibold">
                              {r.blockedVehiclesCount}T · {r.blockedPartiesCount}P
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                )}
              </div>
            );
          })()}

          {/* Live Physical + Pipeline Balance Matrix */}
          <div className="min-w-0 bg-white border border-slate-200 rounded-lg overflow-hidden">
            <div className="px-4 py-2.5 bg-slate-50 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2">
              <div className="flex flex-wrap items-center gap-2">
                <h2 className="text-xs font-semibold uppercase tracking-wide text-slate-800">
                  Live Material Ledger (Opening + Daytime Produced − Post-FG Committed − Current Demand + Pipeline)
                </h2>
                {opsConfig.fgBaselineAt && (
                  <span className="px-2 py-0.5 rounded bg-emerald-50 border border-emerald-200 text-[11px] font-medium text-emerald-800 font-mono-num">
                    FG Snapshot: {formatDisplayDateTime(opsConfig.fgBaselineAt)}
                  </span>
                )}
              </div>
              <div className="flex flex-wrap items-center gap-2">
                {onChangeFgDeductionMode && (
                  <select
                    aria-label="FG Deduction Mode"
                    value={fgDeductionMode}
                    onChange={(e) => onChangeFgDeductionMode(e.target.value as FgDeductionMode)}
                    className="px-2 py-1 text-xs font-medium border border-slate-300 rounded bg-white text-slate-700"
                  >
                    <option value="UNPUNCHED">Post-FG Un-Punched Only</option>
                    <option value="ALL_ARCHIVE">All Post-FG Archive</option>
                    <option value="NONE">Raw FG Stock (No Deduction)</option>
                  </select>
                )}
                {onSyncFgBaselineNow &&
                  fgDeductionMode !== 'NONE' &&
                  liveFgBalances.some((r) => r.otherCommittedQty > 0) && (
                    <button
                      type="button"
                      onClick={onSyncFgBaselineNow}
                      title="Mark current FG Stock as fresh now so earlier planned demands are cleared from Other Committed"
                      className="px-2.5 py-1 text-xs font-semibold rounded border border-amber-300 bg-amber-50 hover:bg-amber-100 text-amber-900 whitespace-nowrap"
                    >
                      Sync FG Cutoff Now
                    </button>
                  )}
                <input
                  type="text"
                  value={fgSearch}
                  onChange={(e) => setFgSearch(e.target.value)}
                  placeholder="Filter Material / SLoc..."
                  className="px-2.5 py-1 text-xs border border-slate-300 rounded w-52 bg-white"
                />
              </div>
            </div>
            <div className="overflow-x-auto max-h-[460px]">
              <table className="w-full border-collapse text-xs">
                <thead className="sticky top-0 z-10">
                  <tr className="bg-[#1F4E78] text-white">
                    <th className="px-3 py-2 text-left">Material</th>
                    <th className="px-3 py-2 text-center">SLoc</th>
                    <th className="px-3 py-2 text-right">Opening FG</th>
                    <th className="px-3 py-2 text-right">+Prod Today</th>
                    <th className="px-3 py-2 text-right">Live Physical</th>
                    <th className="px-3 py-2 text-right">Other Committed</th>
                    <th className="px-3 py-2 text-right bg-[#163B5C]">Current Demand</th>
                    <th className="px-3 py-2 text-right">Ready Avail</th>
                    <th className="px-3 py-2 text-right">+Pipeline (ETA)</th>
                    <th className="px-3 py-2 text-right">Pending Orders</th>
                    <th className="px-3 py-2 text-left">Coverage &amp; Substitutes</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-200">
                  {filteredBalances.map((row) => {
                    const subs =
                      row.currentDemandShortQty > 0 || row.deficitNow > 0
                        ? findStockSubstitutes({
                            shortMaterialCode: row.materialCode,
                            shortDescription: row.productDescription,
                            liveBalances: liveFgBalances,
                            manualRules: opsConfig.skuSubstitutes,
                          })
                        : [];
                    const isCur = row.currentDemandQty > 0;
                    return (
                      <tr
                        key={row.materialCode}
                        className={
                          row.currentDemandShortQty > 0
                            ? 'bg-red-50/60'
                            : isCur
                            ? 'bg-blue-50/45'
                            : row.deficitAfterPipeline > 0
                            ? 'bg-red-50/30'
                            : ''
                        }
                      >
                        <td className="px-3 py-2">
                          <div className="font-medium text-slate-900 flex items-center gap-1.5">
                            <span>{row.productDescription}</span>
                            {isCur && (
                              <span className="px-1.5 py-0.5 text-[10px] font-bold uppercase rounded bg-blue-100 text-blue-800 border border-blue-200 shrink-0">
                                Current
                              </span>
                            )}
                          </div>
                          <div className="font-mono-num text-[11px] text-slate-500">
                            {row.materialCode}
                          </div>
                        </td>
                        <td className="px-3 py-2 text-center font-mono-num font-semibold text-slate-700">
                          {row.sloc}
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num">{row.openingStock}</td>
                        <td className="px-3 py-2 text-right font-mono-num text-emerald-700 font-semibold">
                          {row.producedToday > 0 ? `+${row.producedToday}` : '—'}
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num font-semibold">
                          {row.livePhysicalStock}
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num text-slate-600">
                          {row.otherCommittedQty}
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num bg-blue-50/40">
                          {isCur ? (() => {
                            const curIdUp = currentMatrix && !currentMatrix.isMultiDemand
                              ? currentMatrix.demandId.trim().toUpperCase()
                              : '';
                            const curPunched =
                              Boolean(curIdUp) &&
                              archive.some(
                                (r) =>
                                  r.demandId.trim().toUpperCase() === curIdUp &&
                                  (Boolean((r.sapObdNo || '').trim()) ||
                                    (r.status || '').trim().toUpperCase().includes('PUNCHED'))
                              );
                            const curMeta = curIdUp ? getDemandMetaEntry(demandMeta, curIdUp) : undefined;
                            const rowNorm = normalizeSkuKey(row.materialCode);
                            const createdShortHit = curMeta?.createdShortVariants?.find(
                              (sv) => normalizeSkuKey(sv.materialCode) === rowNorm
                            );
                            return (
                              <div>
                                <div className="font-bold text-blue-900">{row.currentDemandQty}</div>
                                <div
                                  className={`text-[10px] font-semibold ${
                                    row.currentDemandShortQty > 0
                                      ? 'text-red-700'
                                      : 'text-emerald-700'
                                  }`}
                                >
                                  {row.currentDemandShortQty > 0
                                    ? `Avail ${row.availForCurrentDemand} (Short −${row.currentDemandShortQty})`
                                    : curPunched
                                    ? `OBD Cleared (Ready: ${row.readyAvailable})`
                                    : row.balanceAfterCurrentDemand === row.availForCurrentDemand &&
                                      row.committedQty === 0
                                    ? `Already Billed / Pre-FG Upload (Safe: ${row.readyAvailable})`
                                    : `Avail ${row.availForCurrentDemand} → Bal ${row.balanceAfterCurrentDemand}`}
                                </div>
                                {curPunched && createdShortHit && (
                                  <div
                                    className="text-[10px] font-medium text-amber-800"
                                    title={`Demand creation time par ye variant short tha (Need ${createdShortHit.demandQty} / Avail ${createdShortHit.availQty})`}
                                  >
                                    Was Short: −{createdShortHit.shortQty}
                                  </div>
                                )}
                              </div>
                            );
                          })() : (
                            <span className="text-slate-400">—</span>
                          )}
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num font-bold text-blue-700">
                          {row.readyAvailable}
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num text-amber-700 font-semibold">
                          {row.pipelineExpected > 0
                            ? `+${row.pipelineExpected} (${row.pipelineNextEta || 'Today'})`
                            : '—'}
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num font-semibold">
                          {row.pendingDemandAll}
                        </td>
                        <td className="px-3 py-2 text-[11px]">
                          {isCur ? (
                            row.currentDemandShortQty === 0 ? (
                              <div>
                                <span className="text-emerald-700 font-semibold">
                                  {row.balanceAfterCurrentDemand === row.availForCurrentDemand &&
                                  row.committedQty === 0
                                    ? `Stock Safe (${row.readyAvailable} Avail)`
                                    : `Current Demand OK (Bal +${row.balanceAfterCurrentDemand})`}
                                </span>
                                {row.deficitNow > 0 && (
                                  <div className="text-[10px] text-slate-500">
                                    All Pending Short: −{row.deficitNow}
                                  </div>
                                )}
                              </div>
                            ) : row.currentDemandShortQty <= row.pipelineExpected ? (
                              <span className="text-amber-700 font-semibold">
                                Pipeline Covers Demand Short (−{row.currentDemandShortQty} by{' '}
                                {row.pipelineNextEta || 'Mill'})
                              </span>
                            ) : (
                              <div className="space-y-0.5">
                                <div className="text-red-700 font-bold">
                                  Demand Short −{row.currentDemandShortQty}
                                  {row.pipelineExpected > 0
                                    ? ` (Net after pipe: −${Math.max(
                                        0,
                                        row.currentDemandShortQty - row.pipelineExpected
                                      )})`
                                    : ''}
                                </div>
                                {subs.length > 0 && (
                                  <div className="text-[10px] text-blue-700">
                                    Alt: {subs[0].productDescription} ({subs[0].readyAvailable} avail)
                                  </div>
                                )}
                              </div>
                            )
                          ) : row.deficitNow === 0 ? (
                            <span className="text-emerald-700 font-semibold">Ready Full Stock</span>
                          ) : row.deficitAfterPipeline === 0 ? (
                            <span className="text-amber-700 font-semibold">
                              Pipeline Covers Short (−{row.deficitNow} covered by {row.pipelineNextEta || 'Mill'})
                            </span>
                          ) : (
                            <div className="space-y-0.5">
                              <div className="text-red-700 font-bold">
                                Short −{row.deficitNow}
                                {row.pipelineExpected > 0
                                  ? ` (Net after pipe: −${row.deficitAfterPipeline})`
                                  : ''}
                              </div>
                              {subs.length > 0 && (
                                <div className="text-[10px] text-blue-700">
                                  Alt: {subs[0].productDescription} ({subs[0].readyAvailable} avail)
                                </div>
                              )}
                            </div>
                          )}
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      )}

      {/* =========================================================
          SUB-TAB 2: WHATSAPP PARSER + MULTI-TRUCK + ROUTE CLUBBING + TEMPLATES
         ========================================================= */}
      {subTab === 'smart_dispatch' && (
        <div className="grid grid-cols-1 lg:grid-cols-2 gap-4 text-xs">
          {/* WhatsApp Order Parser */}
          <div className="min-w-0 bg-white border border-slate-200 rounded-lg p-4 space-y-3">
            <h2 className="font-semibold text-slate-900 flex items-center gap-1.5 border-b border-slate-100 pb-2">
              <MessageSquare className="w-4 h-4 text-emerald-700" />
              WhatsApp Order-Message Parser (Kachcha Message → Pakka Demand)
            </h2>
            <textarea
              rows={4}
              value={waRawText}
              onChange={(e) => setWaRawText(e.target.value)}
              placeholder={`Paste WhatsApp order text:\nR04 gaadi PB10AB1234: AG 101 - 80 bag, 105 - 120 bag`}
              className="w-full px-3 py-2 border border-slate-300 rounded-md font-mono-num"
            />
            {waParsed && (
              <div className="space-y-2 bg-slate-50 border border-slate-200 rounded p-3">
                <div className="flex flex-wrap gap-3 text-[11px]">
                  <span>
                    Detected Route: <strong>{waParsed.detectedRoute || 'Auto'}</strong>
                  </span>
                  <span>
                    Detected Vehicle: <strong>{waParsed.detectedVehicleNo || '—'}</strong>
                  </span>
                  <span>
                    Matched Parties: <strong className="text-emerald-700">{waParsed.matchedParties.length}</strong>
                  </span>
                </div>
                {waParsed.matchedParties.length > 0 && (
                  <div className="flex flex-wrap gap-1.5">
                    {waParsed.matchedParties.map((m) => (
                      <span
                        key={m.token}
                        className="px-2 py-0.5 rounded bg-white border border-emerald-200 text-emerald-900 font-mono-num text-[11px]"
                      >
                        {m.token} ({m.availQty} bags)
                      </span>
                    ))}
                  </div>
                )}
                <button
                  type="button"
                  disabled={waParsed.extractedTokens.length === 0}
                  onClick={() =>
                    onLoadQuickInputWithDraft({
                      tokensText: waParsed.extractedTokens.join(' '),
                      vehicleNo: waParsed.detectedVehicleNo || undefined,
                      routeFilter: waParsed.detectedRoute || undefined,
                      planMode: waParsed.detectedChannel || undefined,
                      posCode: waParsed.detectedPosCode || undefined,
                    })
                  }
                  className="inline-flex items-center gap-1.5 px-3.5 py-1.5 font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded disabled:opacity-45"
                >
                  Load {waParsed.extractedTokens.length} Parties ({waParsed.estimatedBags}b · {waParsed.estimatedMt.toFixed(1)} MT) into Quick Input
                </button>
              </div>
            )}
          </div>

          {/* Multi-Truck Auto-Packer */}
          <div className="min-w-0 bg-white border border-slate-200 rounded-lg p-4 space-y-3">
            <h2 className="font-semibold text-slate-900 flex items-center gap-1.5 border-b border-slate-100 pb-2">
              <Truck className="w-4 h-4 text-blue-700" />
              Multi-Truck Auto-Packer (1 Route → Balanced Trucks)
            </h2>
            <div className="grid grid-cols-2 gap-2.5">
              <div>
                <label className="block text-[11px] text-slate-600 mb-1">Route</label>
                <select
                  value={packRoute}
                  onChange={(e) => setPackRoute(e.target.value)}
                  className="w-full px-2.5 py-1.5 border border-slate-300 rounded font-medium"
                >
                  <option value="ALL">ALL Pending Routes</option>
                  {availableRoutes.map((r) => (
                    <option key={r} value={r}>
                      {r}
                    </option>
                  ))}
                </select>
              </div>
              <div>
                <label className="block text-[11px] text-slate-600 mb-1">
                  Truck Capacities in MT (comma separated)
                </label>
                <input
                  type="text"
                  value={packCapacitiesText}
                  onChange={(e) => setPackCapacitiesText(e.target.value)}
                  placeholder="16, 16, 20"
                  className="w-full px-2.5 py-1.5 border border-slate-300 rounded font-mono-num"
                />
              </div>
            </div>

            {multiTruckPacks.length > 0 ? (
              <div className="space-y-2">
                <div className="max-h-40 overflow-y-auto border border-slate-200 rounded divide-y divide-slate-100">
                  {multiTruckPacks.map((t) => (
                    <div
                      key={t.truckIndex}
                      className="px-3 py-2 flex flex-wrap items-center justify-between gap-2"
                    >
                      <div>
                        <strong>Truck #{t.truckIndex}</strong> ({t.targetCapacityMt} MT cap) ·{' '}
                        <span className="font-mono-num text-blue-700 font-semibold">
                          {t.plannedMt.toFixed(2)} MT · {t.plannedBags} bags ({t.utilizationPct}%)
                        </span>
                      </div>
                      <input
                        type="text"
                        value={packVehicleOverrides[t.truckIndex] ?? ''}
                        onChange={(e) =>
                          setPackVehicleOverrides((prev) => ({
                            ...prev,
                            [t.truckIndex]: e.target.value.toUpperCase(),
                          }))
                        }
                        placeholder={t.suggestedVehicleNo}
                        className="px-2 py-1 border border-slate-300 rounded font-mono-num uppercase w-32"
                      />
                    </div>
                  ))}
                </div>
                <button
                  type="button"
                  onClick={() => onCreateMultiplePackTrucks(multiTruckPacks, packVehicleOverrides)}
                  className="inline-flex items-center gap-1.5 px-3.5 py-1.5 font-semibold text-white bg-emerald-700 hover:bg-emerald-800 rounded"
                >
                  <Layers className="w-3.5 h-3.5" />
                  Create {multiTruckPacks.length} Balanced Demands
                </button>
              </div>
            ) : (
              <div className="text-slate-500 p-3 border border-dashed border-slate-200 rounded">
                No eligible pending orders for selected route/capacity.
              </div>
            )}
          </div>

          {/* Adjacent-Route Clubbing Advisor */}
          <div className="min-w-0 bg-white border border-slate-200 rounded-lg p-4 space-y-3">
            <h2 className="font-semibold text-slate-900 flex items-center gap-1.5 border-b border-slate-100 pb-2">
              <RouteIcon className="w-4 h-4 text-indigo-700" />
              Adjacent-Route Clubbing Advisor (2 Chhote Routes = 1 Full Truck)
            </h2>
            <div className="flex flex-wrap items-center gap-2">
              <input
                type="text"
                value={pairA}
                onChange={(e) => setPairA(e.target.value.toUpperCase())}
                placeholder="Route A (e.g. R-07)"
                className="px-2.5 py-1.5 border border-slate-300 rounded font-mono-num w-32"
              />
              <span className="text-slate-400">+</span>
              <input
                type="text"
                value={pairB}
                onChange={(e) => setPairB(e.target.value.toUpperCase())}
                placeholder="Route B (e.g. R-08)"
                className="px-2.5 py-1.5 border border-slate-300 rounded font-mono-num w-32"
              />
              <button
                type="button"
                disabled={!pairA.trim() || !pairB.trim()}
                onClick={() => {
                  onUpdateOpsConfig((prev) => ({
                    ...prev,
                    adjacentRoutePairs: [
                      ...prev.adjacentRoutePairs,
                      {
                        id: `pair_${Date.now()}`,
                        routeA: pairA.trim().toUpperCase(),
                        routeB: pairB.trim().toUpperCase(),
                        note: 'Paired Corridor',
                      },
                    ],
                  }));
                  setPairA('');
                  setPairB('');
                }}
                className="px-3 py-1.5 font-semibold text-white bg-indigo-700 hover:bg-indigo-800 rounded disabled:opacity-45"
              >
                Save Pair
              </button>
            </div>

            {adjacentSuggestions.length === 0 ? (
              <div className="text-slate-500 p-3 border border-dashed border-slate-200 rounded">
                Abhi koi adjacent under-load routes club karne layak nahi mile.
              </div>
            ) : (
              <div className="space-y-1.5 max-h-44 overflow-y-auto">
                {adjacentSuggestions.map((s) => (
                  <div
                    key={`${s.routeA}_${s.routeB}`}
                    className="px-3 py-2 bg-indigo-50/50 border border-indigo-200 rounded flex items-center justify-between gap-2"
                  >
                    <div>
                      <strong className="font-mono-num text-indigo-900">
                        {s.routeA} ({s.mtA} MT) + {s.routeB} ({s.mtB} MT)
                      </strong>{' '}
                      → <strong className="text-emerald-700">{s.combinedMt} MT Total</strong>
                    </div>
                    <button
                      type="button"
                      onClick={() => {
                        const tokens = cleanedData
                          .filter(
                            (r) =>
                              r.openQuantity > 0 &&
                              (r.route.toUpperCase() === s.routeA ||
                                r.route.toUpperCase() === s.routeB)
                          )
                          .map((r) => r.drCode || r.agency)
                          .filter(Boolean);
                        const uniqueTok = Array.from(new Set(tokens));
                        onLoadQuickInputWithDraft({
                          tokensText: uniqueTok.join(' '),
                          routeFilter: '',
                        });
                      }}
                      className="px-2.5 py-1 text-[11px] font-semibold bg-white border border-indigo-300 text-indigo-800 hover:bg-indigo-100 rounded"
                    >
                      Load in Quick Input
                    </button>
                  </div>
                ))}
              </div>
            )}
          </div>

          {/* Recurring Milk-Run Templates */}
          <div className="min-w-0 bg-white border border-slate-200 rounded-lg p-4 space-y-3">
            <h2 className="font-semibold text-slate-900 flex items-center gap-1.5 border-b border-slate-100 pb-2">
              <Package className="w-4 h-4 text-teal-700" />
              Recurring Weekly &ldquo;Milk-Run&rdquo; Templates ({opsConfig.milkRunTemplates.length})
            </h2>
            {opsConfig.milkRunTemplates.length === 0 ? (
              <div className="text-slate-500 p-3 border border-dashed border-slate-200 rounded">
                Kisi bhi Demand View se <strong>&ldquo;Save Template&rdquo;</strong> click karke
                weekly fix route gaadi save karein — yahan se 1 click me aaj ke naye SOs uth jayenge.
              </div>
            ) : (
              <div className="space-y-2 max-h-52 overflow-y-auto">
                {opsConfig.milkRunTemplates.map((tpl) => (
                  <div
                    key={tpl.id}
                    className="px-3 py-2 border border-slate-200 rounded flex items-center justify-between gap-2"
                  >
                    <div>
                      <div className="font-semibold text-slate-900">{tpl.name}</div>
                      <div className="text-[11px] text-slate-500 font-mono-num">
                        Route {tpl.route || 'ALL'} · {tpl.partyTokens.length} stops ·{' '}
                        {tpl.capacityMt > 0 ? `${tpl.capacityMt} MT` : 'Auto'}
                      </div>
                    </div>
                    <div className="flex items-center gap-1.5">
                      <button
                        type="button"
                        onClick={() =>
                          onLoadQuickInputWithDraft({
                            tokensText: tpl.partyTokens.join(' '),
                            vehicleNo: tpl.vehicleNo,
                            routeFilter: tpl.route === 'MULTI' ? '' : tpl.route,
                          })
                        }
                        className="px-2.5 py-1 text-[11px] font-semibold text-white bg-teal-700 hover:bg-teal-800 rounded"
                      >
                        Run Today
                      </button>
                      <button
                        type="button"
                        onClick={() =>
                          onUpdateOpsConfig((prev) => ({
                            ...prev,
                            milkRunTemplates: prev.milkRunTemplates.filter((x) => x.id !== tpl.id),
                          }))
                        }
                        className="p-1 text-slate-400 hover:text-red-600"
                      >
                        <Trash2 className="w-3.5 h-3.5" />
                      </button>
                    </div>
                  </div>
                ))}
              </div>
            )}
          </div>
        </div>
      )}

      {/* =========================================================
          SUB-TAB 3: PENDING DIFF + STARVATION + DEALER ANOMALY RADAR
         ========================================================= */}
      {subTab === 'radars_diff' && (
        <div className="space-y-4 text-xs">
          {/* Latest Pending Diff */}
          <div className="bg-white border border-slate-200 rounded-lg p-4 space-y-2.5">
            <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-100 pb-2">
              <h2 className="font-semibold text-slate-900">
                Latest Pending Order Upload Diff Report
              </h2>
              {pendingDiff && (
                <span className="font-mono-num text-[11px] text-slate-500">
                  {pendingDiff.fileName} · {formatDisplayDateTime(pendingDiff.comparedAtIso)}
                </span>
              )}
            </div>
            {!pendingDiff ? (
              <div className="text-slate-500 p-3 border border-dashed border-slate-200 rounded">
                Jab aap agla Pending Orders Excel upload karenge, to pichhle file se compare hokar
                +New, −Invoiced/Removed aur Qty Changes yahan automatic dikhenge.
              </div>
            ) : (
              <div className="space-y-2">
                <div className="flex flex-wrap gap-4 font-mono-num">
                  <span className="text-emerald-700 font-bold">
                    +Added: {pendingDiff.addedCount} (+{pendingDiff.addedQty})
                  </span>
                  <span className="text-red-700 font-bold">
                    −Removed: {pendingDiff.removedCount} (−{pendingDiff.removedQty})
                  </span>
                  <span className="text-amber-700 font-bold">
                    ~Qty Changed: {pendingDiff.changedCount}
                  </span>
                </div>
                <div className="max-h-56 overflow-y-auto border border-slate-200 rounded">
                  <table className="w-full border-collapse text-[11px]">
                    <thead className="bg-slate-100 sticky top-0">
                      <tr>
                        <th className="px-2 py-1.5 text-left">Type</th>
                        <th className="px-2 py-1.5 text-left">SO / DR</th>
                        <th className="px-2 py-1.5 text-left">Party</th>
                        <th className="px-2 py-1.5 text-left">Material</th>
                        <th className="px-2 py-1.5 text-right">Prev → New</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {pendingDiff.items.slice(0, 80).map((it, idx) => (
                        <tr key={idx}>
                          <td className="px-2 py-1 font-semibold">{it.kind}</td>
                          <td className="px-2 py-1 font-mono-num">
                            {it.salesOrder} · {it.drCode}
                          </td>
                          <td className="px-2 py-1 truncate max-w-[180px]">{it.partyName}</td>
                          <td className="px-2 py-1 truncate max-w-[180px]">{it.productDescription}</td>
                          <td className="px-2 py-1 text-right font-mono-num font-bold">
                            {it.prevQty} → {it.newQty}
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            )}
          </div>

          <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
            {/* Route Starvation */}
            <div className="min-w-0 bg-white border border-slate-200 rounded-lg p-4 space-y-2.5">
              <h2 className="font-semibold text-slate-900 border-b border-slate-100 pb-2">
                Route Starvation Detector (Kis Route Par Gaadi Nahi Gayi)
              </h2>
              <div className="max-h-64 overflow-y-auto divide-y divide-slate-100 border border-slate-200 rounded">
                {starvationRows.map((r) => (
                  <div key={r.route} className="px-3 py-2 flex items-center justify-between gap-2">
                    <div>
                      <strong className="font-mono-num text-slate-900">{r.route}</strong>{' '}
                      <span className="text-slate-500">
                        · {r.partyCount} parties · {r.pendingMt.toFixed(1)} MT ({r.pendingQty} bags)
                      </span>
                      <div className="text-[11px] text-amber-700 font-medium">
                        {r.daysSinceDispatch === null
                          ? 'No dispatch record in archive yet'
                          : `${r.daysSinceDispatch} day(s) since last dispatch (${r.lastDispatchIso})`}
                      </div>
                    </div>
                    <button
                      type="button"
                      onClick={() => onOpenRouteForPlanner(r.route)}
                      className="px-2.5 py-1 text-[11px] font-semibold text-blue-700 bg-blue-50 border border-blue-200 hover:bg-blue-100 rounded"
                    >
                      Plan Route
                    </button>
                  </div>
                ))}
              </div>
            </div>

            {/* Dealer Anomaly & Silent Party Radar */}
            <div className="min-w-0 bg-white border border-slate-200 rounded-lg p-4 space-y-2.5">
              <h2 className="font-semibold text-slate-900 border-b border-slate-100 pb-2">
                Dealer Order Anomaly &amp; Silent Party Radar ({dealerRadars.length})
              </h2>
              {dealerRadars.length === 0 ? (
                <div className="text-slate-500 p-3 border border-dashed border-slate-200 rounded">
                  Abhi koi abnormal duplicate spike ya 10+ din se silent regular party nahi mili.
                </div>
              ) : (
                <div className="max-h-64 overflow-y-auto divide-y divide-slate-100 border border-slate-200 rounded">
                  {dealerRadars.map((d) => (
                    <div key={`${d.kind}_${d.drCode}`} className="px-3 py-2 space-y-0.5">
                      <div className="flex items-center justify-between">
                        <strong className="text-slate-900">
                          {d.partyName}{' '}
                          <span className="font-mono-num text-slate-500">({d.drCode})</span>
                        </strong>
                        <span
                          className={`px-2 py-0.5 rounded text-[10px] font-bold ${
                            d.kind === 'SPIKE'
                              ? 'bg-red-100 text-red-800'
                              : 'bg-amber-100 text-amber-800'
                          }`}
                        >
                          {d.kind === 'SPIKE' ? 'ORDER SPIKE / CHECK DUPLICATE' : 'SILENT PARTY'}
                        </span>
                      </div>
                      <div className="text-[11px] text-slate-600">{d.note}</div>
                    </div>
                  ))}
                </div>
              )}
            </div>
          </div>
        </div>
      )}

      {/* =========================================================
          SUB-TAB 4: DESK MASTERS (AGENCY HOLD, VEHICLES, SUBSTITUTES, SLOC)
         ========================================================= */}
      {subTab === 'masters' && (
        <div className="grid grid-cols-1 lg:grid-cols-2 gap-4 text-xs">
          {/* Agency Hold & Priority Guard */}
          <div className="min-w-0 bg-white border border-slate-200 rounded-lg p-4 space-y-3">
            <h2 className="font-semibold text-slate-900 border-b border-slate-100 pb-2">
              Agency Credit-Hold &amp; Priority Guard
            </h2>
            <div className="grid grid-cols-1 sm:grid-cols-12 gap-2">
              <input
                type="text"
                value={agDr}
                onChange={(e) => setAgDr(e.target.value.toUpperCase())}
                placeholder="DR Code (e.g. DR1002)"
                className="sm:col-span-4 px-2.5 py-1.5 border border-slate-300 rounded font-mono-num"
              />
              <select
                value={agStatus}
                onChange={(e) => setAgStatus(e.target.value as AgencyRuleStatus)}
                className="sm:col-span-3 px-2 py-1.5 border border-slate-300 rounded font-semibold"
              >
                <option value="HOLD">HOLD (Block)</option>
                <option value="PRIORITY">PRIORITY (VIP)</option>
                <option value="NORMAL">NORMAL</option>
              </select>
              <input
                type="text"
                value={agNote}
                onChange={(e) => setAgNote(e.target.value)}
                placeholder="Reason (e.g. Payment Overdue)"
                className="sm:col-span-3 px-2.5 py-1.5 border border-slate-300 rounded"
              />
              <button
                type="button"
                disabled={!agDr.trim()}
                onClick={() => {
                  const key = agDr.trim().toUpperCase();
                  onUpdateOpsConfig((prev) => {
                    const next = { ...prev.agencyRules };
                    if (agStatus === 'NORMAL') {
                      delete next[key];
                    } else {
                      next[key] = {
                        drCode: key,
                        status: agStatus,
                        note: agNote.trim() || agStatus,
                        updatedAt: new Date().toISOString(),
                      };
                    }
                    return { ...prev, agencyRules: next };
                  });
                  setAgDr('');
                  setAgNote('');
                }}
                className="sm:col-span-2 px-2.5 py-1.5 font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded disabled:opacity-45"
              >
                Save
              </button>
            </div>
            <div className="max-h-40 overflow-y-auto border border-slate-200 rounded divide-y divide-slate-100">
              {Object.values(opsConfig.agencyRules).map((r) => (
                <div key={r.drCode} className="px-3 py-1.5 flex items-center justify-between">
                  <div>
                    <span
                      className={`px-1.5 py-0.5 rounded text-[10px] font-bold mr-2 ${
                        r.status === 'HOLD'
                          ? 'bg-red-100 text-red-800'
                          : 'bg-emerald-100 text-emerald-800'
                      }`}
                    >
                      {r.status}
                    </span>
                    <strong className="font-mono-num">{r.drCode}</strong> — {r.note}
                  </div>
                  <button
                    type="button"
                    onClick={() =>
                      onUpdateOpsConfig((prev) => {
                        const next = { ...prev.agencyRules };
                        delete next[r.drCode];
                        return { ...prev, agencyRules: next };
                      })
                    }
                    className="text-slate-400 hover:text-red-600"
                  >
                    <Trash2 className="w-3.5 h-3.5" />
                  </button>
                </div>
              ))}
            </div>
          </div>

          {/* Vehicle, Transporter & Freight Master */}
          <div className="bg-white border border-slate-200 rounded-lg p-4 space-y-3">
            <h2 className="font-semibold text-slate-900 border-b border-slate-100 pb-2">
              Transporter, Driver &amp; Freight Master
            </h2>
            <div className="grid grid-cols-2 sm:grid-cols-4 gap-2">
              <input
                type="text"
                value={vehNo}
                onChange={(e) => setVehNo(e.target.value.toUpperCase())}
                placeholder="Vehicle No*"
                className="px-2 py-1.5 border border-slate-300 rounded font-mono-num uppercase"
              />
              <input
                type="text"
                value={vehTpt}
                onChange={(e) => setVehTpt(e.target.value)}
                placeholder="Transporter"
                className="px-2 py-1.5 border border-slate-300 rounded"
              />
              <input
                type="text"
                value={vehDriver}
                onChange={(e) => setVehDriver(e.target.value)}
                placeholder="Driver Name"
                className="px-2 py-1.5 border border-slate-300 rounded"
              />
              <input
                type="text"
                value={vehMobile}
                onChange={(e) => setVehMobile(e.target.value)}
                placeholder="Mobile"
                className="px-2 py-1.5 border border-slate-300 rounded font-mono-num"
              />
              <input
                type="number"
                value={vehCap}
                onChange={(e) => setVehCap(e.target.value)}
                placeholder="Cap MT"
                className="px-2 py-1.5 border border-slate-300 rounded font-mono-num"
              />
              <input
                type="number"
                value={vehMaxBags}
                onChange={(e) => setVehMaxBags(e.target.value)}
                placeholder="Max Bags"
                className="px-2 py-1.5 border border-slate-300 rounded font-mono-num"
              />
              <input
                type="number"
                value={vehFreight}
                onChange={(e) => setVehFreight(e.target.value)}
                placeholder="Freight Rs"
                className="px-2 py-1.5 border border-slate-300 rounded font-mono-num"
              />
              <button
                type="button"
                disabled={!vehNo.trim()}
                onClick={() => {
                  const cleanVeh = vehNo.trim().toUpperCase().replace(/\s+/g, '');
                  if (!cleanVeh) return;
                  onUpdateOpsConfig((prev) => ({
                    ...prev,
                    vehicleDirectory: [
                      {
                        id: `veh_${Date.now()}`,
                        vehicleNo: cleanVeh,
                        transporterName: vehTpt.trim(),
                        driverName: vehDriver.trim(),
                        driverMobile: vehMobile.trim(),
                        defaultCapacityMt: vehCap.trim() === '' ? 0 : Math.max(0, Number(vehCap) || 0),
                        maxBags: Math.max(0, Number(vehMaxBags) || 0),
                        freightRate: Math.max(0, Number(vehFreight) || 0),
                        freightMode: vehFreightMode,
                      },
                      ...prev.vehicleDirectory.filter(
                        (v) => v.vehicleNo.trim().toUpperCase().replace(/\s+/g, '') !== cleanVeh
                      ),
                    ],
                  }));
                  setVehNo('');
                  setVehDriver('');
                  setVehMobile('');
                  setVehFreight('');
                }}
                className="px-2.5 py-1.5 font-semibold text-white bg-emerald-700 hover:bg-emerald-800 rounded disabled:opacity-45"
              >
                + Save Truck
              </button>
            </div>
            <div className="flex items-center gap-2 text-[11px] text-slate-600">
              <span>Freight Mode:</span>
              <select
                value={vehFreightMode}
                onChange={(e) =>
                  setVehFreightMode(e.target.value as 'FIXED' | 'PER_MT' | 'PER_BAG')
                }
                className="px-2 py-1 border border-slate-300 rounded"
              >
                <option value="FIXED">Fixed Trip Rs</option>
                <option value="PER_MT">Per MT Rs</option>
                <option value="PER_BAG">Per Bag (₹/50kg, 25kg=½)</option>
              </select>
            </div>
            <div className="max-h-36 overflow-y-auto border border-slate-200 rounded divide-y divide-slate-100">
              {opsConfig.vehicleDirectory.map((v) => (
                <div key={v.id} className="px-3 py-1.5 flex items-center justify-between gap-2">
                  <div>
                    <strong className="font-mono-num text-slate-900">{v.vehicleNo}</strong> ·{' '}
                    {v.transporterName || '—'} · {v.defaultCapacityMt} MT
                    {v.maxBags > 0 ? ` / ${v.maxBags} bags` : ''} ·{' '}
                    {v.freightRate > 0
                      ? v.freightMode === 'PER_BAG'
                        ? `₹${v.freightRate}/50kg (25kg ₹${(v.freightRate / 2).toFixed(1).replace(/\.0$/, '')})`
                        : `₹${v.freightRate} (${v.freightMode})`
                      : ''}
                  </div>
                  <button
                    type="button"
                    onClick={() =>
                      onUpdateOpsConfig((prev) => ({
                        ...prev,
                        vehicleDirectory: prev.vehicleDirectory.filter((x) => x.id !== v.id),
                      }))
                    }
                    className="text-slate-400 hover:text-red-600"
                  >
                    <Trash2 className="w-3.5 h-3.5" />
                  </button>
                </div>
              ))}
            </div>
          </div>

          {/* FG Substitute Rules */}
          <div className="bg-white border border-slate-200 rounded-lg p-4 space-y-3">
            <h2 className="font-semibold text-slate-900 flex items-center gap-1.5 border-b border-slate-100 pb-2">
              <ArrowRightLeft className="w-4 h-4 text-blue-700" />
              FG Short-Stock Substitute SKU Rules
            </h2>
            <div className="grid grid-cols-1 sm:grid-cols-12 gap-2">
              <input
                list="ops-sku-list"
                value={subSrcSku}
                onChange={(e) => setSubSrcSku(e.target.value)}
                placeholder="Short SKU"
                className="sm:col-span-4 px-2 py-1.5 border border-slate-300 rounded font-mono-num"
              />
              <input
                list="ops-sku-list"
                value={subAltSku}
                onChange={(e) => setSubAltSku(e.target.value)}
                placeholder="Alternate SKU"
                className="sm:col-span-4 px-2 py-1.5 border border-slate-300 rounded font-mono-num"
              />
              <input
                type="text"
                value={subNote}
                onChange={(e) => setSubNote(e.target.value)}
                placeholder="Note"
                className="sm:col-span-2 px-2 py-1.5 border border-slate-300 rounded"
              />
              <button
                type="button"
                disabled={!subSrcSku.trim() || !subAltSku.trim()}
                onClick={() => {
                  const src = subSrcSku.trim().toUpperCase();
                  const alt = subAltSku.trim().toUpperCase();
                  onUpdateOpsConfig((prev) => ({
                    ...prev,
                    skuSubstitutes: [
                      {
                        id: `sub_${Date.now()}`,
                        materialCode: src,
                        altMaterialCode: alt,
                        altDescription: resolveSkuDesc(alt),
                        note: subNote.trim() || 'Approved Substitute',
                      },
                      ...prev.skuSubstitutes,
                    ],
                  }));
                  setSubSrcSku('');
                  setSubAltSku('');
                  setSubNote('');
                }}
                className="sm:col-span-2 px-2.5 py-1.5 font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded disabled:opacity-45"
              >
                Add
              </button>
            </div>
            <div className="max-h-32 overflow-y-auto border border-slate-200 rounded divide-y divide-slate-100">
              {opsConfig.skuSubstitutes.map((s) => (
                <div key={s.id} className="px-3 py-1.5 flex items-center justify-between">
                  <div>
                    <strong className="font-mono-num">{s.materialCode}</strong> →{' '}
                    <strong className="font-mono-num text-blue-700">{s.altMaterialCode}</strong> (
                    {s.altDescription})
                  </div>
                  <button
                    type="button"
                    onClick={() =>
                      onUpdateOpsConfig((prev) => ({
                        ...prev,
                        skuSubstitutes: prev.skuSubstitutes.filter((x) => x.id !== s.id),
                      }))
                    }
                    className="text-slate-400 hover:text-red-600"
                  >
                    <Trash2 className="w-3.5 h-3.5" />
                  </button>
                </div>
              ))}
            </div>
          </div>

          {/* SLoc / Godown Mapping */}
          <div className="bg-white border border-slate-200 rounded-lg p-4 space-y-3">
            <h2 className="font-semibold text-slate-900 border-b border-slate-100 pb-2">
              Material Storage Location (SLoc / Godown) Tags for SAP &amp; Loaders
            </h2>
            <div className="grid grid-cols-1 sm:grid-cols-12 gap-2">
              <input
                list="ops-sku-list"
                value={slocSku}
                onChange={(e) => setSlocSku(e.target.value)}
                placeholder="Material Code"
                className="sm:col-span-6 px-2.5 py-1.5 border border-slate-300 rounded font-mono-num"
              />
              <input
                type="text"
                value={slocCode}
                onChange={(e) => setSlocCode(e.target.value.toUpperCase())}
                placeholder="FG01 / FG02 / MINERAL"
                className="sm:col-span-4 px-2.5 py-1.5 border border-slate-300 rounded font-mono-num uppercase"
              />
              <button
                type="button"
                disabled={!slocSku.trim() || !slocCode.trim()}
                onClick={() => {
                  const sku = slocSku.trim().toUpperCase();
                  const loc = slocCode.trim().toUpperCase();
                  onUpdateOpsConfig((prev) => ({
                    ...prev,
                    materialSlocs: { ...prev.materialSlocs, [sku]: loc },
                  }));
                  setSlocSku('');
                }}
                className="sm:col-span-2 px-2.5 py-1.5 font-semibold text-white bg-slate-800 hover:bg-slate-900 rounded disabled:opacity-45"
              >
                Set
              </button>
            </div>
            <div className="max-h-32 overflow-y-auto border border-slate-200 rounded divide-y divide-slate-100">
              {Object.entries(opsConfig.materialSlocs).map(([sku, loc]) => (
                <div key={sku} className="px-3 py-1.5 flex items-center justify-between">
                  <span className="font-mono-num">
                    <strong>{sku}</strong> → <span className="text-blue-700 font-bold">{loc}</span>
                  </span>
                  <button
                    type="button"
                    onClick={() =>
                      onUpdateOpsConfig((prev) => {
                        const next = { ...prev.materialSlocs };
                        delete next[sku];
                        return { ...prev, materialSlocs: next };
                      })
                    }
                    className="text-slate-400 hover:text-red-600"
                  >
                    <Trash2 className="w-3.5 h-3.5" />
                  </button>
                </div>
              ))}
            </div>
          </div>
        </div>
      )}

      {/* =========================================================
          SUB-TAB 5: SHIFT ACTIVITY LOG & HANDOVER SUMMARY
         ========================================================= */}
      {subTab === 'shift_eod' && (
        <div className="bg-white border border-slate-200 rounded-lg p-4 space-y-3 text-xs">
          <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-100 pb-2.5">
            <div>
              <h2 className="font-semibold text-slate-900 flex items-center gap-1.5">
                <Activity className="w-4 h-4 text-blue-700" />
                Shift Activity Log &amp; Handover Summary ({opsConfig.activityLog.length} events)
              </h2>
            </div>
            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={() =>
                  void copyTextToClipboard(
                    buildShiftHandoverText({
                      archive,
                      cleanedData,
                      demandMeta,
                      productionReceipts: opsConfig.productionReceipts,
                      millPipeline: opsConfig.millPipeline,
                      activityLog: opsConfig.activityLog,
                      defaultBagWeightKg,
                    }),
                    'Shift Handover Summary'
                  )
                }
                className="inline-flex items-center gap-1.5 px-3 py-1.5 font-semibold text-white bg-emerald-700 hover:bg-emerald-800 rounded-md"
              >
                <Copy className="w-3.5 h-3.5" />
                Copy Shift Handover WhatsApp
              </button>
              <button
                type="button"
                onClick={onOpenEodWizard}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 font-semibold text-blue-700 bg-blue-50 border border-blue-200 hover:bg-blue-100 rounded-md"
              >
                Open EOD Closing Wizard
              </button>
            </div>
          </div>

          {opsConfig.activityLog.length === 0 ? (
            <div className="text-slate-500 p-4 border border-dashed border-slate-200 rounded text-center">
              Har naye demand, OBD punch, mill production, stage update ya split ka live timeline yahan
              dikhega.
            </div>
          ) : (
            <div className="max-h-96 overflow-y-auto border border-slate-200 rounded divide-y divide-slate-100">
              {opsConfig.activityLog.map((ev) => (
                <div key={ev.id} className="px-3.5 py-2 flex items-center justify-between gap-3">
                  <div>
                    <span className="font-semibold text-slate-900">{ev.title}</span>{' '}
                    <span className="text-slate-600">— {ev.detail}</span>
                  </div>
                  <span className="font-mono-num text-[11px] text-slate-400 shrink-0">
                    {formatDisplayDateTime(ev.timestampIso)}
                  </span>
                </div>
              ))}
            </div>
          )}
        </div>
      )}
    </div>
  );
});
