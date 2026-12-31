import React, { useEffect, useMemo, useState } from 'react';
import {
  Activity,
  AlertTriangle,
  BarChart3,
  Calendar,
  CheckCircle2,
  Clock,
  Copy,
  FileSpreadsheet,
  FileText,
  Gauge,
  GitMerge,
  Layers,
  Search,
  ShieldAlert,
  ShieldCheck,
  Timer,
  TrendingUp,
  Truck,
  Users,
} from 'lucide-react';
import {
  AdjacentRoutePair,
  AgencyRule,
  ArchiveRecord,
  CleanedOrderRow,
  DemandLogisticsMeta,
  FgDeductionMode,
  FgProductionReceipt,
  FgStockItem,
  MillPipelineBatch,
  PartyRouteMasterEntry,
  PersistedSapBillingRecoSnapshot,
  QuickPlanMode,
  RouteFreightRateCard,
  SapBillingPlantSyncItem,
  ToastNotice,
  VehicleDirectoryEntry,
  WorkspaceBrandingConfig,
} from '../types/demand';
import { DetailedMisAndRecoPanel } from './DetailedMisAndRecoPanel';
import {
  buildBossEveningScorecard,
  buildDeadFreightAuditReport,
  buildPartyFillRateScoreboard,
  buildStaleOrderRiskRadar,
  buildTruckTatDetentionReport,
  downloadBossScorecardPdf,
  formatBossEveningWhatsAppText,
} from '../utils/opsRadarEngine';
import {
  exportBossScorecardExcel,
  exportDeadFreightAuditExcel,
  exportPartyFillRateExcel,
  exportStaleOrderRiskExcel,
  exportTruckTatExcel,
} from '../utils/opsRadarExport';
import { formatDisplayDate, localDateIso } from '../utils/demandEngine';
import { copyTextToClipboard } from '../utils/clipboard';

export type OpsRadarSubTab =
  | 'boss_scorecard'
  | 'detailed_mis'
  | 'full_reco_360'
  | 'party_fill_rate'
  | 'dead_freight'
  | 'tat_detention'
  | 'stale_so';

interface OpsRadarReportsViewProps {
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  demandMeta: Record<string, DemandLogisticsMeta>;
  fgStock: FgStockItem[];
  openingFgStock: FgStockItem[];
  productionReceipts: FgProductionReceipt[];
  millPipeline: MillPipelineBatch[];
  vehicleDirectory: VehicleDirectoryEntry[];
  adjacentRoutePairs: AdjacentRoutePair[];
  agencyRules: Record<string, AgencyRule>;
  routeRateCards: RouteFreightRateCard[];
  materialSlocs: Record<string, string>;
  fgDeductionMode: FgDeductionMode;
  fgBaselineAt: string;
  defaultBagWeightKg: number;
  branding: WorkspaceBrandingConfig;
  initialSubTab?: OpsRadarSubTab;
  partyRouteMaster?: PartyRouteMasterEntry[];
  sapRecoSnapshot?: PersistedSapBillingRecoSnapshot | null;
  sapKeepDemandKeys?: string[];
  onOpenVl06oReco?: () => void;
  onOpenMasterSheet?: () => void;
  onOpenRemainingBalance?: () => void;
  onSyncSapPlants?: (items: SapBillingPlantSyncItem[]) => void;
  onLoadDemand: (demandId: string) => void;
  onLoadQuickInputWithDraft: (draft: {
    tokensText: string;
    vehicleNo?: string;
    routeFilter?: string;
    planMode?: QuickPlanMode;
    posCode?: string;
  }) => void;
  onGoToQuickInput: () => void;
  onToast: (tone: ToastNotice['type'], title: string, message?: string) => void;
}

const SUB_TABS: Array<{
  id: OpsRadarSubTab;
  label: string;
  shortHint: string;
  icon: React.ComponentType<{ className?: string }>;
}> = [
  {
    id: 'boss_scorecard',
    label: 'Boss Evening Scorecard',
    shortHint: 'WhatsApp & A4 PDF',
    icon: BarChart3,
  },
  {
    id: 'detailed_mis',
    label: 'Detailed MIS (6 Views)',
    shortHint: 'Salesman · Mgr · Plant · SKU',
    icon: Layers,
  },
  {
    id: 'full_reco_360',
    label: '360° Full Reco',
    shortHint: 'Zero-Gap Audit',
    icon: ShieldCheck,
  },
  {
    id: 'party_fill_rate',
    label: 'Party Fill-Rate & Cut-Loss',
    shortHint: 'Service Scoreboard',
    icon: Users,
  },
  {
    id: 'dead_freight',
    label: 'Dead-Freight & Merge Audit',
    shortHint: 'Under-Load & Route Leak',
    icon: Gauge,
  },
  {
    id: 'tat_detention',
    label: 'Truck TAT & Detention',
    shortHint: 'Yard Clock & SLOC Delays',
    icon: Timer,
  },
  {
    id: 'stale_so',
    label: 'Stale SO Expiry Radar',
    shortHint: 'Old Pending + Ready FG',
    icon: Clock,
  },
];

export const OpsRadarReportsView: React.FC<OpsRadarReportsViewProps> = React.memo(({
  cleanedData,
  archive,
  demandMeta,
  fgStock,
  openingFgStock,
  productionReceipts,
  millPipeline,
  vehicleDirectory,
  adjacentRoutePairs,
  agencyRules,
  routeRateCards,
  materialSlocs,
  fgDeductionMode,
  fgBaselineAt,
  defaultBagWeightKg,
  branding,
  initialSubTab,
  partyRouteMaster = [],
  sapRecoSnapshot = null,
  sapKeepDemandKeys,
  onOpenVl06oReco,
  onOpenMasterSheet,
  onOpenRemainingBalance,
  onSyncSapPlants,
  onLoadDemand,
  onLoadQuickInputWithDraft,
  onGoToQuickInput,
  onToast,
}) => {
  const [subTab, setSubTab] = useState<OpsRadarSubTab>(initialSubTab || 'boss_scorecard');

  useEffect(() => {
    if (initialSubTab) {
      setSubTab(initialSubTab);
    }
  }, [initialSubTab]);

  // 1. Boss Evening Scorecard filters
  const [bossDateIso, setBossDateIso] = useState<string>(() => localDateIso());

  // 2. Party Fill-Rate filters
  const [partySearch, setPartySearch] = useState('');
  const [partyTierFilter, setPartyTierFilter] = useState<'ALL' | 'CRITICAL' | 'WATCH' | 'HEALTHY'>('ALL');

  // 3. Dead-Freight filters
  const [dfRange, setDfRange] = useState<'TODAY' | '7D' | '30D' | 'ALL'>('ALL');
  const [dfThreshold, setDfThreshold] = useState<number>(85);
  const [dfSearch, setDfSearch] = useState('');

  // 4. TAT & Detention filters
  const [tatRange, setTatRange] = useState<'TODAY' | '7D' | 'ALL'>('ALL');
  const [tatBandFilter, setTatBandFilter] = useState<'ALL' | 'CRITICAL' | 'ACTIVE'>('ALL');
  const [tatSearch, setTatSearch] = useState('');

  // 5. Stale SO filters
  const [staleMinDays, setStaleMinDays] = useState<number>(3);
  const [staleFgFilter, setStaleFgFilter] = useState<'ALL' | 'READY' | 'SHORT'>('ALL');
  const [staleRouteFilter, setStaleRouteFilter] = useState<string>('ALL');
  const [staleSearch, setStaleSearch] = useState('');

  const partyReport = useMemo(
    () =>
      buildPartyFillRateScoreboard({
        cleanedData,
        archive,
        agencyRules,
      }),
    [cleanedData, archive, agencyRules]
  );

  const deadFreightReport = useMemo(
    () =>
      buildDeadFreightAuditReport({
        archive,
        demandMeta,
        vehicleDirectory,
        adjacentRoutePairs,
        defaultBagWeightKg,
        dateRange: dfRange,
        thresholdPct: dfThreshold,
      }),
    [archive, demandMeta, vehicleDirectory, adjacentRoutePairs, defaultBagWeightKg, dfRange, dfThreshold]
  );

  const tatReport = useMemo(
    () =>
      buildTruckTatDetentionReport({
        archive,
        demandMeta,
        vehicleDirectory,
        materialSlocs,
        defaultBagWeightKg,
        dateFilter: tatRange,
      }),
    [archive, demandMeta, vehicleDirectory, materialSlocs, defaultBagWeightKg, tatRange]
  );

  const staleReport = useMemo(
    () =>
      buildStaleOrderRiskRadar({
        cleanedData,
        archive,
        fgStock,
        openingFgStock,
        productionReceipts,
        millPipeline,
        fgDeductionMode,
        fgBaselineAt,
        materialSlocs,
        defaultBagWeightKg,
        minAgeDays: staleMinDays,
      }),
    [
      cleanedData,
      archive,
      fgStock,
      openingFgStock,
      productionReceipts,
      millPipeline,
      fgDeductionMode,
      fgBaselineAt,
      materialSlocs,
      defaultBagWeightKg,
      staleMinDays,
    ]
  );

  const bossCard = useMemo(
    () =>
      subTab === 'boss_scorecard'
        ? buildBossEveningScorecard({
            dateIso: bossDateIso,
            cleanedData,
            archive,
            demandMeta,
            fgStock,
            openingFgStock,
            productionReceipts,
            millPipeline,
            vehicleDirectory,
            routeRateCards,
            materialSlocs,
            fgDeductionMode,
            fgBaselineAt,
            defaultBagWeightKg,
          })
        : null,
    [
      subTab,
      bossDateIso,
      cleanedData,
      archive,
      demandMeta,
      fgStock,
      openingFgStock,
      productionReceipts,
      millPipeline,
      vehicleDirectory,
      routeRateCards,
      materialSlocs,
      fgDeductionMode,
      fgBaselineAt,
      defaultBagWeightKg,
    ]
  );

  // Filtered views
  const filteredPartyRows = useMemo(() => {
    const q = partySearch.trim().toLowerCase();
    return partyReport.rows.filter((r) => {
      if (partyTierFilter !== 'ALL' && r.serviceTier !== partyTierFilter) return false;
      if (!q) return true;
      return (
        r.partyName.toLowerCase().includes(q) ||
        r.drCode.toLowerCase().includes(q) ||
        r.agNo.toLowerCase().includes(q) ||
        r.routes.join(' ').toLowerCase().includes(q) ||
        r.topCutReason.toLowerCase().includes(q)
      );
    });
  }, [partyReport.rows, partySearch, partyTierFilter]);

  const filteredDeadFreightRows = useMemo(() => {
    const q = dfSearch.trim().toLowerCase();
    return deadFreightReport.rows.filter((r) => {
      if (!q) return true;
      return (
        r.demandId.toLowerCase().includes(q) ||
        r.vehicleNo.toLowerCase().includes(q) ||
        r.route.toLowerCase().includes(q) ||
        r.transporterName.toLowerCase().includes(q)
      );
    });
  }, [deadFreightReport.rows, dfSearch]);

  const filteredTatRows = useMemo(() => {
    const q = tatSearch.trim().toLowerCase();
    return tatReport.rows.filter((r) => {
      if (tatBandFilter === 'CRITICAL' && r.tatBand !== 'CRITICAL') return false;
      if (tatBandFilter === 'ACTIVE' && r.isCompleted) return false;
      if (!q) return true;
      return (
        r.demandId.toLowerCase().includes(q) ||
        r.vehicleNo.toLowerCase().includes(q) ||
        r.route.toLowerCase().includes(q) ||
        r.transporterName.toLowerCase().includes(q)
      );
    });
  }, [tatReport.rows, tatBandFilter, tatSearch]);

  const filteredStaleRows = useMemo(() => {
    const q = staleSearch.trim().toLowerCase();
    return staleReport.rows.filter((r) => {
      if (staleRouteFilter !== 'ALL' && r.route !== staleRouteFilter) return false;
      if (staleFgFilter === 'READY' && r.fgStatus !== 'READY') return false;
      if (staleFgFilter === 'SHORT' && r.fgStatus !== 'SHORT' && r.fgStatus !== 'PARTIAL_FG') return false;
      if (!q) return true;
      return (
        r.partyName.toLowerCase().includes(q) ||
        r.drCode.toLowerCase().includes(q) ||
        r.agNo.toLowerCase().includes(q) ||
        r.salesOrder.toLowerCase().includes(q) ||
        r.productDescription.toLowerCase().includes(q) ||
        r.materialCode.toLowerCase().includes(q) ||
        r.route.toLowerCase().includes(q)
      );
    });
  }, [staleReport.rows, staleRouteFilter, staleFgFilter, staleSearch]);

  const staleReadyTokensForSelectedRoute = useMemo(() => {
    const set = new Set<string>();
    for (const r of filteredStaleRows) {
      if ((r.fgStatus === 'READY' || r.fgStatus === 'NO_FG_MASTER') && !r.creditBlock && r.quickToken) {
        set.add(r.quickToken);
      }
      if (set.size >= 12) break;
    }
    return Array.from(set);
  }, [filteredStaleRows]);

  const setQuickDatePreset = (offsetDays: number) => {
    const d = new Date();
    d.setDate(d.getDate() + offsetDays);
    const yyyy = d.getFullYear();
    const mm = String(d.getMonth() + 1).padStart(2, '0');
    const dd = String(d.getDate()).padStart(2, '0');
    setBossDateIso(`${yyyy}-${mm}-${dd}`);
  };

  const handleCopyBossWhatsApp = () => {
    if (!bossCard) return;
    const text = formatBossEveningWhatsAppText(bossCard, branding);
    void copyTextToClipboard(text, 'Boss Evening Scorecard (WhatsApp)');
  };

  const handleDownloadBossPdf = () => {
    if (!bossCard) return;
    downloadBossScorecardPdf(bossCard, branding);
    onToast('success', 'Boss Scorecard PDF Downloaded', `Saved Boss_Evening_Scorecard_${bossCard.dateIso}.pdf`);
  };

  const handleLoadStaleIntoQuickInput = () => {
    if (staleReadyTokensForSelectedRoute.length === 0) {
      onToast(
        'info',
        'No Ready Stale Orders Found',
        'Current filter mein koi unblocked ready stale order nahi mila.'
      );
      return;
    }
    onLoadQuickInputWithDraft({
      tokensText: staleReadyTokensForSelectedRoute.join(' '),
      routeFilter: staleRouteFilter !== 'ALL' ? staleRouteFilter : undefined,
    });
  };

  const isWorkspaceEmpty =
    cleanedData.length === 0 &&
    archive.length === 0 &&
    !(sapRecoSnapshot && (subTab === 'detailed_mis' || subTab === 'full_reco_360'));

  return (
    <div className="space-y-4">
      {/* Header & Sub-Tab Bar */}
      <div className="bg-white border border-slate-200 rounded-lg p-3.5 sm:p-4">
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div>
            <div className="flex items-center gap-2">
              <TrendingUp className="w-4 h-4 text-slate-800" />
              <h2 className="text-base font-bold text-slate-900 tracking-tight">
                Ops Radar &amp; Management Reports
              </h2>
            </div>
            <p className="text-xs text-slate-500 mt-0.5">
              Executive scorecard · party service fill-rate · dead-freight leak · yard turnaround · stale order expiry radar
            </p>
          </div>
          <div className="flex flex-wrap items-center gap-2 text-xs text-slate-600 font-mono-num">
            <span>Demands: <strong className="text-slate-900">{deadFreightReport.totalDemandsAudited}</strong></span>
            <span className="text-slate-300">·</span>
            <span>Parties: <strong className="text-slate-900">{partyReport.totalParties}</strong></span>
            <span className="text-slate-300">·</span>
            <span>Stale Lines: <strong className={staleReport.totalStaleLines > 0 ? 'text-rose-700' : 'text-slate-900'}>{staleReport.totalStaleLines}</strong></span>
          </div>
        </div>

        {/* 7 Report Sub-Tabs */}
        <div className="mt-3 pt-3 border-t border-slate-200 flex flex-wrap gap-1.5">
          {SUB_TABS.map((tab) => {
            const Icon = tab.icon;
            const active = subTab === tab.id;
            let countText = '';
            if (tab.id === 'party_fill_rate' && partyReport.criticalCount > 0) {
              countText = `${partyReport.criticalCount} Crit`;
            } else if (tab.id === 'dead_freight' && deadFreightReport.underLoadedCount > 0) {
              countText = `${deadFreightReport.underLoadedCount} Low`;
            } else if (tab.id === 'tat_detention' && tatReport.criticalDetentionCount > 0) {
              countText = `${tatReport.criticalDetentionCount} Slow`;
            } else if (tab.id === 'stale_so' && staleReport.totalStaleLines > 0) {
              countText = `${staleReport.totalStaleLines}`;
            }

            return (
              <button
                key={tab.id}
                type="button"
                onClick={() => setSubTab(tab.id)}
                className={`px-3 py-2 rounded-md border text-left transition-colors flex items-center gap-2 ${
                  active
                    ? 'bg-slate-900 text-white border-slate-900'
                    : 'bg-slate-50 text-slate-700 border-slate-200 hover:bg-slate-100'
                }`}
              >
                <Icon className={`w-3.5 h-3.5 shrink-0 ${active ? 'text-white' : 'text-slate-500'}`} />
                <span className="text-xs font-semibold whitespace-nowrap">{tab.label}</span>
                {countText && (
                  <span
                    className={`text-[10px] font-mono-num font-bold px-1.5 py-0.5 rounded ${
                      active
                        ? 'bg-slate-700 text-slate-100'
                        : 'bg-rose-50 text-rose-700 border border-rose-200'
                    }`}
                  >
                    {countText}
                  </span>
                )}
              </button>
            );
          })}
        </div>
      </div>

      {isWorkspaceEmpty ? (
        <div className="bg-white border border-slate-200 rounded-lg p-10 text-center">
          <Activity className="w-8 h-8 text-slate-400 mx-auto mb-2" />
          <div className="text-sm font-bold text-slate-900">No Dispatch or Order Data Yet</div>
          <p className="text-xs text-slate-500 mt-1 max-w-md mx-auto">
            SAP pending orders import karein ya Quick Input se truck demand create karein, uske baad saari management reports yahan automatic generate hongi.
          </p>
          <button
            type="button"
            onClick={onGoToQuickInput}
            className="mt-4 px-4 py-2 rounded-md bg-slate-900 hover:bg-slate-800 text-white text-xs font-semibold"
          >
            Go to Quick Input
          </button>
        </div>
      ) : (
        <>
          {/* =========================================================
              1. BOSS / PLANT HEAD EVENING SCORECARD
             ========================================================= */}
          {subTab === 'boss_scorecard' && bossCard && (
            <div className="space-y-4">
              {/* Controls Strip */}
              <div className="bg-white border border-slate-200 rounded-lg p-3.5 flex flex-wrap items-center justify-between gap-3">
                <div className="flex flex-wrap items-center gap-2">
                  <Calendar className="w-4 h-4 text-slate-500" />
                  <span className="text-xs font-semibold text-slate-700">Report Date:</span>
                  <input
                    type="date"
                    value={bossDateIso}
                    onChange={(e) => setBossDateIso(e.target.value || localDateIso())}
                    className="border border-slate-300 rounded px-2 py-1 text-xs font-mono-num text-slate-800"
                  />
                  <button
                    type="button"
                    onClick={() => setQuickDatePreset(0)}
                    className={`px-2.5 py-1 rounded text-xs font-semibold border ${
                      bossDateIso === localDateIso()
                        ? 'bg-slate-900 text-white border-slate-900'
                        : 'bg-white text-slate-700 border-slate-200 hover:bg-slate-50'
                    }`}
                  >
                    Today
                  </button>
                  <button
                    type="button"
                    onClick={() => setQuickDatePreset(-1)}
                    className="px-2.5 py-1 rounded text-xs font-semibold border bg-white text-slate-700 border-slate-200 hover:bg-slate-50"
                  >
                    Yesterday
                  </button>
                  <span className="text-xs text-slate-500 font-mono-num ml-1">
                    {formatDisplayDate(bossDateIso)}
                  </span>
                </div>

                <div className="flex flex-wrap items-center gap-2">
                  <button
                    type="button"
                    onClick={handleCopyBossWhatsApp}
                    className="px-3 py-1.5 rounded-md bg-emerald-700 hover:bg-emerald-800 text-white text-xs font-semibold inline-flex items-center gap-1.5"
                  >
                    <Copy className="w-3.5 h-3.5" />
                    Copy Boss WhatsApp
                  </button>
                  <button
                    type="button"
                    onClick={handleDownloadBossPdf}
                    className="px-3 py-1.5 rounded-md bg-slate-900 hover:bg-slate-800 text-white text-xs font-semibold inline-flex items-center gap-1.5"
                  >
                    <FileText className="w-3.5 h-3.5" />
                    Download A4 PDF
                  </button>
                  <button
                    type="button"
                    onClick={() => exportBossScorecardExcel(bossCard)}
                    className="px-3 py-1.5 rounded-md bg-white hover:bg-slate-50 text-slate-700 border border-slate-300 text-xs font-semibold inline-flex items-center gap-1.5"
                  >
                    <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-700" />
                    Export .xlsx
                  </button>
                </div>
              </div>

              {/* 4 KPI Strip */}
              <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
                <div className="bg-white border border-slate-200 rounded-lg p-3.5">
                  <div className="text-[11px] font-medium text-slate-500 uppercase tracking-wide">
                    Trucks Planned
                  </div>
                  <div className="mt-1 text-2xl font-bold text-slate-900 font-mono-num">
                    {bossCard.totalDemands}
                  </div>
                  <div className="mt-1 text-xs text-slate-500 font-mono-num">
                    {bossCard.billedObdDemands} Billed OBD · {bossCard.pendingObdDemands} Open
                    {bossCard.holdPostponedDemands > 0 ? ` · ${bossCard.holdPostponedDemands} Hold` : ''}
                  </div>
                </div>

                <div className="bg-white border border-slate-200 rounded-lg p-3.5">
                  <div className="text-[11px] font-medium text-slate-500 uppercase tracking-wide">
                    Planned Load
                  </div>
                  <div className="mt-1 text-2xl font-bold text-slate-900 font-mono-num">
                    {bossCard.plannedMt.toFixed(2)} <span className="text-sm font-semibold text-slate-500">MT</span>
                  </div>
                  <div className="mt-1 text-xs text-slate-500 font-mono-num">
                    {bossCard.plannedBags.toLocaleString('en-IN')} Bags
                  </div>
                </div>

                <div className="bg-white border border-slate-200 rounded-lg p-3.5">
                  <div className="text-[11px] font-medium text-slate-500 uppercase tracking-wide">
                    VL06O Billed
                  </div>
                  <div className="mt-1 text-2xl font-bold text-emerald-700 font-mono-num">
                    {bossCard.billedMt.toFixed(2)} <span className="text-sm font-semibold text-emerald-600">MT</span>
                  </div>
                  <div className="mt-1 text-xs text-slate-500 font-mono-num">
                    {bossCard.billedBags.toLocaleString('en-IN')} Bags dispatched
                  </div>
                </div>

                <div className="bg-white border border-slate-200 rounded-lg p-3.5">
                  <div className="text-[11px] font-medium text-slate-500 uppercase tracking-wide">
                    Freight Spend
                  </div>
                  <div className="mt-1 text-2xl font-bold text-slate-900 font-mono-num">
                    ₹{bossCard.totalFreightSpend.toLocaleString('en-IN')}
                  </div>
                  <div className="mt-1 text-xs text-slate-500 font-mono-num">
                    {bossCard.avgFreightPerMt > 0
                      ? `Avg ₹${bossCard.avgFreightPerMt}/MT${
                          bossCard.benchmarkDiffPct !== null
                            ? ` · ${bossCard.benchmarkDiffPct > 0 ? '+' : ''}${bossCard.benchmarkDiffPct}% vs Card`
                            : ''
                        }`
                      : 'Enter freight in Freight Ledger'}
                  </div>
                </div>
              </div>

              {/* Executive Risk Strip */}
              <div className="bg-amber-50/70 border border-amber-200 rounded-lg p-3.5 flex flex-wrap items-center justify-between gap-3">
                <div className="flex items-center gap-2 text-amber-900">
                  <AlertTriangle className="w-4 h-4 text-amber-700 shrink-0" />
                  <span className="text-xs font-bold">Executive Risk Radar:</span>
                  <span className="text-xs font-mono-num">
                    Under-Load Trucks: <strong>{bossCard.deadFreightTruckCount}</strong> (~₹
                    {bossCard.deadFreightLeakRupees.toLocaleString('en-IN')} waste)
                    {' · '}
                    Critical TAT (&gt;3h): <strong>{bossCard.criticalDetentionCount}</strong>
                    {' · '}
                    Stale Pending SOs (3+d): <strong>{bossCard.staleOrderLinesCount}</strong> lines (
                    {bossCard.staleBagsCount.toLocaleString('en-IN')}b)
                  </span>
                </div>
                <div className="flex items-center gap-2 text-xs">
                  {bossCard.deadFreightTruckCount > 0 && (
                    <button
                      type="button"
                      onClick={() => setSubTab('dead_freight')}
                      className="text-amber-900 underline font-semibold hover:text-amber-700"
                    >
                      Inspect Dead-Freight
                    </button>
                  )}
                  {bossCard.staleOrderLinesCount > 0 && (
                    <button
                      type="button"
                      onClick={() => setSubTab('stale_so')}
                      className="text-amber-900 underline font-semibold hover:text-amber-700"
                    >
                      Inspect Stale SOs
                    </button>
                  )}
                </div>
              </div>

              {/* Route Breakdown + Mill Priority Split */}
              <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
                <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
                  <div className="px-4 py-2.5 bg-slate-50 border-b border-slate-200 flex items-center justify-between">
                    <span className="text-xs font-bold text-slate-800">Route-Wise Dispatch Split</span>
                    <span className="text-[11px] text-slate-500 font-mono-num">
                      {bossCard.routeBreakdown.length} Routes
                    </span>
                  </div>
                  <div className="overflow-x-auto">
                    <table className="w-full text-xs">
                      <thead className="bg-slate-50/60 text-slate-500 border-b border-slate-200">
                        <tr>
                          <th className="text-left px-3 py-2 font-semibold">Route</th>
                          <th className="text-right px-3 py-2 font-semibold">Trucks</th>
                          <th className="text-right px-3 py-2 font-semibold">Bags</th>
                          <th className="text-right px-3 py-2 font-semibold">MT</th>
                          <th className="text-right px-3 py-2 font-semibold">Freight (₹)</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-100">
                        {bossCard.routeBreakdown.length === 0 ? (
                          <tr>
                            <td colSpan={5} className="px-3 py-6 text-center text-slate-400">
                              Is date par koi archived demand record nahi mila.
                            </td>
                          </tr>
                        ) : (
                          bossCard.routeBreakdown.map((rt) => (
                            <tr key={rt.route} className="hover:bg-slate-50">
                              <td className="px-3 py-2 font-semibold text-slate-800">{rt.route}</td>
                              <td className="px-3 py-2 text-right font-mono-num">{rt.trucks}</td>
                              <td className="px-3 py-2 text-right font-mono-num">
                                {rt.bags.toLocaleString('en-IN')}
                              </td>
                              <td className="px-3 py-2 text-right font-mono-num font-semibold">
                                {rt.mt.toFixed(2)}
                              </td>
                              <td className="px-3 py-2 text-right font-mono-num text-slate-600">
                                {rt.freight > 0 ? `₹${rt.freight.toLocaleString('en-IN')}` : '—'}
                              </td>
                            </tr>
                          ))
                        )}
                      </tbody>
                    </table>
                  </div>
                </div>

                <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
                  <div className="px-4 py-2.5 bg-slate-50 border-b border-slate-200 flex items-center justify-between">
                    <span className="text-xs font-bold text-slate-800">
                      Tomorrow Mill Packing Priority (Short FG SKUs)
                    </span>
                    <span className="text-[11px] text-slate-500 font-mono-num">
                      Top {bossCard.topShortFgSkus.length}
                    </span>
                  </div>
                  <div className="overflow-x-auto">
                    <table className="w-full text-xs">
                      <thead className="bg-slate-50/60 text-slate-500 border-b border-slate-200">
                        <tr>
                          <th className="text-left px-3 py-2 font-semibold">Product Description</th>
                          <th className="text-right px-3 py-2 font-semibold">Ready FG</th>
                          <th className="text-right px-3 py-2 font-semibold">Pending</th>
                          <th className="text-right px-3 py-2 font-semibold">Short</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-100">
                        {bossCard.topShortFgSkus.length === 0 ? (
                          <tr>
                            <td colSpan={4} className="px-3 py-6 text-center text-slate-400">
                              Koi FG shortage nahi hai (ya FG stock sheet load nahi hui hai).
                            </td>
                          </tr>
                        ) : (
                          bossCard.topShortFgSkus.map((sk) => (
                            <tr key={sk.materialCode} className="hover:bg-slate-50">
                              <td className="px-3 py-2">
                                <div className="font-semibold text-slate-800">{sk.productDescription}</div>
                                <div className="text-[10px] text-slate-400 font-mono-num">{sk.materialCode}</div>
                              </td>
                              <td className="px-3 py-2 text-right font-mono-num">{sk.readyAvailable}</td>
                              <td className="px-3 py-2 text-right font-mono-num">{sk.pendingDemandAll}</td>
                              <td className="px-3 py-2 text-right font-mono-num font-bold text-rose-700">
                                -{sk.deficitBags}b
                              </td>
                            </tr>
                          ))
                        )}
                      </tbody>
                    </table>
                  </div>
                </div>
              </div>

              {/* Hold / Carry Forward List if any */}
              {bossCard.carryForwardTrucks.length > 0 && (
                <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
                  <div className="px-4 py-2.5 bg-slate-50 border-b border-slate-200 text-xs font-bold text-slate-800">
                    Hold / Carry-Forward Backlog ({bossCard.carryForwardTrucks.length})
                  </div>
                  <div className="divide-y divide-slate-100">
                    {bossCard.carryForwardTrucks.map((cf) => (
                      <div key={cf.demandId} className="px-4 py-2 flex flex-wrap items-center justify-between gap-2 text-xs">
                        <div className="flex items-center gap-2">
                          <span className="font-mono-num font-bold text-slate-900">{cf.demandId}</span>
                          <span className="text-slate-400">·</span>
                          <span className="font-semibold text-slate-700">{cf.vehicleNo}</span>
                          <span className="text-slate-400">·</span>
                          <span className="text-slate-600">{cf.route}</span>
                          <span className="text-slate-400">·</span>
                          <span className="font-mono-num">{cf.bags} Bags</span>
                          <span className="text-rose-700 font-medium">({cf.reason})</span>
                        </div>
                        <button
                          type="button"
                          onClick={() => onLoadDemand(cf.demandId)}
                          className="text-xs font-semibold text-blue-700 hover:underline"
                        >
                          Open Demand
                        </button>
                      </div>
                    ))}
                  </div>
                </div>
              )}
            </div>
          )}

          {/* =========================================================
              2. PARTY FILL-RATE & CUT-LOSS SCOREBOARD
             ========================================================= */}
          {subTab === 'party_fill_rate' && (
            <div className="space-y-4">
              {/* Summary Metrics */}
              <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
                <div className="bg-white border border-slate-200 rounded-lg p-3.5">
                  <div className="text-[11px] font-medium text-slate-500 uppercase">Overall Fill-Rate</div>
                  <div className="mt-1 text-2xl font-bold text-slate-900 font-mono-num">
                    {partyReport.overallFillRatePct}%
                  </div>
                  <div className="mt-1 text-xs text-slate-500 font-mono-num">
                    {partyReport.totalPlannedBags.toLocaleString('en-IN')} / {partyReport.totalOrderedBags.toLocaleString('en-IN')} Bags
                  </div>
                </div>
                <div className="bg-white border border-slate-200 rounded-lg p-3.5">
                  <div className="text-[11px] font-medium text-slate-500 uppercase">Critical Parties (&lt;70%)</div>
                  <div className="mt-1 text-2xl font-bold text-rose-700 font-mono-num">
                    {partyReport.criticalCount}
                  </div>
                  <div className="mt-1 text-xs text-slate-500">Immediate service attention</div>
                </div>
                <div className="bg-white border border-slate-200 rounded-lg p-3.5">
                  <div className="text-[11px] font-medium text-slate-500 uppercase">Watch Tier (70–89%)</div>
                  <div className="mt-1 text-2xl font-bold text-amber-700 font-mono-num">
                    {partyReport.watchCount}
                  </div>
                  <div className="mt-1 text-xs text-slate-500 font-mono-num">
                    Healthy (&ge;90%): {partyReport.healthyCount}
                  </div>
                </div>
                <div className="bg-white border border-slate-200 rounded-lg p-3.5">
                  <div className="text-[11px] font-medium text-slate-500 uppercase">Total Unfulfilled / Cut</div>
                  <div className="mt-1 text-2xl font-bold text-slate-900 font-mono-num">
                    {partyReport.totalCutBags.toLocaleString('en-IN')} <span className="text-sm font-medium text-slate-500">Bags</span>
                  </div>
                  <div className="mt-1 text-xs text-slate-500">Reduced qty + pending SOs</div>
                </div>
              </div>

              {/* Filter Toolbar */}
              <div className="bg-white border border-slate-200 rounded-lg p-3 flex flex-wrap items-center justify-between gap-2">
                <div className="flex flex-wrap items-center gap-2">
                  <div className="relative">
                    <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
                    <input
                      type="text"
                      value={partySearch}
                      onChange={(e) => setPartySearch(e.target.value)}
                      placeholder="Search Party, DR, AG, Route or Cut reason..."
                      className="pl-8 pr-3 py-1.5 border border-slate-300 rounded-md text-xs w-64"
                    />
                  </div>
                  <div className="flex items-center gap-1">
                    {(['ALL', 'CRITICAL', 'WATCH', 'HEALTHY'] as const).map((tier) => (
                      <button
                        key={tier}
                        type="button"
                        onClick={() => setPartyTierFilter(tier)}
                        className={`px-2.5 py-1 rounded text-xs font-semibold border ${
                          partyTierFilter === tier
                            ? 'bg-slate-900 text-white border-slate-900'
                            : 'bg-white text-slate-600 border-slate-200 hover:bg-slate-50'
                        }`}
                      >
                        {tier}
                      </button>
                    ))}
                  </div>
                </div>
                <button
                  type="button"
                  onClick={() => exportPartyFillRateExcel(partyReport)}
                  className="px-3 py-1.5 rounded-md border border-slate-300 bg-white hover:bg-slate-50 text-slate-700 text-xs font-semibold inline-flex items-center gap-1.5"
                >
                  <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-700" />
                  Export Scoreboard (.xlsx)
                </button>
              </div>

              {/* Party Fill-Rate Table */}
              <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
                <div className="overflow-x-auto">
                  <table className="w-full text-xs">
                    <thead className="bg-slate-50 text-slate-600 border-b border-slate-200">
                      <tr>
                        <th className="text-left px-3 py-2 font-semibold">Party / Dealer</th>
                        <th className="text-left px-3 py-2 font-semibold">Routes</th>
                        <th className="text-right px-3 py-2 font-semibold">Ordered Pool</th>
                        <th className="text-right px-3 py-2 font-semibold">Dispatched</th>
                        <th className="text-right px-3 py-2 font-semibold">Cut / Reduced</th>
                        <th className="text-right px-3 py-2 font-semibold">Open SO</th>
                        <th className="text-left px-3 py-2 font-semibold">Fill Rate</th>
                        <th className="text-left px-3 py-2 font-semibold">Main Cut / Block Reason</th>
                        <th className="text-right px-3 py-2 font-semibold">Action</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {filteredPartyRows.length === 0 ? (
                        <tr>
                          <td colSpan={9} className="px-4 py-8 text-center text-slate-400">
                            Koi matching party fill-rate record nahi mila.
                          </td>
                        </tr>
                      ) : (
                        filteredPartyRows.slice(0, 120).map((r) => (
                          <tr key={r.partyKey} className="hover:bg-slate-50">
                            <td className="px-3 py-2">
                              <div className="font-semibold text-slate-900">{r.partyName}</div>
                              <div className="text-[11px] text-slate-500 font-mono-num">
                                {r.drCode || '—'} · AG {r.agNo || '—'}
                                {r.ruleStatus !== 'NORMAL' ? ` · ${r.ruleStatus}` : ''}
                              </div>
                            </td>
                            <td className="px-3 py-2 text-slate-600 font-medium">
                              {r.routes.slice(0, 2).join(', ') || '—'}
                            </td>
                            <td className="px-3 py-2 text-right font-mono-num">{r.orderedBags}</td>
                            <td className="px-3 py-2 text-right font-mono-num font-semibold text-slate-900">
                              {r.plannedDispatchedBags}
                            </td>
                            <td className="px-3 py-2 text-right font-mono-num text-rose-700 font-semibold">
                              {r.reducedCutBags > 0 ? r.reducedCutBags : '—'}
                            </td>
                            <td className="px-3 py-2 text-right font-mono-num text-amber-700">
                              {r.pendingOpenBags > 0 ? r.pendingOpenBags : '—'}
                            </td>
                            <td className="px-3 py-2 min-w-[130px]">
                              <div className="flex items-center gap-2">
                                <div className="flex-1 h-1.5 bg-slate-100 rounded-full overflow-hidden">
                                  <div
                                    className={`h-full ${
                                      r.serviceTier === 'HEALTHY'
                                        ? 'bg-emerald-600'
                                        : r.serviceTier === 'WATCH'
                                        ? 'bg-amber-500'
                                        : 'bg-rose-600'
                                    }`}
                                    style={{ width: `${Math.max(4, r.fillRatePct)}%` }}
                                  />
                                </div>
                                <span
                                  className={`text-[11px] font-mono-num font-bold w-9 text-right ${
                                    r.serviceTier === 'HEALTHY'
                                      ? 'text-emerald-700'
                                      : r.serviceTier === 'WATCH'
                                      ? 'text-amber-700'
                                      : 'text-rose-700'
                                  }`}
                                >
                                  {r.fillRatePct}%
                                </span>
                              </div>
                            </td>
                            <td className="px-3 py-2 text-slate-600 max-w-[200px] truncate" title={r.topCutReason}>
                              {r.topCutReason}
                            </td>
                            <td className="px-3 py-2 text-right whitespace-nowrap space-x-2">
                              {r.pendingOpenBags > 0 && r.quickToken && (
                                <button
                                  type="button"
                                  onClick={() =>
                                    onLoadQuickInputWithDraft({
                                      tokensText: r.quickToken,
                                      routeFilter: r.routes[0],
                                    })
                                  }
                                  className="text-xs font-semibold text-blue-700 hover:underline"
                                >
                                  Load Party
                                </button>
                              )}
                              {r.latestDemandId && (
                                <button
                                  type="button"
                                  onClick={() => onLoadDemand(r.latestDemandId)}
                                  className="text-xs font-semibold text-slate-700 hover:underline"
                                >
                                  Demand
                                </button>
                              )}
                            </td>
                          </tr>
                        ))
                      )}
                    </tbody>
                  </table>
                </div>
              </div>
            </div>
          )}

          {/* =========================================================
              3. UNDER-LOAD DEAD-FREIGHT & ROUTE LEAK AUDIT
             ========================================================= */}
          {subTab === 'dead_freight' && (
            <div className="space-y-4">
              {/* Summary Metrics */}
              <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
                <div className="bg-white border border-slate-200 rounded-lg p-3.5">
                  <div className="text-[11px] font-medium text-slate-500 uppercase">Avg Truck Utilization</div>
                  <div className="mt-1 text-2xl font-bold text-slate-900 font-mono-num">
                    {deadFreightReport.avgUtilizationPct}%
                  </div>
                  <div className="mt-1 text-xs text-slate-500 font-mono-num">
                    {deadFreightReport.totalDemandsAudited} Trucks audited
                  </div>
                </div>
                <div className="bg-white border border-slate-200 rounded-lg p-3.5">
                  <div className="text-[11px] font-medium text-slate-500 uppercase">Under-Loaded (&lt;{dfThreshold}%)</div>
                  <div className="mt-1 text-2xl font-bold text-rose-700 font-mono-num">
                    {deadFreightReport.underLoadedCount}
                  </div>
                  <div className="mt-1 text-xs text-slate-500">Below target utilization</div>
                </div>
                <div className="bg-white border border-slate-200 rounded-lg p-3.5">
                  <div className="text-[11px] font-medium text-slate-500 uppercase">Unused Empty Capacity</div>
                  <div className="mt-1 text-2xl font-bold text-amber-700 font-mono-num">
                    {deadFreightReport.totalUnusedMt.toFixed(2)} <span className="text-sm font-medium">MT</span>
                  </div>
                  <div className="mt-1 text-xs text-slate-500">Empty truck air carried</div>
                </div>
                <div className="bg-white border border-slate-200 rounded-lg p-3.5">
                  <div className="text-[11px] font-medium text-slate-500 uppercase">Est. Dead-Freight Leak</div>
                  <div className="mt-1 text-2xl font-bold text-rose-700 font-mono-num">
                    ₹{deadFreightReport.totalEstimatedWasteRupees.toLocaleString('en-IN')}
                  </div>
                  <div className="mt-1 text-xs text-slate-500">Wasted fixed/min truck cost</div>
                </div>
              </div>

              {/* Filter Bar */}
              <div className="bg-white border border-slate-200 rounded-lg p-3 flex flex-wrap items-center justify-between gap-2">
                <div className="flex flex-wrap items-center gap-2">
                  <div className="relative">
                    <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
                    <input
                      type="text"
                      value={dfSearch}
                      onChange={(e) => setDfSearch(e.target.value)}
                      placeholder="Filter Truck, Demand ID, Route..."
                      className="pl-8 pr-3 py-1.5 border border-slate-300 rounded-md text-xs w-56"
                    />
                  </div>
                  <div className="flex items-center gap-1">
                    {(['TODAY', '7D', '30D', 'ALL'] as const).map((rg) => (
                      <button
                        key={rg}
                        type="button"
                        onClick={() => setDfRange(rg)}
                        className={`px-2.5 py-1 rounded text-xs font-semibold border ${
                          dfRange === rg
                            ? 'bg-slate-900 text-white border-slate-900'
                            : 'bg-white text-slate-600 border-slate-200 hover:bg-slate-50'
                        }`}
                      >
                        {rg}
                      </button>
                    ))}
                  </div>
                  <div className="flex items-center gap-1 text-xs text-slate-600 ml-1">
                    <span>Target &ge;</span>
                    {[85, 80, 75].map((pct) => (
                      <button
                        key={pct}
                        type="button"
                        onClick={() => setDfThreshold(pct)}
                        className={`px-2 py-1 rounded text-xs font-mono-num font-semibold border ${
                          dfThreshold === pct
                            ? 'bg-slate-800 text-white border-slate-800'
                            : 'bg-white text-slate-600 border-slate-200'
                        }`}
                      >
                        {pct}%
                      </button>
                    ))}
                  </div>
                </div>
                <button
                  type="button"
                  onClick={() => exportDeadFreightAuditExcel(deadFreightReport)}
                  className="px-3 py-1.5 rounded-md border border-slate-300 bg-white hover:bg-slate-50 text-slate-700 text-xs font-semibold inline-flex items-center gap-1.5"
                >
                  <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-700" />
                  Export Audit (.xlsx)
                </button>
              </div>

              {/* Smart 2-Truck Merge Suggestions */}
              {deadFreightReport.mergeSuggestions.length > 0 && (
                <div className="bg-emerald-50/70 border border-emerald-200 rounded-lg overflow-hidden">
                  <div className="px-4 py-2.5 border-b border-emerald-200 flex items-center justify-between">
                    <div className="flex items-center gap-2 text-emerald-950 font-bold text-xs">
                      <GitMerge className="w-4 h-4 text-emerald-700" />
                      Smart 2-Truck Merge Suggestions ({deadFreightReport.mergeSuggestions.length})
                    </div>
                    <span className="text-[11px] text-emerald-800">
                      Unbilled same/adjacent route trucks fit into 1 truck
                    </span>
                  </div>
                  <div className="divide-y divide-emerald-100">
                    {deadFreightReport.mergeSuggestions.map((m) => (
                      <div
                        key={`${m.demandIdA}_${m.demandIdB}`}
                        className="px-4 py-2.5 flex flex-wrap items-center justify-between gap-2 text-xs"
                      >
                        <div className="flex flex-wrap items-center gap-2">
                          <span className="font-mono-num font-bold text-slate-900">
                            {m.vehicleA} ({m.mtA.toFixed(1)} MT)
                          </span>
                          <span className="text-slate-400">+</span>
                          <span className="font-mono-num font-bold text-slate-900">
                            {m.vehicleB} ({m.mtB.toFixed(1)} MT)
                          </span>
                          <span className="text-slate-400">&rarr;</span>
                          <span className="font-mono-num font-bold text-emerald-800">
                            Combined {m.combinedMt.toFixed(2)} / {m.targetCapacityMt} MT ({m.combinedUtilPct}%)
                          </span>
                          <span className="text-[11px] text-emerald-700 font-medium">· {m.relationLabel}</span>
                        </div>
                        <div className="flex items-center gap-2">
                          <button
                            type="button"
                            onClick={() => onLoadDemand(m.demandIdA)}
                            className="px-2 py-1 rounded bg-white border border-emerald-300 text-emerald-900 font-semibold hover:bg-emerald-100"
                          >
                            Open {m.demandIdA}
                          </button>
                          <button
                            type="button"
                            onClick={() => onLoadDemand(m.demandIdB)}
                            className="px-2 py-1 rounded bg-white border border-emerald-300 text-emerald-900 font-semibold hover:bg-emerald-100"
                          >
                            Open {m.demandIdB}
                          </button>
                        </div>
                      </div>
                    ))}
                  </div>
                </div>
              )}

              {/* Dead-Freight Audit Table */}
              <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
                <div className="overflow-x-auto">
                  <table className="w-full text-xs">
                    <thead className="bg-slate-50 text-slate-600 border-b border-slate-200">
                      <tr>
                        <th className="text-left px-3 py-2 font-semibold">Demand · Truck</th>
                        <th className="text-left px-3 py-2 font-semibold">Route</th>
                        <th className="text-right px-3 py-2 font-semibold">Actual MT</th>
                        <th className="text-right px-3 py-2 font-semibold">Cap MT</th>
                        <th className="text-right px-3 py-2 font-semibold">Unused MT</th>
                        <th className="text-right px-3 py-2 font-semibold">Util %</th>
                        <th className="text-right px-3 py-2 font-semibold">Freight (₹)</th>
                        <th className="text-right px-3 py-2 font-semibold">₹/MT (Ideal)</th>
                        <th className="text-right px-3 py-2 font-semibold">Est. Leak ₹</th>
                        <th className="text-left px-3 py-2 font-semibold">Status</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {filteredDeadFreightRows.length === 0 ? (
                        <tr>
                          <td colSpan={10} className="px-4 py-8 text-center text-slate-400">
                            Selected period mein koi demand record nahi mila.
                          </td>
                        </tr>
                      ) : (
                        filteredDeadFreightRows.slice(0, 120).map((r) => (
                          <tr key={r.demandId} className="hover:bg-slate-50">
                            <td className="px-3 py-2">
                              <button
                                type="button"
                                onClick={() => onLoadDemand(r.demandId)}
                                className="font-mono-num font-bold text-blue-700 hover:underline text-left"
                              >
                                {r.demandId}
                              </button>
                              <div className="text-[11px] text-slate-600 font-semibold">
                                {r.vehicleNo} · {formatDisplayDate(r.dateIso)}
                              </div>
                            </td>
                            <td className="px-3 py-2 font-medium text-slate-700">{r.route}</td>
                            <td className="px-3 py-2 text-right font-mono-num font-semibold">
                              {r.actualMt.toFixed(2)}
                            </td>
                            <td className="px-3 py-2 text-right font-mono-num text-slate-600">
                              {r.capacityMt > 0 ? r.capacityMt.toFixed(1) : 'No Cap'}
                            </td>
                            <td className="px-3 py-2 text-right font-mono-num text-amber-700">
                              {r.capacityMt > 0 ? r.unusedMt.toFixed(2) : '—'}
                            </td>
                            <td className="px-3 py-2 text-right font-mono-num font-bold">
                              {r.capacityMt > 0 ? `${r.utilizationPct}%` : '—'}
                            </td>
                            <td className="px-3 py-2 text-right font-mono-num">
                              {r.freightAmount > 0 ? `₹${r.freightAmount.toLocaleString('en-IN')}` : '—'}
                            </td>
                            <td className="px-3 py-2 text-right font-mono-num text-slate-500">
                              {r.actualPerMt > 0 ? `₹${r.actualPerMt} (₹${r.idealPerMt})` : '—'}
                            </td>
                            <td className="px-3 py-2 text-right font-mono-num font-bold text-rose-700">
                              {r.estimatedWasteRupees > 0
                                ? `₹${r.estimatedWasteRupees.toLocaleString('en-IN')}`
                                : '—'}
                            </td>
                            <td className="px-3 py-2">
                              <span
                                className={`text-[10px] font-bold px-2 py-0.5 rounded border ${
                                  r.leakLevel === 'SEVERE'
                                    ? 'bg-rose-50 text-rose-700 border-rose-200'
                                    : r.leakLevel === 'MODERATE'
                                    ? 'bg-amber-50 text-amber-700 border-amber-200'
                                    : r.leakLevel === 'OPTIMAL'
                                    ? 'bg-emerald-50 text-emerald-700 border-emerald-200'
                                    : 'bg-slate-50 text-slate-500 border-slate-200'
                                }`}
                              >
                                {r.leakLevel}
                              </span>
                            </td>
                          </tr>
                        ))
                      )}
                    </tbody>
                  </table>
                </div>
              </div>
            </div>
          )}

          {/* =========================================================
              4. TRUCK TURNAROUND TIME (TAT) & DETENTION RADAR
             ========================================================= */}
          {subTab === 'tat_detention' && (
            <div className="space-y-4">
              {/* Summary Metrics */}
              <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
                <div className="bg-white border border-slate-200 rounded-lg p-3.5">
                  <div className="text-[11px] font-medium text-slate-500 uppercase">Active Trucks in Yard</div>
                  <div className="mt-1 text-2xl font-bold text-slate-900 font-mono-num">
                    {tatReport.activeInYardCount}
                  </div>
                  <div className="mt-1 text-xs text-slate-500 font-mono-num">
                    Total Tracked: {tatReport.totalTrucks}
                  </div>
                </div>
                <div className="bg-white border border-slate-200 rounded-lg p-3.5">
                  <div className="text-[11px] font-medium text-slate-500 uppercase">Avg Yard Turnaround</div>
                  <div className="mt-1 text-2xl font-bold text-slate-900 font-mono-num">
                    {Math.floor(tatReport.avgTatMins / 60)}h {tatReport.avgTatMins % 60}m
                  </div>
                  <div className="mt-1 text-xs text-slate-500">Target &le; 90 mins</div>
                </div>
                <div className="bg-white border border-slate-200 rounded-lg p-3.5">
                  <div className="text-[11px] font-medium text-slate-500 uppercase">Critical Delayed (&gt;3h)</div>
                  <div className="mt-1 text-2xl font-bold text-rose-700 font-mono-num">
                    {tatReport.criticalDetentionCount}
                  </div>
                  <div className="mt-1 text-xs text-slate-500">Escalate to loading supervisor</div>
                </div>
                <div className="bg-white border border-slate-200 rounded-lg p-3.5">
                  <div className="text-[11px] font-medium text-slate-500 uppercase">Detention Charges Logged</div>
                  <div className="mt-1 text-2xl font-bold text-amber-700 font-mono-num">
                    ₹{tatReport.totalDetentionCharge.toLocaleString('en-IN')}
                  </div>
                  <div className="mt-1 text-xs text-slate-500">Logged in Freight Settlement</div>
                </div>
              </div>

              {/* Filter Toolbar */}
              <div className="bg-white border border-slate-200 rounded-lg p-3 flex flex-wrap items-center justify-between gap-2">
                <div className="flex flex-wrap items-center gap-2">
                  <div className="relative">
                    <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
                    <input
                      type="text"
                      value={tatSearch}
                      onChange={(e) => setTatSearch(e.target.value)}
                      placeholder="Search Truck, Demand ID, Transporter..."
                      className="pl-8 pr-3 py-1.5 border border-slate-300 rounded-md text-xs w-56"
                    />
                  </div>
                  <div className="flex items-center gap-1">
                    {(['TODAY', '7D', 'ALL'] as const).map((rg) => (
                      <button
                        key={rg}
                        type="button"
                        onClick={() => setTatRange(rg)}
                        className={`px-2.5 py-1 rounded text-xs font-semibold border ${
                          tatRange === rg
                            ? 'bg-slate-900 text-white border-slate-900'
                            : 'bg-white text-slate-600 border-slate-200 hover:bg-slate-50'
                        }`}
                      >
                        {rg}
                      </button>
                    ))}
                  </div>
                  <div className="flex items-center gap-1">
                    {(['ALL', 'ACTIVE', 'CRITICAL'] as const).map((bf) => (
                      <button
                        key={bf}
                        type="button"
                        onClick={() => setTatBandFilter(bf)}
                        className={`px-2.5 py-1 rounded text-xs font-semibold border ${
                          tatBandFilter === bf
                            ? 'bg-slate-800 text-white border-slate-800'
                            : 'bg-white text-slate-600 border-slate-200 hover:bg-slate-50'
                        }`}
                      >
                        {bf === 'ACTIVE' ? 'Still In Yard' : bf}
                      </button>
                    ))}
                  </div>
                </div>
                <button
                  type="button"
                  onClick={() => exportTruckTatExcel(tatReport)}
                  className="px-3 py-1.5 rounded-md border border-slate-300 bg-white hover:bg-slate-50 text-slate-700 text-xs font-semibold inline-flex items-center gap-1.5"
                >
                  <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-700" />
                  Export TAT (.xlsx)
                </button>
              </div>

              {/* Two Column Split: Leaderboard + Plant Bottleneck */}
              <div className="grid grid-cols-1 xl:grid-cols-3 gap-4">
                <div className="xl:col-span-2 bg-white border border-slate-200 rounded-lg overflow-hidden">
                  <div className="px-4 py-2.5 bg-slate-50 border-b border-slate-200 text-xs font-bold text-slate-800">
                    Truck Turnaround Leaderboard ({filteredTatRows.length})
                  </div>
                  <div className="overflow-x-auto">
                    <table className="w-full text-xs">
                      <thead className="bg-slate-50/70 text-slate-600 border-b border-slate-200">
                        <tr>
                          <th className="text-left px-3 py-2 font-semibold">Demand · Vehicle</th>
                          <th className="text-left px-3 py-2 font-semibold">Route · Transporter</th>
                          <th className="text-left px-3 py-2 font-semibold">Dock Stage</th>
                          <th className="text-right px-3 py-2 font-semibold">Load</th>
                          <th className="text-right px-3 py-2 font-semibold">Elapsed</th>
                          <th className="text-right px-3 py-2 font-semibold">Detention ₹</th>
                          <th className="text-left px-3 py-2 font-semibold">Band</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-100">
                        {filteredTatRows.length === 0 ? (
                          <tr>
                            <td colSpan={7} className="px-4 py-8 text-center text-slate-400">
                              Selected filter mein koi truck record nahi mila.
                            </td>
                          </tr>
                        ) : (
                          filteredTatRows.slice(0, 100).map((r) => (
                            <tr key={r.demandId} className="hover:bg-slate-50">
                              <td className="px-3 py-2">
                                <button
                                  type="button"
                                  onClick={() => onLoadDemand(r.demandId)}
                                  className="font-mono-num font-bold text-blue-700 hover:underline"
                                >
                                  {r.demandId}
                                </button>
                                <div className="text-[11px] text-slate-700 font-semibold">{r.vehicleNo}</div>
                              </td>
                              <td className="px-3 py-2">
                                <div className="font-medium text-slate-800">{r.route}</div>
                                <div className="text-[11px] text-slate-500">{r.transporterName}</div>
                              </td>
                              <td className="px-3 py-2 font-mono-num font-semibold text-slate-700">
                                {r.dockStage}
                              </td>
                              <td className="px-3 py-2 text-right font-mono-num">
                                {r.bags}b ({r.mt.toFixed(1)}t)
                              </td>
                              <td className="px-3 py-2 text-right font-mono-num font-bold text-slate-900">
                                {r.elapsedLabel}
                              </td>
                              <td className="px-3 py-2 text-right font-mono-num text-amber-700">
                                {r.detentionCharge > 0 ? `₹${r.detentionCharge.toLocaleString('en-IN')}` : '—'}
                              </td>
                              <td className="px-3 py-2">
                                <span
                                  className={`text-[10px] font-bold px-2 py-0.5 rounded border ${
                                    r.tatBand === 'CRITICAL'
                                      ? 'bg-rose-50 text-rose-700 border-rose-200'
                                      : r.tatBand === 'MODERATE'
                                      ? 'bg-amber-50 text-amber-700 border-amber-200'
                                      : 'bg-emerald-50 text-emerald-700 border-emerald-200'
                                  }`}
                                >
                                  {r.tatBand}
                                </span>
                              </td>
                            </tr>
                          ))
                        )}
                      </tbody>
                    </table>
                  </div>
                </div>

                {/* Plant / SLOC Bottleneck Table */}
                <div className="bg-white border border-slate-200 rounded-lg overflow-hidden h-fit">
                  <div className="px-4 py-2.5 bg-slate-50 border-b border-slate-200 text-xs font-bold text-slate-800">
                    Plant / SLOC Bottleneck Summary
                  </div>
                  <div className="overflow-x-auto">
                    <table className="w-full text-xs">
                      <thead className="bg-slate-50/70 text-slate-600 border-b border-slate-200">
                        <tr>
                          <th className="text-left px-3 py-2 font-semibold">Plant / SLOC</th>
                          <th className="text-right px-3 py-2 font-semibold">Trucks</th>
                          <th className="text-right px-3 py-2 font-semibold">Slow</th>
                          <th className="text-right px-3 py-2 font-semibold">Avg TAT</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-100">
                        {tatReport.plantBottlenecks.length === 0 ? (
                          <tr>
                            <td colSpan={4} className="px-3 py-6 text-center text-slate-400">
                              No SLOC bottleneck data.
                            </td>
                          </tr>
                        ) : (
                          tatReport.plantBottlenecks.map((pl) => (
                            <tr key={pl.plantOrSloc} className="hover:bg-slate-50">
                              <td className="px-3 py-2 font-mono-num font-semibold text-slate-800">
                                {pl.plantOrSloc}
                              </td>
                              <td className="px-3 py-2 text-right font-mono-num">{pl.trucksCount}</td>
                              <td className="px-3 py-2 text-right font-mono-num text-rose-700 font-semibold">
                                {pl.slowTrucksCount}
                              </td>
                              <td className="px-3 py-2 text-right font-mono-num font-bold">
                                {Math.floor(pl.avgElapsedMins / 60)}h {pl.avgElapsedMins % 60}m
                              </td>
                            </tr>
                          ))
                        )}
                      </tbody>
                    </table>
                  </div>
                </div>
              </div>
            </div>
          )}

          {/* =========================================================
              5. STALE SO & ORDER-EXPIRY RISK RADAR
             ========================================================= */}
          {subTab === 'stale_so' && (
            <div className="space-y-4">
              {/* Summary Strip */}
              <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
                <div className="bg-white border border-slate-200 rounded-lg p-3.5">
                  <div className="text-[11px] font-medium text-slate-500 uppercase">
                    Stale Pending Lines ({staleMinDays}+ Days)
                  </div>
                  <div className="mt-1 text-2xl font-bold text-rose-700 font-mono-num">
                    {staleReport.totalStaleLines}
                  </div>
                  <div className="mt-1 text-xs text-slate-500 font-mono-num">
                    {staleReport.totalStaleBags.toLocaleString('en-IN')} Bags ({staleReport.totalStaleMt.toFixed(1)} MT)
                  </div>
                </div>
                <div className="bg-white border border-slate-200 rounded-lg p-3.5">
                  <div className="text-[11px] font-medium text-slate-500 uppercase">
                    Ready FG &amp; Clear to Load
                  </div>
                  <div className="mt-1 text-2xl font-bold text-emerald-700 font-mono-num">
                    {staleReport.readyToClearLines}
                  </div>
                  <div className="mt-1 text-xs text-slate-500 font-mono-num">
                    {staleReport.readyToClearBags.toLocaleString('en-IN')} Bags ready in FG
                  </div>
                </div>
                <div className="bg-white border border-slate-200 rounded-lg p-3.5">
                  <div className="text-[11px] font-medium text-slate-500 uppercase">Affected Routes</div>
                  <div className="mt-1 text-2xl font-bold text-slate-900 font-mono-num">
                    {staleReport.routeBreakdown.length}
                  </div>
                  <div className="mt-1 text-xs text-slate-500 truncate">
                    {staleReport.routeBreakdown[0]
                      ? `Top: ${staleReport.routeBreakdown[0].route} (${staleReport.routeBreakdown[0].bags}b)`
                      : 'All clear'}
                  </div>
                </div>
                <div className="bg-white border border-slate-200 rounded-lg p-3.5 flex flex-col justify-between">
                  <div className="text-[11px] font-medium text-slate-500 uppercase">1-Click Recovery</div>
                  <button
                    type="button"
                    onClick={handleLoadStaleIntoQuickInput}
                    disabled={staleReadyTokensForSelectedRoute.length === 0}
                    className="mt-2 w-full px-3 py-2 rounded-md bg-slate-900 hover:bg-slate-800 disabled:bg-slate-200 disabled:text-slate-400 text-white text-xs font-semibold inline-flex items-center justify-center gap-1.5"
                  >
                    <Truck className="w-3.5 h-3.5" />
                    Load Oldest Ready ({staleReadyTokensForSelectedRoute.length})
                  </button>
                </div>
              </div>

              {/* Filter Bar */}
              <div className="bg-white border border-slate-200 rounded-lg p-3 flex flex-wrap items-center justify-between gap-2">
                <div className="flex flex-wrap items-center gap-2">
                  <div className="relative">
                    <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
                    <input
                      type="text"
                      value={staleSearch}
                      onChange={(e) => setStaleSearch(e.target.value)}
                      placeholder="Search Party, SO, SKU, Route..."
                      className="pl-8 pr-3 py-1.5 border border-slate-300 rounded-md text-xs w-56"
                    />
                  </div>
                  <div className="flex items-center gap-1">
                    {[3, 5, 7, 10].map((d) => (
                      <button
                        key={d}
                        type="button"
                        onClick={() => setStaleMinDays(d)}
                        className={`px-2.5 py-1 rounded text-xs font-mono-num font-semibold border ${
                          staleMinDays === d
                            ? 'bg-slate-900 text-white border-slate-900'
                            : 'bg-white text-slate-600 border-slate-200 hover:bg-slate-50'
                        }`}
                      >
                        {d}+ Days
                      </button>
                    ))}
                  </div>
                  <div className="flex items-center gap-1">
                    {(['ALL', 'READY', 'SHORT'] as const).map((fg) => (
                      <button
                        key={fg}
                        type="button"
                        onClick={() => setStaleFgFilter(fg)}
                        className={`px-2.5 py-1 rounded text-xs font-semibold border ${
                          staleFgFilter === fg
                            ? 'bg-slate-800 text-white border-slate-800'
                            : 'bg-white text-slate-600 border-slate-200 hover:bg-slate-50'
                        }`}
                      >
                        FG: {fg}
                      </button>
                    ))}
                  </div>
                  {staleReport.routeBreakdown.length > 0 && (
                    <select
                      value={staleRouteFilter}
                      onChange={(e) => setStaleRouteFilter(e.target.value)}
                      className="border border-slate-300 rounded-md px-2.5 py-1.5 text-xs bg-white text-slate-800"
                    >
                      <option value="ALL">All Routes ({staleReport.totalStaleLines})</option>
                      {staleReport.routeBreakdown.map((rb) => (
                        <option key={rb.route} value={rb.route}>
                          {rb.route} ({rb.lines} lines · {rb.bags}b)
                        </option>
                      ))}
                    </select>
                  )}
                </div>
                <button
                  type="button"
                  onClick={() => exportStaleOrderRiskExcel(staleReport)}
                  className="px-3 py-1.5 rounded-md border border-slate-300 bg-white hover:bg-slate-50 text-slate-700 text-xs font-semibold inline-flex items-center gap-1.5"
                >
                  <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-700" />
                  Export Stale SO (.xlsx)
                </button>
              </div>

              {/* Stale SO Table */}
              <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
                <div className="overflow-x-auto">
                  <table className="w-full text-xs">
                    <thead className="bg-slate-50 text-slate-600 border-b border-slate-200">
                      <tr>
                        <th className="text-left px-3 py-2 font-semibold">Age</th>
                        <th className="text-left px-3 py-2 font-semibold">Sales Order · Date</th>
                        <th className="text-left px-3 py-2 font-semibold">Party · Route</th>
                        <th className="text-left px-3 py-2 font-semibold">Material / SKU</th>
                        <th className="text-right px-3 py-2 font-semibold">Open Bags</th>
                        <th className="text-right px-3 py-2 font-semibold">FG Ready</th>
                        <th className="text-left px-3 py-2 font-semibold">Status</th>
                        <th className="text-right px-3 py-2 font-semibold">Action</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {filteredStaleRows.length === 0 ? (
                        <tr>
                          <td colSpan={8} className="px-4 py-8 text-center text-slate-400">
                            {staleMinDays}+ days old koi pending stale order nahi mila.
                          </td>
                        </tr>
                      ) : (
                        filteredStaleRows.slice(0, 150).map((r) => (
                          <tr key={r.rowId} className="hover:bg-slate-50">
                            <td className="px-3 py-2">
                              <span
                                className={`font-mono-num font-bold px-2 py-0.5 rounded border text-[11px] ${
                                  r.ageDays >= 7
                                    ? 'bg-rose-50 text-rose-700 border-rose-200'
                                    : 'bg-amber-50 text-amber-700 border-amber-200'
                                }`}
                              >
                                {r.ageDays}d
                              </span>
                            </td>
                            <td className="px-3 py-2">
                              <div className="font-mono-num font-bold text-slate-900">{r.salesOrder}</div>
                              <div className="text-[11px] text-slate-500">{r.orderDate || '—'}</div>
                            </td>
                            <td className="px-3 py-2">
                              <div className="font-semibold text-slate-900">{r.partyName}</div>
                              <div className="text-[11px] text-slate-500 font-mono-num">
                                {r.route} · {r.drCode || '—'} {r.agNo ? `· AG ${r.agNo}` : ''}
                              </div>
                            </td>
                            <td className="px-3 py-2">
                              <div className="font-medium text-slate-800">{r.productDescription}</div>
                              <div className="text-[11px] text-slate-400 font-mono-num">{r.materialCode}</div>
                            </td>
                            <td className="px-3 py-2 text-right font-mono-num font-bold text-slate-900">
                              {r.unplannedBags}
                            </td>
                            <td className="px-3 py-2 text-right font-mono-num">
                              {r.fgReadyBags !== null ? r.fgReadyBags : '—'}
                            </td>
                            <td className="px-3 py-2">
                              <div className="flex items-center gap-1.5">
                                <span
                                  className={`text-[10px] font-bold px-2 py-0.5 rounded border ${
                                    r.fgStatus === 'READY'
                                      ? 'bg-emerald-50 text-emerald-700 border-emerald-200'
                                      : r.fgStatus === 'PARTIAL_FG'
                                      ? 'bg-amber-50 text-amber-700 border-amber-200'
                                      : r.fgStatus === 'SHORT'
                                      ? 'bg-rose-50 text-rose-700 border-rose-200'
                                      : 'bg-slate-50 text-slate-600 border-slate-200'
                                  }`}
                                >
                                  {r.fgStatus}
                                </span>
                                {r.creditBlock && (
                                  <span className="text-[10px] font-semibold text-rose-700 inline-flex items-center gap-0.5">
                                    <ShieldAlert className="w-3 h-3" />
                                    {r.creditBlock}
                                  </span>
                                )}
                              </div>
                            </td>
                            <td className="px-3 py-2 text-right whitespace-nowrap">
                              {r.quickToken && (
                                <button
                                  type="button"
                                  onClick={() =>
                                    onLoadQuickInputWithDraft({
                                      tokensText: r.quickToken,
                                      routeFilter: r.route !== 'UNASSIGNED' ? r.route : undefined,
                                    })
                                  }
                                  className="text-xs font-semibold text-blue-700 hover:underline inline-flex items-center gap-1"
                                >
                                  <CheckCircle2 className="w-3 h-3" />
                                  Load to Truck
                                </button>
                              )}
                            </td>
                          </tr>
                        ))
                      )}
                    </tbody>
                  </table>
                </div>
              </div>
            </div>
          )}

          {(subTab === 'detailed_mis' || subTab === 'full_reco_360') && (
            <DetailedMisAndRecoPanel
              cleanedData={cleanedData}
              archive={archive}
              demandMeta={demandMeta}
              partyRouteMaster={partyRouteMaster}
              sapRecoSnapshot={sapRecoSnapshot}
              sapKeepDemandKeys={sapKeepDemandKeys}
              vehicleDirectory={vehicleDirectory}
              defaultBagWeightKg={defaultBagWeightKg}
              mode={subTab === 'full_reco_360' ? 'full_reco_360' : 'detailed_mis'}
              onLoadDemand={onLoadDemand}
              onOpenVl06oReco={onOpenVl06oReco}
              onOpenMasterSheet={onOpenMasterSheet}
              onOpenRemainingBalance={onOpenRemainingBalance}
              onSyncSapPlants={onSyncSapPlants}
              onToast={onToast}
            />
          )}
        </>
      )}
    </div>
  );
});
