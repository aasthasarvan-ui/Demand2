import React, { useDeferredValue, useMemo, useState } from 'react';
import {
  AlertTriangle,
  CheckCircle2,
  CheckSquare,
  ChevronDown,
  ChevronUp,
  Clock,
  Eye,
  FileSpreadsheet,
  IndianRupee,
  PackageCheck,
  Search,
  ShieldAlert,
  Square,
  Truck,
} from 'lucide-react';
import {
  ArchiveRecord,
  DemandLogisticsMeta,
  DockStageId,
  FreightSettlementStatus,
  VehicleDirectoryEntry,
} from '../types/demand';
import { getDemandColorTheme } from '../utils/colorEngine';
import {
  buildAllIndividualMatrices,
  formatDisplayDateTime,
  parseUnitWeightKg,
} from '../utils/demandEngine';
import { exportFreightSettlementExcel } from '../utils/excelIO';
import {
  buildLoadingChecklistItems,
  buildTransporterFreightLedger,
  computeElapsedLabel,
} from '../utils/opsEngine';

const DOCK_STAGES: Array<{ id: DockStageId; label: string }> = [
  { id: 'PLANNED', label: 'Planned' },
  { id: 'GATE_IN', label: 'Gate In' },
  { id: 'LOADING', label: 'Loading' },
  { id: 'KANTA', label: 'At Kanta' },
  { id: 'OUT', label: 'Dispatched Out' },
];

const KANTA_GUARD_THRESHOLD_MT = 0.25; // 250 kg variance triggers Misload Guard

/* =========================================================
   3. LIVE GODOWN LOADING SCREEN & MISLOAD GUARD
   ========================================================= */

interface LoadingFloorViewProps {
  archive: ArchiveRecord[];
  demandMeta: Record<string, DemandLogisticsMeta>;
  materialSlocs: Record<string, string>;
  defaultBagWeightKg: number;
  onUpdateLogisticsMeta: (demandId: string, patch: Partial<DemandLogisticsMeta>) => void;
  onLoadDemand: (demandId: string) => void;
  onGoToQuickInput: () => void;
}

export const LoadingFloorView: React.FC<LoadingFloorViewProps> = ({
  archive,
  demandMeta,
  materialSlocs,
  defaultBagWeightKg,
  onUpdateLogisticsMeta,
  onLoadDemand,
  onGoToQuickInput,
}) => {
  const [search, setSearch] = useState('');
  const deferredSearch = useDeferredValue(search);
  const [stageFilter, setStageFilter] = useState<'ACTIVE' | 'ALL' | DockStageId>('ACTIVE');
  const [expandedCards, setExpandedCards] = useState<Record<string, boolean>>({});
  const [guardErrorByDemand, setGuardErrorByDemand] = useState<Record<string, string>>({});

  const truckCards = useMemo(() => {
    const matrices = buildAllIndividualMatrices(archive);
    return matrices
      .map((matrix) => {
        const meta = demandMeta[matrix.demandId];
        const stage: DockStageId = meta?.dockStage || 'PLANNED';
        const items = buildLoadingChecklistItems({ matrix, materialSlocs });
        const checkedMap = meta?.loadedChecklist || {};
        const checkedCount = items.filter((it) => Boolean(checkedMap[it.checkKey])).length;
        const progressPct =
          items.length > 0 ? Math.round((checkedCount / items.length) * 100) : 0;

        let totalBags = 0;
        let totalKg = 0;
        for (const row of matrix.rows) {
          for (const prod of matrix.products) {
            const q = Number(row.quantities[prod.key]) || 0;
            if (q > 0) {
              totalBags += q;
              const { kg } = parseUnitWeightKg(prod.productDescription, defaultBagWeightKg);
              totalKg += q * kg;
            }
          }
        }
        const plannedMt = Math.round((totalKg / 1000) * 100) / 100;
        const kantaNetMt = Math.max(0, Number(meta?.kantaNetMt) || 0);
        const varianceMt =
          kantaNetMt > 0 ? Math.round((kantaNetMt - plannedMt) * 100) / 100 : 0;
        const hasKantaAlert =
          kantaNetMt > 0 && Math.abs(varianceMt) > KANTA_GUARD_THRESHOLD_MT;

        return {
          matrix,
          meta,
          stage,
          items,
          checkedMap,
          checkedCount,
          progressPct,
          totalBags,
          plannedMt,
          kantaNetMt,
          varianceMt,
          hasKantaAlert,
          elapsed: computeElapsedLabel(meta?.stageUpdatedAt || meta?.loadingStartedAt),
        };
      })
      .reverse();
  }, [archive, demandMeta, materialSlocs, defaultBagWeightKg]);

  const filteredCards = useMemo(() => {
    const q = deferredSearch.trim().toLowerCase();
    return truckCards.filter((c) => {
      if (stageFilter === 'ACTIVE' && c.stage === 'OUT') return false;
      if (stageFilter !== 'ACTIVE' && stageFilter !== 'ALL' && c.stage !== stageFilter) return false;
      if (!q) return true;
      return (
        c.matrix.vehicleNo.toLowerCase().includes(q) ||
        c.matrix.demandId.toLowerCase().includes(q) ||
        c.matrix.colorCode.toLowerCase().includes(q) ||
        c.matrix.route.toLowerCase().includes(q) ||
        c.items.some(
          (it) =>
            it.partyName.toLowerCase().includes(q) ||
            it.sloc.toLowerCase().includes(q) ||
            it.productDescription.toLowerCase().includes(q)
        )
      );
    });
  }, [truckCards, stageFilter, deferredSearch]);

  const stats = useMemo(() => {
    const active = truckCards.filter((c) => c.stage !== 'OUT').length;
    const loading = truckCards.filter((c) => c.stage === 'LOADING').length;
    const atKanta = truckCards.filter((c) => c.stage === 'KANTA').length;
    const guardAlerts = truckCards.filter((c) => c.hasKantaAlert).length;
    return { active, loading, atKanta, guardAlerts };
  }, [truckCards]);

  const handleToggleCheckItem = (
    card: (typeof truckCards)[number],
    checkKey: string
  ) => {
    const nextChecklist = {
      ...(card.meta?.loadedChecklist || {}),
      [checkKey]: !card.checkedMap[checkKey],
    };
    const nowIso = new Date().toISOString();
    const patch: Partial<DemandLogisticsMeta> = {
      loadedChecklist: nextChecklist,
    };
    if (!card.meta?.loadingStartedAt) {
      patch.loadingStartedAt = nowIso;
    }
    if (!card.meta?.dockStage || card.meta.dockStage === 'PLANNED' || card.meta.dockStage === 'GATE_IN') {
      patch.dockStage = 'LOADING';
      patch.stageUpdatedAt = nowIso;
    }
    onUpdateLogisticsMeta(card.matrix.demandId, patch);
  };

  const handleStageTransition = (card: (typeof truckCards)[number], nextStage: DockStageId) => {
    if (nextStage === 'OUT') {
      const reason = (card.meta?.kantaOverrideReason || '').trim();
      if (card.hasKantaAlert && !reason) {
        setGuardErrorByDemand((prev) => ({
          ...prev,
          [card.matrix.demandId]: `Kanta Misload Guard: Variance ${
            card.varianceMt > 0 ? `+${card.varianceMt.toFixed(2)}` : card.varianceMt.toFixed(2)
          } MT (> ±0.25 MT). Pehle Override Reason likhein ya loading re-check karein!`,
        }));
        return;
      }
      if (card.items.length > 0 && card.checkedCount < card.items.length && !reason) {
        setGuardErrorByDemand((prev) => ({
          ...prev,
          [card.matrix.demandId]: `Loading Checklist Incomplete (${card.checkedCount}/${card.items.length} checked). Saare items tick karein ya Gate Override Reason enter karein.`,
        }));
        return;
      }
    }

    setGuardErrorByDemand((prev) => {
      if (!prev[card.matrix.demandId]) return prev;
      const copy = { ...prev };
      delete copy[card.matrix.demandId];
      return copy;
    });
    onUpdateLogisticsMeta(card.matrix.demandId, {
      dockStage: nextStage,
      stageUpdatedAt: new Date().toISOString(),
    });
  };

  if (archive.length === 0) {
    return (
      <div className="bg-white border border-slate-200 rounded-lg p-12 text-center">
        <PackageCheck className="w-8 h-8 text-teal-700 mx-auto mb-2" />
        <h2 className="text-lg font-semibold text-slate-900">Godown Loading Floor Empty</h2>
        <p className="text-sm text-slate-500 mt-1.5 max-w-md mx-auto">
          Demands generate karte hi har gaadi ki live Reverse-LIFO loading checklist aur Kanta Misload Guard yahan ready ho jayegi.
        </p>
        <button
          type="button"
          onClick={onGoToQuickInput}
          className="mt-5 px-4 py-2 text-sm font-medium text-white bg-blue-700 hover:bg-blue-800 rounded-md"
        >
          Go to Quick Input
        </button>
      </div>
    );
  }

  return (
    <div className="space-y-4">
      {/* KPI Header */}
      <div className="grid grid-cols-2 lg:grid-cols-4 border border-slate-200 bg-white rounded-lg divide-y lg:divide-y-0 lg:divide-x divide-slate-200">
        <div className="p-3.5">
          <div className="text-[11px] font-medium text-slate-500">Active Yard Trucks</div>
          <div className="mt-1 text-2xl font-bold font-mono-num text-slate-900">
            {stats.active}
          </div>
        </div>
        <div className="p-3.5">
          <div className="text-[11px] font-medium text-blue-700">Currently Loading</div>
          <div className="mt-1 text-2xl font-bold font-mono-num text-blue-700">
            {stats.loading}
          </div>
        </div>
        <div className="p-3.5">
          <div className="text-[11px] font-medium text-amber-700">At Weighbridge (Kanta)</div>
          <div className="mt-1 text-2xl font-bold font-mono-num text-amber-700">
            {stats.atKanta}
          </div>
        </div>
        <div className="p-3.5">
          <div className="text-[11px] font-medium text-red-700">Kanta Misload Alerts (&gt;250kg)</div>
          <div className="mt-1 text-2xl font-bold font-mono-num text-red-700">
            {stats.guardAlerts}
          </div>
        </div>
      </div>

      {/* Filter Bar */}
      <div className="no-print bg-white border border-slate-200 rounded-lg px-4 py-3 flex flex-wrap items-center justify-between gap-3">
        <div className="flex flex-wrap items-center gap-1.5">
          {(
            [
              { id: 'ACTIVE', label: `Yard Active (${stats.active})` },
              { id: 'PLANNED', label: 'Planned' },
              { id: 'GATE_IN', label: 'Gate In' },
              { id: 'LOADING', label: 'Loading' },
              { id: 'KANTA', label: 'At Kanta' },
              { id: 'OUT', label: 'Dispatched OUT' },
              { id: 'ALL', label: `All (${truckCards.length})` },
            ] as const
          ).map((f) => (
            <button
              key={f.id}
              type="button"
              onClick={() => setStageFilter(f.id)}
              className={`px-2.5 py-1 text-xs font-medium rounded-md border transition-colors ${
                stageFilter === f.id
                  ? 'bg-slate-900 text-white border-slate-900'
                  : 'bg-white text-slate-700 border-slate-200 hover:bg-slate-50'
              }`}
            >
              {f.label}
            </button>
          ))}
        </div>

        <div className="relative">
          <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
          <input
            type="text"
            value={search}
            onChange={(e) => setSearch(e.target.value)}
            placeholder="Search Gaadi, CLR, Party, SLoc..."
            className="pl-8 pr-3 py-1.5 text-xs border border-slate-300 rounded-md w-60 focus:outline-none focus:ring-2 focus:ring-blue-600"
          />
        </div>
      </div>

      {/* Truck Cards */}
      {filteredCards.length === 0 ? (
        <div className="bg-white border border-slate-200 rounded-lg p-10 text-center text-sm text-slate-500">
          No trucks match current stage/search filter.
        </div>
      ) : (
        <div className="space-y-3">
          {filteredCards.map((card) => {
            const theme = getDemandColorTheme(card.matrix.colorCode);
            const isExpanded =
              card.matrix.demandId in expandedCards
                ? expandedCards[card.matrix.demandId]
                : card.stage === 'LOADING' || card.stage === 'GATE_IN' || card.stage === 'KANTA';
            const guardMsg = guardErrorByDemand[card.matrix.demandId];

            return (
              <div
                key={card.matrix.demandId}
                className={`bg-white border rounded-lg overflow-hidden ${
                  card.hasKantaAlert ? 'border-red-300' : 'border-slate-200'
                }`}
              >
                {/* Header */}
                <div className="px-4 py-3 flex flex-wrap items-center justify-between gap-3 border-b border-slate-100">
                  <div className="flex flex-wrap items-center gap-2.5">
                    <span
                      className="px-2 py-0.5 rounded text-xs font-bold font-mono-num border"
                      style={{
                        backgroundColor: theme.rowFill,
                        color: theme.rowFont,
                        borderColor: theme.borderTint,
                      }}
                    >
                      {card.matrix.colorCode}
                    </span>
                    <span className="font-mono-num text-sm font-bold text-slate-900">
                      {card.matrix.vehicleNo}
                    </span>
                    <button
                      type="button"
                      onClick={() => onLoadDemand(card.matrix.demandId)}
                      className="font-mono-num text-xs font-semibold text-blue-700 hover:underline flex items-center gap-1"
                    >
                      <Eye className="w-3.5 h-3.5" />
                      {card.matrix.demandId}
                    </button>
                    <span className="text-xs text-slate-500">
                      Route {card.matrix.route || 'ALL'} · {card.totalBags} bags ·{' '}
                      <strong className="font-mono-num text-slate-800">
                        {card.plannedMt.toFixed(2)} MT
                      </strong>
                    </span>
                    {card.elapsed && (
                      <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-slate-100 text-slate-700 font-mono-num text-[11px]">
                        <Clock className="w-3 h-3" />
                        {card.elapsed}
                      </span>
                    )}
                  </div>

                  {/* Stage Buttons & Checklist Expand */}
                  <div className="flex flex-wrap items-center gap-1.5">
                    {DOCK_STAGES.map((st) => {
                      const active = card.stage === st.id;
                      return (
                        <button
                          key={st.id}
                          type="button"
                          onClick={() => handleStageTransition(card, st.id)}
                          className={`px-2 py-1 rounded text-[11px] font-semibold border transition-colors ${
                            active
                              ? st.id === 'OUT'
                                ? 'bg-emerald-700 text-white border-emerald-700'
                                : st.id === 'KANTA'
                                ? 'bg-amber-600 text-white border-amber-600'
                                : 'bg-slate-900 text-white border-slate-900'
                              : 'bg-white text-slate-600 border-slate-200 hover:bg-slate-50'
                          }`}
                        >
                          {st.label}
                        </button>
                      );
                    })}
                    <button
                      type="button"
                      onClick={() =>
                        setExpandedCards((prev) => ({
                          ...prev,
                          [card.matrix.demandId]: !isExpanded,
                        }))
                      }
                      className="ml-1 inline-flex items-center gap-1 px-2.5 py-1 rounded border border-slate-200 bg-slate-50 text-xs font-medium text-slate-700 hover:bg-slate-100"
                    >
                      {isExpanded ? 'Hide LIFO' : `Checklist (${card.checkedCount}/${card.items.length})`}
                      {isExpanded ? (
                        <ChevronUp className="w-3.5 h-3.5" />
                      ) : (
                        <ChevronDown className="w-3.5 h-3.5" />
                      )}
                    </button>
                  </div>
                </div>

                {/* Progress + Kanta Quick Strip */}
                <div className="px-4 py-2.5 bg-slate-50/70 flex flex-wrap items-center justify-between gap-4 text-xs">
                  <div className="flex items-center gap-3 min-w-[220px] flex-1">
                    <span className="font-mono-num font-semibold text-slate-700 whitespace-nowrap">
                      Loaded {card.checkedCount}/{card.items.length} ({card.progressPct}%)
                    </span>
                    <div className="flex-1 h-2 bg-slate-200 rounded-full overflow-hidden max-w-xs">
                      <div
                        className={`h-full transition-all ${
                          card.progressPct === 100 ? 'bg-emerald-600' : 'bg-blue-600'
                        }`}
                        style={{ width: `${card.progressPct}%` }}
                      />
                    </div>
                  </div>

                  <div className="flex flex-wrap items-center gap-2.5">
                    <label className="inline-flex items-center gap-1.5 text-slate-600">
                      <span>Kanta Net MT:</span>
                      <input
                        type="number"
                        min={0}
                        step={0.01}
                        value={card.meta?.kantaNetMt || ''}
                        onChange={(e) =>
                          onUpdateLogisticsMeta(card.matrix.demandId, {
                            kantaNetMt: Math.max(0, Number(e.target.value) || 0),
                          })
                        }
                        placeholder={card.plannedMt.toFixed(2)}
                        className="w-20 px-2 py-1 border border-slate-300 rounded font-mono-num bg-white text-right font-semibold"
                      />
                    </label>
                    <label className="inline-flex items-center gap-1.5 text-slate-600">
                      <span>Slip:</span>
                      <input
                        type="text"
                        maxLength={35}
                        value={card.meta?.kantaSlipNo || ''}
                        onChange={(e) =>
                          onUpdateLogisticsMeta(card.matrix.demandId, { kantaSlipNo: e.target.value })
                        }
                        placeholder="KS-104"
                        className="w-24 px-2 py-1 border border-slate-300 rounded font-mono-num bg-white"
                      />
                    </label>
                    {card.kantaNetMt > 0 && (
                      <span
                        className={`px-2 py-0.5 rounded font-mono-num font-bold ${
                          card.hasKantaAlert
                            ? 'bg-red-100 text-red-800 border border-red-300'
                            : 'bg-emerald-100 text-emerald-800'
                        }`}
                      >
                        Var: {card.varianceMt > 0 ? `+${card.varianceMt.toFixed(2)}` : card.varianceMt.toFixed(2)}{' '}
                        MT ({Math.round(card.varianceMt * 1000)} kg)
                      </span>
                    )}
                  </div>
                </div>

                {/* Misload Guard Alert + Override Input */}
                {(card.hasKantaAlert || guardMsg) && (
                  <div className="px-4 py-2.5 bg-red-50 border-t border-red-200 flex flex-wrap items-center justify-between gap-3 text-xs">
                    <div className="flex items-center gap-2 text-red-900 font-medium">
                      <ShieldAlert className="w-4 h-4 text-red-700 shrink-0" />
                      <span>
                        {guardMsg ||
                          `Kanta Net Weight difference is ${Math.round(
                            card.varianceMt * 1000
                          )} kg (> ±250 kg). Verify bags/SKU before marking Dispatched OUT!`}
                      </span>
                    </div>
                    <input
                      type="text"
                      maxLength={120}
                      value={card.meta?.kantaOverrideReason || ''}
                      onChange={(e) =>
                        onUpdateLogisticsMeta(card.matrix.demandId, {
                          kantaOverrideReason: e.target.value,
                        })
                      }
                      placeholder="Enter Misload/Kanta Override Reason (if approved)..."
                      className="px-2.5 py-1 border border-red-300 rounded bg-white text-xs min-w-[260px] flex-1 max-w-sm"
                    />
                  </div>
                )}

                {/* Interactive Reverse-LIFO Checklist */}
                {isExpanded && (
                  <div className="p-3.5 border-t border-slate-200 space-y-1.5">
                    <div className="text-[11px] font-semibold text-slate-600 mb-2">
                      Reverse-LIFO Loading Checklist (Load Step #1 goes INSIDE truck first; Last Step near gate)
                    </div>
                    <div className="grid grid-cols-1 md:grid-cols-2 gap-1.5">
                      {card.items.map((it) => {
                        const checked = Boolean(card.checkedMap[it.checkKey]);
                        return (
                          <button
                            key={it.checkKey}
                            type="button"
                            onClick={() => handleToggleCheckItem(card, it.checkKey)}
                            className={`px-3 py-2 rounded border text-left flex items-center justify-between gap-2 text-xs transition-colors ${
                              checked
                                ? 'bg-emerald-50 border-emerald-300 text-emerald-950'
                                : 'bg-white border-slate-200 hover:bg-slate-50 text-slate-800'
                            }`}
                          >
                            <div className="flex items-center gap-2 min-w-0">
                              {checked ? (
                                <CheckSquare className="w-4 h-4 text-emerald-700 shrink-0" />
                              ) : (
                                <Square className="w-4 h-4 text-slate-400 shrink-0" />
                              )}
                              <div className="min-w-0">
                                <div className="truncate font-medium">
                                  <span className="font-mono-num text-[10px] font-bold px-1.5 py-0.5 rounded bg-slate-100 text-slate-700 mr-1.5">
                                    #{it.loadStep} · {it.sloc}
                                  </span>
                                  {it.productDescription}
                                </div>
                                <div className="text-[11px] text-slate-500 truncate">
                                  Drop #{it.dropStopNo}: {it.agNo ? `AG ${it.agNo}` : it.drCode} ·{' '}
                                  {it.partyName}
                                </div>
                              </div>
                            </div>
                            <span className="font-mono-num font-bold text-slate-900 shrink-0">
                              {it.qty} bags
                            </span>
                          </button>
                        );
                      })}
                    </div>
                  </div>
                )}
              </div>
            );
          })}
        </div>
      )}
    </div>
  );
};

/* =========================================================
   4. TRANSPORTER FREIGHT & KANTA BILLING SETTLEMENT LEDGER
   ========================================================= */

interface FreightSettlementViewProps {
  archive: ArchiveRecord[];
  demandMeta: Record<string, DemandLogisticsMeta>;
  vehicleDirectory: VehicleDirectoryEntry[];
  defaultBagWeightKg: number;
  onUpdateLogisticsMeta: (demandId: string, patch: Partial<DemandLogisticsMeta>) => void;
  onLoadDemand: (demandId: string) => void;
  onGoToQuickInput: () => void;
}

export const FreightSettlementView: React.FC<FreightSettlementViewProps> = ({
  archive,
  demandMeta,
  vehicleDirectory,
  defaultBagWeightKg,
  onUpdateLogisticsMeta,
  onLoadDemand,
  onGoToQuickInput,
}) => {
  const [search, setSearch] = useState('');
  const deferredSearch = useDeferredValue(search);
  const [statusFilter, setStatusFilter] = useState<'ALL' | FreightSettlementStatus>('ALL');
  const [transporterFilter, setTransporterFilter] = useState<string>('ALL');

  const allRows = useMemo(
    () =>
      buildTransporterFreightLedger({
        archive,
        demandMeta,
        vehicleDirectory,
        defaultBagWeightKg,
      }),
    [archive, demandMeta, vehicleDirectory, defaultBagWeightKg]
  );

  const transporters = useMemo(() => {
    const s = new Set<string>();
    allRows.forEach((r) => {
      if (r.transporterName.trim()) s.add(r.transporterName.trim());
    });
    return Array.from(s).sort();
  }, [allRows]);

  const filteredRows = useMemo(() => {
    const q = deferredSearch.trim().toLowerCase();
    return allRows.filter((r) => {
      if (statusFilter !== 'ALL' && r.settlementStatus !== statusFilter) return false;
      if (transporterFilter !== 'ALL' && r.transporterName !== transporterFilter) return false;
      if (!q) return true;
      return (
        r.demandId.toLowerCase().includes(q) ||
        r.vehicleNo.toLowerCase().includes(q) ||
        r.colorCode.toLowerCase().includes(q) ||
        r.transporterName.toLowerCase().includes(q) ||
        r.freightBillNo.toLowerCase().includes(q) ||
        r.kantaSlipNo.toLowerCase().includes(q) ||
        r.lrChallanNo.toLowerCase().includes(q)
      );
    });
  }, [allRows, statusFilter, transporterFilter, deferredSearch]);

  const kpis = useMemo(() => {
    let plannedMt = 0;
    let kantaMt = 0;
    let base = 0;
    let extra = 0;
    let net = 0;
    let settled = 0;
    let pending = 0;
    let missingMasterFillCount = 0;

    for (const r of filteredRows) {
      plannedMt += r.plannedMt;
      kantaMt += r.kantaNetMt;
      base += r.baseFreight;
      extra += r.detentionCharge + r.freightAdjustment;
      net += r.netPayable;
      if (r.settlementStatus === 'SETTLED') settled += r.netPayable;
      else pending += r.netPayable;
      if (
        (Number(demandMeta[r.demandId]?.freightAmount) || 0) <= 0 &&
        r.masterSuggestedFreight > 0
      ) {
        missingMasterFillCount += 1;
      }
    }

    return {
      plannedMt,
      kantaMt,
      base,
      extra,
      net,
      settled,
      pending,
      missingMasterFillCount,
    };
  }, [filteredRows, demandMeta]);

  const handleAutoFillFromMaster = () => {
    for (const r of filteredRows) {
      const existingRate = Number(demandMeta[r.demandId]?.freightAmount) || 0;
      if (existingRate <= 0 && r.masterSuggestedFreight > 0) {
        onUpdateLogisticsMeta(r.demandId, {
          freightAmount: r.masterSuggestedFreight,
          transporterName: r.transporterName,
        });
      }
    }
  };

  if (archive.length === 0) {
    return (
      <div className="bg-white border border-slate-200 rounded-lg p-12 text-center">
        <IndianRupee className="w-8 h-8 text-emerald-700 mx-auto mb-2" />
        <h2 className="text-lg font-semibold text-slate-900">Freight &amp; Kanta Ledger Empty</h2>
        <p className="text-sm text-slate-500 mt-1.5 max-w-md mx-auto">
          Archived demands generate hote hi har gaadi ka transporter freight, detention, Kanta Net MT variance aur settlement bill yahan manage hoga.
        </p>
        <button
          type="button"
          onClick={onGoToQuickInput}
          className="mt-5 px-4 py-2 text-sm font-medium text-white bg-blue-700 hover:bg-blue-800 rounded-md"
        >
          Generate First Demand
        </button>
      </div>
    );
  }

  return (
    <div className="space-y-4">
      {/* KPI Strip */}
      <div className="grid grid-cols-2 lg:grid-cols-5 border border-slate-200 bg-white rounded-lg divide-y lg:divide-y-0 lg:divide-x divide-slate-200">
        <div className="p-3.5">
          <div className="text-[11px] font-medium text-slate-500">Trucks in View</div>
          <div className="mt-1 text-xl font-bold font-mono-num text-slate-900">
            {filteredRows.length}{' '}
            <span className="text-xs font-normal text-slate-500">
              ({kpis.plannedMt.toFixed(1)} MT)
            </span>
          </div>
        </div>
        <div className="p-3.5">
          <div className="text-[11px] font-medium text-slate-500">Base Freight Total</div>
          <div className="mt-1 text-xl font-bold font-mono-num text-slate-900">
            ₹{kpis.base.toLocaleString()}
          </div>
        </div>
        <div className="p-3.5">
          <div className="text-[11px] font-medium text-amber-700">Detention + Extras</div>
          <div className="mt-1 text-xl font-bold font-mono-num text-amber-700">
            ₹{kpis.extra.toLocaleString()}
          </div>
        </div>
        <div className="p-3.5">
          <div className="text-[11px] font-medium text-blue-700">Total Net Payable</div>
          <div className="mt-1 text-xl font-bold font-mono-num text-blue-700">
            ₹{kpis.net.toLocaleString()}
          </div>
        </div>
        <div className="p-3.5">
          <div className="text-[11px] font-medium text-emerald-700">Settled / Pending</div>
          <div className="mt-1 text-xs font-mono-num">
            <div className="font-bold text-emerald-700">Settled: ₹{kpis.settled.toLocaleString()}</div>
            <div className="font-semibold text-red-700">Pending: ₹{kpis.pending.toLocaleString()}</div>
          </div>
        </div>
      </div>

      {/* Controls Bar */}
      <div className="no-print bg-white border border-slate-200 rounded-lg px-4 py-3 flex flex-wrap items-center justify-between gap-3">
        <div className="flex flex-wrap items-center gap-2">
          <div className="relative">
            <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
            <input
              type="text"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder="Search Gaadi, Transporter, Bill..."
              className="pl-8 pr-3 py-1.5 text-xs border border-slate-300 rounded-md w-56 focus:outline-none focus:ring-2 focus:ring-blue-600"
            />
          </div>

          <select
            value={transporterFilter}
            onChange={(e) => setTransporterFilter(e.target.value)}
            aria-label="Filter by Transporter"
            className="px-2.5 py-1.5 text-xs border border-slate-300 rounded-md bg-white"
          >
            <option value="ALL">All Transporters ({transporters.length})</option>
            {transporters.map((t) => (
              <option key={t} value={t}>
                {t}
              </option>
            ))}
          </select>

          <div className="flex items-center gap-1 p-0.5 bg-slate-100 rounded-md">
            {(['ALL', 'PENDING', 'APPROVED', 'SETTLED'] as const).map((st) => (
              <button
                key={st}
                type="button"
                onClick={() => setStatusFilter(st)}
                className={`px-2.5 py-1 text-[11px] font-semibold rounded ${
                  statusFilter === st
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                {st}
              </button>
            ))}
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          {kpis.missingMasterFillCount > 0 && (
            <button
              type="button"
              onClick={handleAutoFillFromMaster}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-teal-800 bg-teal-50 border border-teal-300 hover:bg-teal-100 rounded-md"
            >
              <Truck className="w-3.5 h-3.5" />
              Fill {kpis.missingMasterFillCount} Master Rates
            </button>
          )}
          <button
            type="button"
            onClick={() =>
              void exportFreightSettlementExcel(
                filteredRows,
                `${transporterFilter === 'ALL' ? 'All_Transporters' : transporterFilter}_${statusFilter}`
              )
            }
            className="inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-semibold text-white bg-emerald-700 hover:bg-emerald-800 rounded-md"
          >
            <FileSpreadsheet className="w-3.5 h-3.5" />
            Export Freight .xlsx
          </button>
        </div>
      </div>

      {/* Ledger Table */}
      <div className="print-bw bg-white border border-slate-200 rounded-lg overflow-hidden">
        <div className="overflow-x-auto">
          <table className="w-full border-collapse text-xs">
            <thead>
              <tr className="bg-slate-900 text-white">
                <th className="py-2.5 px-2.5 text-left">Demand / Date</th>
                <th className="py-2.5 px-2.5 text-left">Gaadi / Route</th>
                <th className="py-2.5 px-2.5 text-left">Transporter</th>
                <th className="py-2.5 px-2.5 text-right">Plan MT</th>
                <th className="py-2.5 px-2.5 text-right">Kanta Net MT</th>
                <th className="py-2.5 px-2.5 text-right">Var kg</th>
                <th className="py-2.5 px-2.5 text-right">Base Freight ₹</th>
                <th className="py-2.5 px-2.5 text-right">Det. Hrs</th>
                <th className="py-2.5 px-2.5 text-right">Detention ₹</th>
                <th className="py-2.5 px-2.5 text-right">Extra/Adj ₹</th>
                <th className="py-2.5 px-2.5 text-right bg-emerald-900">Net Payable ₹</th>
                <th className="py-2.5 px-2.5 text-left">Bill / LR No</th>
                <th className="py-2.5 px-2.5 text-center">Status</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-200">
              {filteredRows.map((r) => {
                const theme = getDemandColorTheme(r.colorCode);
                const bigVar = r.kantaNetMt > 0 && Math.abs(r.varianceKg) > 250;
                return (
                  <tr key={r.demandId} className="hover:bg-slate-50">
                    <td className="py-2 px-2.5 whitespace-nowrap">
                      <button
                        type="button"
                        onClick={() => onLoadDemand(r.demandId)}
                        className="font-mono-num font-bold text-blue-700 hover:underline block"
                      >
                        {r.demandId}
                      </button>
                      <span className="text-[10px] text-slate-500">
                        {formatDisplayDateTime(r.dateTime)}
                      </span>
                    </td>
                    <td className="py-2 px-2.5 whitespace-nowrap">
                      <div className="flex items-center gap-1.5">
                        <span
                          className="px-1.5 py-0.5 rounded text-[10px] font-bold font-mono-num"
                          style={{ backgroundColor: theme.rowFill, color: theme.rowFont }}
                        >
                          {r.colorCode}
                        </span>
                        <span className="font-mono-num font-semibold text-slate-900">
                          {r.vehicleNo}
                        </span>
                      </div>
                      <div className="text-[10px] text-slate-500 mt-0.5">
                        Route {r.route} · {r.totalBags} bags
                      </div>
                    </td>
                    <td className="py-2 px-2">
                      <input
                        type="text"
                        value={r.transporterName}
                        onChange={(e) =>
                          onUpdateLogisticsMeta(r.demandId, { transporterName: e.target.value })
                        }
                        placeholder="Transporter..."
                        className="w-36 px-2 py-1 border border-slate-300 rounded bg-white text-xs"
                      />
                    </td>
                    <td className="py-2 px-2.5 text-right font-mono-num font-medium">
                      {r.plannedMt.toFixed(2)}
                    </td>
                    <td className="py-2 px-2 text-right">
                      <input
                        type="number"
                        min={0}
                        step={0.01}
                        value={demandMeta[r.demandId]?.kantaNetMt || ''}
                        onChange={(e) =>
                          onUpdateLogisticsMeta(r.demandId, {
                            kantaNetMt: Math.max(0, Number(e.target.value) || 0),
                          })
                        }
                        placeholder={r.plannedMt.toFixed(2)}
                        className="w-20 px-1.5 py-1 border border-slate-300 rounded font-mono-num text-right bg-amber-50/40"
                      />
                    </td>
                    <td
                      className={`py-2 px-2.5 text-right font-mono-num font-semibold whitespace-nowrap ${
                        bigVar
                          ? 'text-red-700'
                          : r.varianceKg !== 0
                          ? 'text-amber-700'
                          : 'text-slate-400'
                      }`}
                    >
                      {r.kantaNetMt > 0
                        ? `${r.varianceKg > 0 ? `+${r.varianceKg}` : r.varianceKg}`
                        : '—'}
                    </td>
                    <td className="py-2 px-2 text-right">
                      <input
                        type="number"
                        min={0}
                        step={100}
                        value={demandMeta[r.demandId]?.freightAmount ?? r.baseFreight}
                        onChange={(e) =>
                          onUpdateLogisticsMeta(r.demandId, {
                            freightAmount: Math.max(0, Number(e.target.value) || 0),
                          })
                        }
                        className="w-24 px-1.5 py-1 border border-slate-300 rounded font-mono-num text-right font-semibold bg-white"
                      />
                    </td>
                    <td className="py-2 px-2 text-right">
                      <input
                        type="number"
                        min={0}
                        step={0.5}
                        value={demandMeta[r.demandId]?.detentionHours || ''}
                        onChange={(e) =>
                          onUpdateLogisticsMeta(r.demandId, {
                            detentionHours: Math.max(0, Number(e.target.value) || 0),
                          })
                        }
                        placeholder="0"
                        className="w-14 px-1.5 py-1 border border-slate-300 rounded font-mono-num text-right bg-white"
                      />
                    </td>
                    <td className="py-2 px-2 text-right">
                      <input
                        type="number"
                        min={0}
                        step={100}
                        value={demandMeta[r.demandId]?.detentionCharge || ''}
                        onChange={(e) =>
                          onUpdateLogisticsMeta(r.demandId, {
                            detentionCharge: Math.max(0, Number(e.target.value) || 0),
                          })
                        }
                        placeholder="0"
                        className="w-20 px-1.5 py-1 border border-slate-300 rounded font-mono-num text-right bg-white"
                      />
                    </td>
                    <td className="py-2 px-2 text-right">
                      <input
                        type="number"
                        step={100}
                        value={demandMeta[r.demandId]?.freightAdjustment || ''}
                        onChange={(e) =>
                          onUpdateLogisticsMeta(r.demandId, {
                            freightAdjustment: Number(e.target.value) || 0,
                          })
                        }
                        placeholder="0"
                        className="w-20 px-1.5 py-1 border border-slate-300 rounded font-mono-num text-right bg-white"
                      />
                    </td>
                    <td className="py-2 px-2.5 text-right font-mono-num font-bold text-emerald-800 whitespace-nowrap">
                      ₹{r.netPayable.toLocaleString()}
                    </td>
                    <td className="py-2 px-2">
                      <input
                        type="text"
                        maxLength={40}
                        value={r.freightBillNo}
                        onChange={(e) =>
                          onUpdateLogisticsMeta(r.demandId, { freightBillNo: e.target.value })
                        }
                        placeholder={r.lrChallanNo || 'BILL-NO'}
                        className="w-24 px-2 py-1 border border-slate-300 rounded font-mono-num bg-white"
                      />
                    </td>
                    <td className="py-2 px-2 text-center">
                      <select
                        aria-label={`Settlement status for ${r.demandId}`}
                        value={r.settlementStatus}
                        onChange={(e) =>
                          onUpdateLogisticsMeta(r.demandId, {
                            freightSettlementStatus: e.target.value as FreightSettlementStatus,
                          })
                        }
                        className={`px-2 py-1 rounded text-[11px] font-bold border ${
                          r.settlementStatus === 'SETTLED'
                            ? 'bg-emerald-50 text-emerald-800 border-emerald-300'
                            : r.settlementStatus === 'APPROVED'
                            ? 'bg-blue-50 text-blue-800 border-blue-300'
                            : 'bg-amber-50 text-amber-800 border-amber-300'
                        }`}
                      >
                        <option value="PENDING">PENDING</option>
                        <option value="APPROVED">APPROVED</option>
                        <option value="SETTLED">SETTLED</option>
                      </select>
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      </div>

      <div className="text-[11px] text-slate-500 flex items-center gap-1.5">
        <CheckCircle2 className="w-3.5 h-3.5 text-emerald-600 shrink-0" />
        <span>
          Har Freight, Detention, Kanta Weight aur Bill No edit instantly save &amp; cloud-sync hota hai.
        </span>
      </div>
    </div>
  );
};
