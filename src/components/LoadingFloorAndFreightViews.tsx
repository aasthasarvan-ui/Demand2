import React, { useDeferredValue, useEffect, useMemo, useState } from 'react';
import {
  AlertTriangle,
  Calculator,
  CalendarRange,
  CheckCircle2,
  CheckSquare,
  ChevronDown,
  ChevronUp,
  Clock,
  Eye,
  FileSpreadsheet,
  IndianRupee,
  PackageCheck,
  Plus,
  Search,
  ShieldAlert,
  Square,
  Trash2,
  Truck,
} from 'lucide-react';
import {
  ArchiveRecord,
  CleanedOrderRow,
  DemandLogisticsMeta,
  DockStageId,
  FreightSettlementStatus,
  GateQueueEntry,
  PodStatus,
  RouteFreightRateCard,
  VehicleDirectoryEntry,
} from '../types/demand';
import { getDemandColorTheme } from '../utils/colorEngine';
import {
  buildAllIndividualMatrices,
  formatDisplayDateTime,
  getDemandMetaEntry,
  parseUnitWeightKg,
} from '../utils/demandEngine';
import {
  exportFreightSettlementExcel,
  exportMonthlyMisExcel,
  exportTallyFreightLedgerCsv,
} from '../utils/excelIO';
import {
  buildLoadingChecklistItems,
  buildMonthlyMisSummary,
  buildTransporterFreightLedger,
  computeElapsedLabel,
  getNextGateTokenNo,
  listAvailableArchiveMonths,
} from '../utils/opsEngine';
import { buildKnownVehicleSuggestions } from '../utils/partyVehicleCatalog';
import { AnimatedNumber, TruckStageTrack, VerifiedStampBadge } from './VisualEffects';
import { playSoundFx } from '../utils/soundFx';

const DOCK_STAGES: Array<{
  id: DockStageId;
  label: string;
  activeBtnClass: string;
  badgeClass: string;
}> = [
  {
    id: 'PLANNED',
    label: 'Planned',
    activeBtnClass: 'bg-slate-800 text-white border-slate-800',
    badgeClass: 'bg-slate-100 text-slate-800 border-slate-300',
  },
  {
    id: 'GATE_IN',
    label: 'Gate In',
    activeBtnClass: 'bg-sky-700 text-white border-sky-700',
    badgeClass: 'bg-sky-100 text-sky-900 border-sky-300',
  },
  {
    id: 'LOADING',
    label: 'Loading',
    activeBtnClass: 'bg-blue-700 text-white border-blue-700',
    badgeClass: 'bg-blue-100 text-blue-900 border-blue-300',
  },
  {
    id: 'KANTA',
    label: 'At Kanta',
    activeBtnClass: 'bg-amber-600 text-white border-amber-600',
    badgeClass: 'bg-amber-100 text-amber-950 border-amber-300',
  },
  {
    id: 'OUT',
    label: 'Dispatched Out',
    activeBtnClass: 'bg-emerald-700 text-white border-emerald-700',
    badgeClass: 'bg-emerald-100 text-emerald-900 border-emerald-300',
  },
];

const STAGE_STYLE_BY_ID: Record<DockStageId, (typeof DOCK_STAGES)[number]> = {
  PLANNED: DOCK_STAGES[0],
  GATE_IN: DOCK_STAGES[1],
  LOADING: DOCK_STAGES[2],
  KANTA: DOCK_STAGES[3],
  OUT: DOCK_STAGES[4],
};

const KANTA_GUARD_THRESHOLD_MT = 0.25; // 250 kg variance triggers Misload Guard

/* =========================================================
   3. LIVE GODOWN LOADING SCREEN & MISLOAD GUARD
   ========================================================= */

interface LoadingFloorViewProps {
  archive: ArchiveRecord[];
  demandMeta: Record<string, DemandLogisticsMeta>;
  materialSlocs: Record<string, string>;
  defaultBagWeightKg: number;
  gateQueue?: GateQueueEntry[];
  vehicleDirectory?: VehicleDirectoryEntry[];
  onUpdateGateQueue?: (nextQueue: GateQueueEntry[]) => void;
  onAssignGateTruckToQuickInput?: (entry: GateQueueEntry) => void;
  onUpdateLogisticsMeta: (demandId: string, patch: Partial<DemandLogisticsMeta>) => void;
  onLoadDemand: (demandId: string) => void;
  onGoToQuickInput: () => void;
}

export const LoadingFloorView: React.FC<LoadingFloorViewProps> = React.memo(({
  archive,
  demandMeta,
  materialSlocs,
  defaultBagWeightKg,
  gateQueue = [],
  vehicleDirectory = [],
  onUpdateGateQueue,
  onAssignGateTruckToQuickInput,
  onUpdateLogisticsMeta,
  onLoadDemand,
  onGoToQuickInput,
}) => {
  const [search, setSearch] = useState('');
  const deferredSearch = useDeferredValue(search);
  const [stageFilter, setStageFilter] = useState<'ACTIVE' | 'ALL' | DockStageId>('ACTIVE');
  const [expandedCards, setExpandedCards] = useState<Record<string, boolean>>({});
  const [guardErrorByDemand, setGuardErrorByDemand] = useState<Record<string, string>>({});
  const [showGateForm, setShowGateForm] = useState(false);
  const [gqVeh, setGqVeh] = useState('');
  const [gqDriver, setGqDriver] = useState('');
  const [gqMobile, setGqMobile] = useState('');
  const [gqTransporter, setGqTransporter] = useState('');
  const [gqCapMt, setGqCapMt] = useState<number>(16);
  const [gqNotes, setGqNotes] = useState('');
  const [gqFilter, setGqFilter] = useState<'WAITING' | 'ALL'>('WAITING');

  useEffect(() => {
    const onOpenForm = () => setShowGateForm(true);
    window.addEventListener('gd-open-gate-queue-form', onOpenForm);
    return () => window.removeEventListener('gd-open-gate-queue-form', onOpenForm);
  }, []);

  const knownVehicles = useMemo(
    () => buildKnownVehicleSuggestions(vehicleDirectory, archive),
    [vehicleDirectory, archive]
  );

  const truckCards = useMemo(() => {
    const matrices = buildAllIndividualMatrices(archive);
    return matrices
      .map((matrix) => {
        const meta = getDemandMetaEntry(demandMeta, matrix.demandId);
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
    const planned = truckCards.filter((c) => c.stage === 'PLANNED').length;
    const gateIn = truckCards.filter((c) => c.stage === 'GATE_IN').length;
    const loading = truckCards.filter((c) => c.stage === 'LOADING').length;
    const atKanta = truckCards.filter((c) => c.stage === 'KANTA').length;
    const out = truckCards.filter((c) => c.stage === 'OUT').length;
    const active = truckCards.filter((c) => c.stage !== 'OUT').length;
    const guardAlerts = truckCards.filter((c) => c.hasKantaAlert).length;
    return { active, planned, gateIn, loading, atKanta, out, guardAlerts };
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
        playSoundFx('alert_warn');
        setExpandedCards((prev) => ({ ...prev, [card.matrix.demandId]: true }));
        setGuardErrorByDemand((prev) => ({
          ...prev,
          [card.matrix.demandId]: `Kanta Misload Guard: Variance ${
            card.varianceMt > 0 ? `+${card.varianceMt.toFixed(2)}` : card.varianceMt.toFixed(2)
          } MT (> ±0.25 MT). Pehle Override Reason likhein ya loading re-check karein!`,
        }));
        return;
      }
      if (card.items.length > 0 && card.checkedCount < card.items.length && !reason) {
        playSoundFx('alert_warn');
        setExpandedCards((prev) => ({ ...prev, [card.matrix.demandId]: true }));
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
    playSoundFx(nextStage === 'OUT' ? 'obd_done' : 'scanner_beep');
    onUpdateLogisticsMeta(card.matrix.demandId, {
      dockStage: nextStage,
      stageUpdatedAt: new Date().toISOString(),
    });
  };

  const waitingGateCount = useMemo(
    () => gateQueue.filter((q) => q.status === 'WAITING').length,
    [gateQueue]
  );

  const visibleGateQueue = useMemo(() => {
    const base = gqFilter === 'WAITING' ? gateQueue.filter((q) => q.status === 'WAITING') : gateQueue;
    return [...base].sort((a, b) => {
      if (a.status === 'WAITING' && b.status !== 'WAITING') return -1;
      if (a.status !== 'WAITING' && b.status === 'WAITING') return 1;
      return a.tokenNo - b.tokenNo;
    });
  }, [gateQueue, gqFilter]);

  const handleAddGateToken = (e: React.FormEvent) => {
    e.preventDefault();
    const cleanVeh = gqVeh.trim().toUpperCase();
    if (!cleanVeh || !onUpdateGateQueue) return;
    const tokenNo = getNextGateTokenNo(gateQueue);
    const entry: GateQueueEntry = {
      id: `gq_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
      tokenNo,
      vehicleNo: cleanVeh,
      driverName: gqDriver.trim(),
      driverMobile: gqMobile.trim(),
      transporterName: gqTransporter.trim(),
      capacityMt: Number(gqCapMt) || 0,
      preferredRoute: '',
      reportedAtIso: new Date().toISOString(),
      status: 'WAITING',
      notes: gqNotes.trim() || undefined,
    };
    playSoundFx('scanner_beep');
    onUpdateGateQueue([...gateQueue, entry]);
    setGqVeh('');
    setGqDriver('');
    setGqMobile('');
    setGqTransporter('');
    setGqNotes('');
    setShowGateForm(false);
  };

  const renderGateQueueBoard = () => (
    <section className="no-print bg-white border border-slate-200 rounded-lg overflow-hidden">
      <div className="px-4 py-3 bg-indigo-950 text-white flex flex-wrap items-center justify-between gap-2">
        <div className="flex items-center gap-2">
          <Truck className="w-4 h-4 text-sky-300" />
          <div>
            <h2 className="text-sm font-semibold">
              Empty Truck Gate Queue (Reporting Token #{getNextGateTokenNo(gateQueue)})
            </h2>
            <p className="text-[11px] text-indigo-200">
              {waitingGateCount} gaadi gate par wait kar rahi hai · First-come first-serve demand allot karein
            </p>
          </div>
        </div>
        <div className="flex flex-wrap items-center gap-2">
          <div className="flex items-center bg-indigo-900 rounded p-0.5 text-[11px]">
            <button
              type="button"
              onClick={() => setGqFilter('WAITING')}
              className={`px-2 py-0.5 rounded font-semibold ${
                gqFilter === 'WAITING' ? 'bg-white text-indigo-950' : 'text-indigo-200'
              }`}
            >
              Waiting ({waitingGateCount})
            </button>
            <button
              type="button"
              onClick={() => setGqFilter('ALL')}
              className={`px-2 py-0.5 rounded font-semibold ${
                gqFilter === 'ALL' ? 'bg-white text-indigo-950' : 'text-indigo-200'
              }`}
            >
              All ({gateQueue.length})
            </button>
          </div>
          {onUpdateGateQueue && gateQueue.some((q) => q.status !== 'WAITING') && (
            <button
              type="button"
              onClick={() => onUpdateGateQueue(gateQueue.filter((q) => q.status === 'WAITING'))}
              className="px-2.5 py-1 text-[11px] font-medium bg-indigo-900 hover:bg-indigo-800 rounded border border-indigo-700"
            >
              Clear Done
            </button>
          )}
          {onUpdateGateQueue && (
            <button
              type="button"
              onClick={() => setShowGateForm((v) => !v)}
              className="inline-flex items-center gap-1 px-3 py-1.5 text-xs font-semibold bg-emerald-600 hover:bg-emerald-500 text-white rounded-md"
            >
              <Plus className="w-3.5 h-3.5" />
              {showGateForm ? 'Close Form' : 'Report Empty Truck'}
            </button>
          )}
        </div>
      </div>

      {showGateForm && onUpdateGateQueue && (
        <form
          onSubmit={handleAddGateToken}
          className="p-4 bg-indigo-50/50 border-b border-indigo-200 grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-6 gap-2.5 text-xs items-end"
        >
          <div>
            <label className="block font-medium text-slate-700 mb-1">Gaadi Number *</label>
            <input
              type="text"
              required
              list="gate-queue-veh-list"
              value={gqVeh}
              onChange={(e) => {
                const nextV = e.target.value.toUpperCase();
                setGqVeh(nextV);
                const hit = vehicleDirectory.find((v) => v.vehicleNo.toUpperCase() === nextV.trim());
                if (hit) {
                  if (hit.driverName) setGqDriver(hit.driverName);
                  if (hit.driverMobile) setGqMobile(hit.driverMobile);
                  if (hit.transporterName) setGqTransporter(hit.transporterName);
                  if (hit.defaultCapacityMt > 0) setGqCapMt(hit.defaultCapacityMt);
                }
              }}
              placeholder="HR38X1446"
              className="w-full px-2.5 py-1.5 font-mono-num uppercase border border-slate-300 rounded bg-white"
            />
            <datalist id="gate-queue-veh-list">
              {knownVehicles.map((v) => (
                <option key={v.vehicleNo} value={v.vehicleNo}>
                  {[
                    v.transporterName,
                    v.driverName,
                    v.defaultCapacityMt > 0 ? `${v.defaultCapacityMt}T` : '',
                    v.tripCount > 0 ? `${v.tripCount} trips` : '',
                  ]
                    .filter(Boolean)
                    .join(' · ')}
                </option>
              ))}
            </datalist>
          </div>
          <div>
            <label className="block font-medium text-slate-700 mb-1">Driver Name</label>
            <input
              type="text"
              value={gqDriver}
              onChange={(e) => setGqDriver(e.target.value)}
              placeholder="e.g. Suresh"
              className="w-full px-2.5 py-1.5 border border-slate-300 rounded bg-white"
            />
          </div>
          <div>
            <label className="block font-medium text-slate-700 mb-1">Driver Mobile</label>
            <input
              type="tel"
              value={gqMobile}
              onChange={(e) => setGqMobile(e.target.value)}
              placeholder="98XXXXXXXX"
              className="w-full px-2.5 py-1.5 font-mono-num border border-slate-300 rounded bg-white"
            />
          </div>
          <div>
            <label className="block font-medium text-slate-700 mb-1">Transporter</label>
            <input
              type="text"
              value={gqTransporter}
              onChange={(e) => setGqTransporter(e.target.value)}
              placeholder="Transport Co."
              className="w-full px-2.5 py-1.5 border border-slate-300 rounded bg-white"
            />
          </div>
          <div>
            <label className="block font-medium text-slate-700 mb-1">Cap (MT) / Note</label>
            <div className="flex gap-1.5">
              <input
                type="number"
                min={0}
                value={gqCapMt || ''}
                onChange={(e) => setGqCapMt(Math.max(0, Number(e.target.value) || 0))}
                placeholder="16"
                className="w-16 px-2 py-1.5 font-mono-num border border-slate-300 rounded bg-white"
              />
              <input
                type="text"
                value={gqNotes}
                onChange={(e) => setGqNotes(e.target.value)}
                placeholder="Gate remark"
                className="flex-1 min-w-0 px-2 py-1.5 border border-slate-300 rounded bg-white"
              />
            </div>
          </div>
          <div>
            <button
              type="submit"
              className="w-full px-3 py-1.5 font-semibold text-white bg-indigo-700 hover:bg-indigo-800 rounded"
            >
              Issue Token #{getNextGateTokenNo(gateQueue)}
            </button>
          </div>
        </form>
      )}

      {visibleGateQueue.length === 0 ? (
        <div className="px-4 py-4 text-xs text-slate-500 text-center">
          Abhi koi khaali gaadi waiting queue mein nahi hai. &ldquo;Report Empty Truck&rdquo; par click karke Token #1 issue karein.
        </div>
      ) : (
        <div className="overflow-x-auto">
          <table className="w-full border-collapse text-xs">
            <thead>
              <tr className="bg-slate-100 text-slate-700 border-b border-slate-200">
                <th className="px-3 py-2 text-center">Token</th>
                <th className="px-3 py-2 text-left">Gaadi No</th>
                <th className="px-3 py-2 text-left">Driver / Mobile</th>
                <th className="px-3 py-2 text-left">Transporter</th>
                <th className="px-3 py-2 text-center">Cap</th>
                <th className="px-3 py-2 text-left">Reported / Wait</th>
                <th className="px-3 py-2 text-center">Status</th>
                <th className="px-3 py-2 text-right">Actions</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {visibleGateQueue.map((q) => {
                const waitLbl = computeElapsedLabel(q.reportedAtIso);
                return (
                  <tr
                    key={q.id}
                    className={q.status === 'WAITING' ? 'hover:bg-indigo-50/30' : 'bg-slate-50/70 text-slate-500'}
                  >
                    <td className="px-3 py-2 text-center">
                      <span className="inline-block px-2 py-0.5 rounded font-mono-num font-bold bg-indigo-100 text-indigo-900 border border-indigo-200">
                        #{q.tokenNo}
                      </span>
                    </td>
                    <td className="px-3 py-2 font-mono-num font-bold text-slate-900">
                      {q.vehicleNo}
                      {q.notes && <div className="text-[10px] font-normal text-slate-500">{q.notes}</div>}
                    </td>
                    <td className="px-3 py-2">
                      <span>{q.driverName || '—'}</span>
                      {q.driverMobile && (
                        <span className="font-mono-num text-slate-500 ml-1.5">{q.driverMobile}</span>
                      )}
                    </td>
                    <td className="px-3 py-2">{q.transporterName || '—'}</td>
                    <td className="px-3 py-2 text-center font-mono-num">
                      {q.capacityMt ? `${q.capacityMt} MT` : '—'}
                    </td>
                    <td className="px-3 py-2 font-mono-num">
                      <span>{formatDisplayDateTime(q.reportedAtIso)}</span>
                      {waitLbl && q.status === 'WAITING' && (
                        <span className="ml-1.5 px-1.5 py-0.5 rounded bg-amber-100 text-amber-900 text-[10px] font-semibold">
                          Wait {waitLbl}
                        </span>
                      )}
                    </td>
                    <td className="px-3 py-2 text-center">
                      <span
                        className={`px-2 py-0.5 rounded text-[10px] font-bold ${
                          q.status === 'WAITING'
                            ? 'bg-emerald-100 text-emerald-800 border border-emerald-200'
                            : q.status === 'ASSIGNED'
                            ? 'bg-blue-100 text-blue-800'
                            : 'bg-slate-200 text-slate-700'
                        }`}
                      >
                        {q.status}
                      </span>
                    </td>
                    <td className="px-3 py-2 text-right whitespace-nowrap space-x-1.5">
                      {q.status === 'WAITING' && onAssignGateTruckToQuickInput && (
                        <button
                          type="button"
                          onClick={() => onAssignGateTruckToQuickInput(q)}
                          className="px-2.5 py-1 text-[11px] font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded"
                        >
                          Assign Demand →
                        </button>
                      )}
                      {onUpdateGateQueue && q.status === 'WAITING' && (
                        <button
                          type="button"
                          onClick={() =>
                            onUpdateGateQueue(
                              gateQueue.map((item) =>
                                item.id === q.id ? { ...item, status: 'LEFT' } : item
                              )
                            )
                          }
                          className="px-2 py-1 text-[11px] font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-100 rounded"
                        >
                          Left
                        </button>
                      )}
                      {onUpdateGateQueue && q.status !== 'WAITING' && (
                        <button
                          type="button"
                          onClick={() =>
                            onUpdateGateQueue(
                              gateQueue.map((item) =>
                                item.id === q.id ? { ...item, status: 'WAITING' } : item
                              )
                            )
                          }
                          className="px-2 py-1 text-[11px] font-medium text-blue-700 bg-white border border-blue-200 hover:bg-blue-50 rounded"
                        >
                          Re-Queue
                        </button>
                      )}
                      {onUpdateGateQueue && (
                        <button
                          type="button"
                          onClick={() =>
                            onUpdateGateQueue(gateQueue.filter((item) => item.id !== q.id))
                          }
                          title="Delete Gate Queue Token"
                          aria-label={`Delete token ${q.tokenNo}`}
                          className="p-1 text-red-600 hover:bg-red-50 rounded align-middle"
                        >
                          <Trash2 className="w-3.5 h-3.5" />
                        </button>
                      )}
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      )}
    </section>
  );

  if (archive.length === 0) {
    return (
      <div className="space-y-4">
        {renderGateQueueBoard()}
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
      </div>
    );
  }

  return (
    <div className="space-y-4">
      {renderGateQueueBoard()}
      {/* KPI Header */}
      <div className="grid grid-cols-2 lg:grid-cols-4 border border-slate-200 bg-white rounded-lg divide-y lg:divide-y-0 lg:divide-x divide-slate-200">
        <div className="p-3.5">
          <div className="text-[11px] font-medium text-slate-500">Active Yard Trucks</div>
          <div className="mt-1 text-2xl font-bold font-mono-num text-slate-900">
            <AnimatedNumber value={stats.active} />
          </div>
        </div>
        <div className="p-3.5">
          <div className="text-[11px] font-medium text-blue-700">Currently Loading</div>
          <div className="mt-1 text-2xl font-bold font-mono-num text-blue-700">
            <AnimatedNumber value={stats.loading} />
          </div>
        </div>
        <div className="p-3.5">
          <div className="text-[11px] font-medium text-amber-700">At Weighbridge (Kanta)</div>
          <div className="mt-1 text-2xl font-bold font-mono-num text-amber-700">
            <AnimatedNumber value={stats.atKanta} />
          </div>
        </div>
        <div className={`p-3.5 ${stats.guardAlerts > 0 ? 'gd-radar-pulse bg-red-50/40' : ''}`}>
          <div className="text-[11px] font-medium text-red-700">Kanta Misload Alerts (&gt;250kg)</div>
          <div className="mt-1 text-2xl font-bold font-mono-num text-red-700">
            <AnimatedNumber value={stats.guardAlerts} />
          </div>
        </div>
      </div>

      {/* Filter Bar */}
      <div className="no-print bg-white border border-slate-200 rounded-lg px-4 py-3 flex flex-wrap items-center justify-between gap-3">
        <div className="flex flex-wrap items-center gap-1.5">
          {(
            [
              { id: 'ACTIVE', label: `Yard Active (${stats.active})`, activeClass: 'bg-slate-900 text-white border-slate-900' },
              { id: 'PLANNED', label: `Planned (${stats.planned})`, activeClass: STAGE_STYLE_BY_ID.PLANNED.activeBtnClass },
              { id: 'GATE_IN', label: `Gate In (${stats.gateIn})`, activeClass: STAGE_STYLE_BY_ID.GATE_IN.activeBtnClass },
              { id: 'LOADING', label: `Loading (${stats.loading})`, activeClass: STAGE_STYLE_BY_ID.LOADING.activeBtnClass },
              { id: 'KANTA', label: `At Kanta (${stats.atKanta})`, activeClass: STAGE_STYLE_BY_ID.KANTA.activeBtnClass },
              { id: 'OUT', label: `Dispatched OUT (${stats.out})`, activeClass: STAGE_STYLE_BY_ID.OUT.activeBtnClass },
              { id: 'ALL', label: `All (${truckCards.length})`, activeClass: 'bg-slate-900 text-white border-slate-900' },
            ] as const
          ).map((f) => (
            <button
              key={f.id}
              type="button"
              onClick={() => setStageFilter(f.id)}
              className={`px-2.5 py-1 text-xs font-medium rounded-md border transition-colors ${
                stageFilter === f.id
                  ? f.activeClass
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
        <div className="bg-white border border-slate-200 rounded-lg p-10 text-center text-sm text-slate-500 space-y-3">
          <div>
            Is filter (<strong className="text-slate-700">{stageFilter}</strong>) mein koi truck nahi hai.
          </div>
          <div className="flex flex-wrap items-center justify-center gap-2">
            {stageFilter !== 'ACTIVE' && (
              <button
                type="button"
                onClick={() => setStageFilter('ACTIVE')}
                className="px-3 py-1.5 text-xs font-semibold text-white bg-slate-900 hover:bg-slate-800 rounded-md"
              >
                Show Yard Active ({stats.active})
              </button>
            )}
            {stageFilter !== 'ALL' && (
              <button
                type="button"
                onClick={() => setStageFilter('ALL')}
                className="px-3 py-1.5 text-xs font-medium text-slate-700 bg-slate-100 hover:bg-slate-200 rounded-md border border-slate-300"
              >
                Show All ({truckCards.length})
              </button>
            )}
            {search.trim() && (
              <button
                type="button"
                onClick={() => setSearch('')}
                className="px-3 py-1.5 text-xs font-medium text-blue-700 bg-blue-50 hover:bg-blue-100 rounded-md border border-blue-200"
              >
                Clear Search
              </button>
            )}
          </div>
        </div>
      ) : (
        <div className="space-y-3">
          {filteredCards.map((card) => {
            const theme = getDemandColorTheme(card.matrix.colorCode);
            const stageMeta = STAGE_STYLE_BY_ID[card.stage];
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
                    {card.stage === 'OUT' ? (
                      <VerifiedStampBadge label="Dispatched Out" tone="emerald" />
                    ) : (
                      <span
                        className={`inline-flex items-center px-2 py-0.5 rounded border text-[10px] font-bold uppercase tracking-wide ${stageMeta.badgeClass}`}
                      >
                        {stageMeta.label}
                      </span>
                    )}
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
                              ? st.activeBtnClass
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

                {/* Gliding Truck Stage Progress Track */}
                <div className="px-4 pt-1.5 border-b border-slate-100 bg-white">
                  <TruckStageTrack
                    compact
                    stage={card.stage}
                    onSelectStage={(nextStage) => handleStageTransition(card, nextStage)}
                  />
                </div>

                {/* Progress + Kanta Quick Strip */}
                <div
                  className={`px-4 py-2.5 flex flex-wrap items-center justify-between gap-4 text-xs transition-colors ${
                    card.stage === 'KANTA'
                      ? 'bg-amber-50/90 border-b border-amber-200'
                      : 'bg-slate-50/70'
                  }`}
                >
                  <div className="flex items-center gap-3 min-w-[220px] flex-1">
                    <span className="font-mono-num font-semibold text-slate-700 whitespace-nowrap">
                      Loaded {card.checkedCount}/{card.items.length} ({card.progressPct}%)
                    </span>
                    <div className="flex-1 h-2 bg-slate-200 rounded-full overflow-hidden max-w-xs">
                      <div
                        className={`gd-gauge-fill h-full ${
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

                {/* Gate OUT POD & Shortage / Return Tracker */}
                {card.stage === 'OUT' && (
                  <div className="px-4 py-2 bg-emerald-50/70 border-t border-emerald-200 flex flex-wrap items-center gap-3 text-xs">
                    <span className="font-semibold text-emerald-950">POD Receipt:</span>
                    <select
                      aria-label={`POD status for ${card.matrix.demandId}`}
                      value={card.meta?.podStatus || 'PENDING'}
                      onChange={(e) =>
                        onUpdateLogisticsMeta(card.matrix.demandId, {
                          podStatus: e.target.value as PodStatus,
                          podReceivedAt:
                            e.target.value !== 'PENDING'
                              ? card.meta?.podReceivedAt || new Date().toISOString()
                              : undefined,
                        })
                      }
                      className="px-2 py-1 border border-emerald-300 rounded bg-white font-semibold text-xs"
                    >
                      <option value="PENDING">PENDING</option>
                      <option value="RECEIVED">POD RECEIVED</option>
                      <option value="SHORTAGE">SHORTAGE REPORTED</option>
                      <option value="RETURNED">GOODS RETURNED</option>
                    </select>
                    <label className="inline-flex items-center gap-1 text-slate-700">
                      <span>Short Bags:</span>
                      <input
                        type="number"
                        min={0}
                        value={card.meta?.podShortageBags || ''}
                        onChange={(e) =>
                          onUpdateLogisticsMeta(card.matrix.demandId, {
                            podShortageBags: Math.max(0, Number(e.target.value) || 0),
                          })
                        }
                        placeholder="0"
                        className="w-16 px-1.5 py-1 border border-slate-300 rounded bg-white font-mono-num text-right"
                      />
                    </label>
                    <label className="inline-flex items-center gap-1 text-slate-700">
                      <span>Return Bags:</span>
                      <input
                        type="number"
                        min={0}
                        value={card.meta?.podReturnBags || ''}
                        onChange={(e) =>
                          onUpdateLogisticsMeta(card.matrix.demandId, {
                            podReturnBags: Math.max(0, Number(e.target.value) || 0),
                          })
                        }
                        placeholder="0"
                        className="w-16 px-1.5 py-1 border border-slate-300 rounded bg-white font-mono-num text-right"
                      />
                    </label>
                    <input
                      type="text"
                      value={card.meta?.podNote || ''}
                      onChange={(e) =>
                        onUpdateLogisticsMeta(card.matrix.demandId, { podNote: e.target.value })
                      }
                      placeholder="POD / Damage / Shortage remark..."
                      className="flex-1 min-w-[180px] px-2 py-1 border border-slate-300 rounded bg-white"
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
});

/* =========================================================
   4. TRANSPORTER FREIGHT & KANTA BILLING SETTLEMENT LEDGER
   ========================================================= */

interface FreightSettlementViewProps {
  archive: ArchiveRecord[];
  cleanedData?: CleanedOrderRow[];
  demandMeta: Record<string, DemandLogisticsMeta>;
  vehicleDirectory: VehicleDirectoryEntry[];
  routeRateCards?: RouteFreightRateCard[];
  defaultBagWeightKg: number;
  onUpdateLogisticsMeta: (demandId: string, patch: Partial<DemandLogisticsMeta>) => void;
  onLoadDemand: (demandId: string) => void;
  onGoToQuickInput: () => void;
  onOpenCalculatorForDemand?: (demandId: string, vehicleNo: string) => void;
}

export const FreightSettlementView: React.FC<FreightSettlementViewProps> = React.memo(({
  archive,
  cleanedData = [],
  demandMeta,
  vehicleDirectory,
  routeRateCards = [],
  defaultBagWeightKg,
  onUpdateLogisticsMeta,
  onLoadDemand,
  onGoToQuickInput,
  onOpenCalculatorForDemand,
}) => {
  const [viewMode, setViewMode] = useState<'LEDGER' | 'MONTHLY_MIS'>('LEDGER');
  const availableMonths = useMemo(() => listAvailableArchiveMonths(archive), [archive]);
  const [selectedMonth, setSelectedMonth] = useState<string>('ALL');
  const [search, setSearch] = useState('');
  const deferredSearch = useDeferredValue(search);
  const [statusFilter, setStatusFilter] = useState<
    'ALL' | FreightSettlementStatus | 'OVER_RATE' | 'POD_PENDING'
  >('ALL');
  const [transporterFilter, setTransporterFilter] = useState<string>('ALL');
  const [quickRateMode, setQuickRateMode] = useState<'PER_BAG' | 'PER_MT'>('PER_BAG');
  const [quickRateInput, setQuickRateInput] = useState<string>('30');

  const misReport = useMemo(
    () =>
      buildMonthlyMisSummary({
        archive,
        cleanedData,
        demandMeta,
        vehicleDirectory,
        monthKey: selectedMonth,
        defaultBagWeightKg,
      }),
    [archive, cleanedData, demandMeta, vehicleDirectory, selectedMonth, defaultBagWeightKg]
  );

  const allRows = useMemo(
    () =>
      buildTransporterFreightLedger({
        archive,
        demandMeta,
        vehicleDirectory,
        routeRateCards,
        defaultBagWeightKg,
      }),
    [archive, demandMeta, vehicleDirectory, routeRateCards, defaultBagWeightKg]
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
      if (statusFilter === 'OVER_RATE') {
        if (!r.isOverRate) return false;
      } else if (statusFilter === 'POD_PENDING') {
        if (r.podStatus !== 'PENDING') return false;
      } else if (statusFilter !== 'ALL' && r.settlementStatus !== statusFilter) {
        return false;
      }
      if (transporterFilter !== 'ALL' && r.transporterName !== transporterFilter) return false;
      if (!q) return true;
      return (
        r.demandId.toLowerCase().includes(q) ||
        r.vehicleNo.toLowerCase().includes(q) ||
        r.colorCode.toLowerCase().includes(q) ||
        r.route.toLowerCase().includes(q) ||
        r.transporterName.toLowerCase().includes(q) ||
        r.freightBillNo.toLowerCase().includes(q) ||
        r.kantaSlipNo.toLowerCase().includes(q) ||
        r.lrChallanNo.toLowerCase().includes(q) ||
        (r.paymentUtrNo || '').toLowerCase().includes(q)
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
        (Number(getDemandMetaEntry(demandMeta, r.demandId)?.freightAmount) || 0) <= 0 &&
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

  const handleApplyQuickRateToVisible = () => {
    const rate = Math.max(0, Number(quickRateInput) || 0);
    if (rate <= 0) return;
    let updated = 0;
    for (const r of filteredRows) {
      const existingRate = Number(getDemandMetaEntry(demandMeta, r.demandId)?.freightAmount) || 0;
      if (existingRate > 0) continue;
      const effMt = r.kantaNetMt > 0 ? r.kantaNetMt : r.plannedMt;
      const amt =
        quickRateMode === 'PER_BAG'
          ? Math.round(rate * 20 * effMt)
          : Math.round(rate * effMt);
      if (amt > 0) {
        onUpdateLogisticsMeta(r.demandId, { freightAmount: amt });
        updated += 1;
      }
    }
    if (updated > 0) playSoundFx('demand_created');
  };

  const handleAutoFillFromMaster = () => {
    for (const r of filteredRows) {
      const existingRate = Number(getDemandMetaEntry(demandMeta, r.demandId)?.freightAmount) || 0;
      if (existingRate <= 0 && r.masterSuggestedFreight > 0) {
        onUpdateLogisticsMeta(r.demandId, {
          freightAmount: r.masterSuggestedFreight,
          transporterName: r.transporterName,
        });
      }
    }
  };

  const filteredMasterVehicles = useMemo(() => {
    const q = deferredSearch.trim().toLowerCase();
    const list = vehicleDirectory || [];
    if (!q) return list;
    return list.filter(
      (v) =>
        v.vehicleNo.toLowerCase().includes(q) ||
        (v.transporterName || '').toLowerCase().includes(q) ||
        (v.driverName || '').toLowerCase().includes(q)
    );
  }, [vehicleDirectory, deferredSearch]);

  if (archive.length === 0) {
    return (
      <div className="space-y-4">
        <div className="no-print bg-white border border-slate-200 rounded-lg px-4 py-3 flex flex-wrap items-center justify-between gap-3">
          <div>
            <h2 className="text-sm font-semibold text-slate-900">
              Freight &amp; Vehicle Rate Search
            </h2>
            <p className="text-xs text-slate-500">
              Active archived demands abhi empty hain — saved Vehicle Master freight rates search karke seedha Calculator me kholein.
            </p>
          </div>
          <div className="flex flex-wrap items-center gap-2">
            <div className="relative">
              <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
              <input
                type="text"
                value={search}
                onChange={(e) => setSearch(e.target.value)}
                placeholder="Search Gaadi No, Transporter, Driver..."
                className="pl-8 pr-7 py-1.5 text-xs border border-slate-300 rounded-md w-64 focus:outline-none focus:ring-2 focus:ring-blue-600"
              />
              {search && (
                <button
                  type="button"
                  onClick={() => setSearch('')}
                  title="Clear search"
                  className="absolute right-2 top-1/2 -translate-y-1/2 text-xs text-slate-400 hover:text-slate-700"
                >
                  ✕
                </button>
              )}
            </div>
            <button
              type="button"
              onClick={onGoToQuickInput}
              className="px-3.5 py-1.5 text-xs font-medium text-white bg-blue-700 hover:bg-blue-800 rounded-md"
            >
              Go to Quick Input
            </button>
          </div>
        </div>

        {filteredMasterVehicles.length > 0 ? (
          <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
            <div className="overflow-x-auto">
              <table className="w-full border-collapse text-xs">
                <thead>
                  <tr className="bg-slate-900 text-white">
                    <th className="py-2 px-3 text-left">Vehicle No</th>
                    <th className="py-2 px-3 text-left">Transporter</th>
                    <th className="py-2 px-3 text-left">Driver</th>
                    <th className="py-2 px-3 text-right">Cap (MT)</th>
                    <th className="py-2 px-3 text-right">Saved Freight Rate</th>
                    <th className="py-2 px-3 text-center">Calculator</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-200">
                  {filteredMasterVehicles.map((v) => (
                    <tr key={v.id} className="hover:bg-slate-50">
                      <td className="py-2 px-3 font-mono-num font-bold text-slate-900">
                        {v.vehicleNo}
                      </td>
                      <td className="py-2 px-3">{v.transporterName || '—'}</td>
                      <td className="py-2 px-3">{v.driverName || '—'}</td>
                      <td className="py-2 px-3 text-right font-mono-num">
                        {v.defaultCapacityMt > 0 ? `${v.defaultCapacityMt} MT` : '—'}
                      </td>
                      <td className="py-2 px-3 text-right font-mono-num font-semibold text-indigo-800">
                        {v.freightRate > 0
                          ? v.freightMode === 'PER_BAG'
                            ? `₹${v.freightRate}/Bag`
                            : v.freightMode === 'PER_MT'
                            ? `₹${v.freightRate}/MT`
                            : `₹${v.freightRate.toLocaleString('en-IN')} Fixed`
                          : '—'}
                      </td>
                      <td className="py-2 px-3 text-center">
                        {onOpenCalculatorForDemand && (
                          <button
                            type="button"
                            onClick={() => onOpenCalculatorForDemand('', v.vehicleNo)}
                            className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold text-indigo-800 bg-indigo-50 border border-indigo-200 hover:bg-indigo-100 rounded"
                          >
                            <Calculator className="w-3 h-3" />
                            Open Calc
                          </button>
                        )}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        ) : (
          <div className="bg-white border border-slate-200 rounded-lg p-10 text-center">
            <IndianRupee className="w-8 h-8 text-emerald-700 mx-auto mb-2" />
            <h2 className="text-base font-semibold text-slate-900">
              {search.trim() ? 'No Matching Vehicle Found' : 'Freight & Kanta Ledger Empty'}
            </h2>
            <p className="text-xs text-slate-500 mt-1 max-w-md mx-auto">
              {search.trim()
                ? `"${search}" se match karta koi vehicle ya archived demand nahi mila.`
                : 'Archived demands generate hote hi har gaadi ka transporter freight, detention aur settlement bill yahan manage hoga.'}
            </p>
          </div>
        )}
      </div>
    );
  }

  return (
    <div className="space-y-4">
      {/* Sub-View Switcher: Daily Freight Ledger vs Monthly MIS Report */}
      <div className="no-print bg-white border border-slate-200 rounded-lg px-4 py-2.5 flex flex-wrap items-center justify-between gap-3">
        <div className="flex items-center gap-1.5 p-1 bg-slate-100 rounded-md">
          <button
            type="button"
            onClick={() => setViewMode('LEDGER')}
            className={`gd-subtab-btn inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded transition-colors ${
              viewMode === 'LEDGER'
                ? 'bg-white text-slate-900 shadow-xs'
                : 'text-slate-600 hover:text-slate-900'
            }`}
          >
            <IndianRupee className="w-3.5 h-3.5 text-emerald-700" />
            Freight &amp; Kanta Ledger
          </button>
          <button
            type="button"
            onClick={() => setViewMode('MONTHLY_MIS')}
            className={`gd-subtab-btn inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded transition-colors ${
              viewMode === 'MONTHLY_MIS'
                ? 'bg-white text-slate-900 shadow-xs'
                : 'text-slate-600 hover:text-slate-900'
            }`}
          >
            <CalendarRange className="w-3.5 h-3.5 text-blue-700" />
            Monthly MIS (Route · Transporter · Party)
          </button>
        </div>

        {viewMode === 'MONTHLY_MIS' && (
          <div className="flex flex-wrap items-center gap-2">
            <select
              aria-label="Filter MIS by Month"
              value={selectedMonth}
              onChange={(e) => setSelectedMonth(e.target.value)}
              className="px-2.5 py-1.5 text-xs border border-slate-300 rounded-md bg-white font-medium"
            >
              <option value="ALL">All Months ({archive.length} lines)</option>
              {availableMonths.map((mk) => (
                <option key={mk} value={mk}>
                  {mk}
                </option>
              ))}
            </select>
            <button
              type="button"
              onClick={() => void exportMonthlyMisExcel(misReport)}
              className="inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md"
            >
              <FileSpreadsheet className="w-3.5 h-3.5" />
              Export Monthly MIS (.xlsx)
            </button>
          </div>
        )}
      </div>

      {viewMode === 'MONTHLY_MIS' ? (
        <div className="space-y-4">
          {/* Monthly MIS KPIs */}
          <div className="grid grid-cols-2 lg:grid-cols-4 border border-slate-200 bg-white rounded-lg divide-y lg:divide-y-0 lg:divide-x divide-slate-200">
            <div className="p-3.5">
              <div className="text-[11px] font-medium text-slate-500">
                Demands &amp; Vehicles ({misReport.monthLabel})
              </div>
              <div className="mt-1 text-xl font-bold font-mono-num text-slate-900">
                {misReport.totalDemands} trips · {misReport.totalVehicles} trucks
              </div>
              <div className="text-[11px] text-slate-500 mt-0.5">
                {misReport.sapPunchedCount} Punched · {misReport.gateOutCount} Gate Out
              </div>
            </div>
            <div className="p-3.5">
              <div className="text-[11px] font-medium text-slate-500">Total Dispatch Tonnage</div>
              <div className="mt-1 text-xl font-bold font-mono-num text-blue-700">
                {misReport.totalPlannedMt.toFixed(2)} MT
              </div>
              <div className="text-[11px] text-slate-500 mt-0.5 font-mono-num">
                {misReport.totalBags.toLocaleString()} bags · Kanta {misReport.totalKantaMt.toFixed(2)} MT
              </div>
            </div>
            <div className="p-3.5">
              <div className="text-[11px] font-medium text-slate-500">Net Freight Payable</div>
              <div className="mt-1 text-xl font-bold font-mono-num text-slate-900">
                ₹{misReport.totalNetPayable.toLocaleString()}
              </div>
              <div className="text-[11px] text-slate-500 mt-0.5 font-mono-num">
                Base ₹{misReport.totalBaseFreight.toLocaleString()} + Det ₹{misReport.totalDetention.toLocaleString()}
              </div>
            </div>
            <div className="p-3.5">
              <div className="text-[11px] font-medium text-slate-500">Settled vs Pending</div>
              <div className="mt-1 text-xs font-mono-num space-y-0.5">
                <div className="text-sm font-bold text-emerald-700">
                  Settled: ₹{misReport.settledAmount.toLocaleString()}
                </div>
                <div className="text-sm font-semibold text-red-700">
                  Pending: ₹{misReport.pendingAmount.toLocaleString()}
                </div>
              </div>
            </div>
          </div>

          {/* Transporter Billing Summary */}
          <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
            <div className="px-4 py-2.5 bg-slate-900 text-white text-xs font-semibold flex items-center justify-between">
              <span>Transporter-Wise Freight Billing Summary ({misReport.transporters.length})</span>
              <span className="font-mono-num text-slate-300">{misReport.monthLabel}</span>
            </div>
            <div className="overflow-x-auto">
              <table className="w-full border-collapse text-xs">
                <thead>
                  <tr className="bg-slate-100 text-slate-700 border-b border-slate-200">
                    <th className="px-3 py-2 text-left">Transporter</th>
                    <th className="px-3 py-2 text-right">Trips</th>
                    <th className="px-3 py-2 text-right">Trucks</th>
                    <th className="px-3 py-2 text-right">Bags</th>
                    <th className="px-3 py-2 text-right">Planned MT</th>
                    <th className="px-3 py-2 text-right">Kanta MT</th>
                    <th className="px-3 py-2 text-right">Base ₹</th>
                    <th className="px-3 py-2 text-right">Det + Adj ₹</th>
                    <th className="px-3 py-2 text-right">Net Payable ₹</th>
                    <th className="px-3 py-2 text-right">Pending ₹</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {misReport.transporters.map((t) => (
                    <tr key={t.transporterName} className="hover:bg-slate-50">
                      <td className="px-3 py-2 font-semibold text-slate-900">{t.transporterName}</td>
                      <td className="px-3 py-2 text-right font-mono-num">{t.tripsCount}</td>
                      <td className="px-3 py-2 text-right font-mono-num">{t.vehiclesCount}</td>
                      <td className="px-3 py-2 text-right font-mono-num">{t.totalBags.toLocaleString()}</td>
                      <td className="px-3 py-2 text-right font-mono-num">{t.plannedMt.toFixed(2)}</td>
                      <td className="px-3 py-2 text-right font-mono-num">{t.kantaMt.toFixed(2)}</td>
                      <td className="px-3 py-2 text-right font-mono-num">₹{t.baseFreight.toLocaleString()}</td>
                      <td className="px-3 py-2 text-right font-mono-num">
                        ₹{(t.detentionCharge + t.freightAdjustment).toLocaleString()}
                      </td>
                      <td className="px-3 py-2 text-right font-mono-num font-bold text-slate-900">
                        ₹{t.netPayable.toLocaleString()}
                      </td>
                      <td className="px-3 py-2 text-right font-mono-num font-semibold text-red-700">
                        ₹{t.pendingAmount.toLocaleString()}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>

          <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
            {/* Route-Wise Volume */}
            <div className="min-w-0 bg-white border border-slate-200 rounded-lg overflow-hidden">
              <div className="px-4 py-2.5 bg-teal-900 text-white text-xs font-semibold">
                Route-Wise Total MT &amp; Share ({misReport.routes.length} routes)
              </div>
              <div className="overflow-x-auto max-h-80">
                <table className="w-full border-collapse text-xs">
                  <thead>
                    <tr className="bg-slate-100 text-slate-700 border-b border-slate-200">
                      <th className="px-3 py-2 text-left">Route</th>
                      <th className="px-3 py-2 text-right">Trips</th>
                      <th className="px-3 py-2 text-right">Bags</th>
                      <th className="px-3 py-2 text-right">Planned MT</th>
                      <th className="px-3 py-2 text-right">Share %</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {misReport.routes.map((rt) => (
                      <tr key={rt.route} className="hover:bg-slate-50">
                        <td className="px-3 py-2 font-mono-num font-semibold text-slate-900">{rt.route}</td>
                        <td className="px-3 py-2 text-right font-mono-num">{rt.demandsCount}</td>
                        <td className="px-3 py-2 text-right font-mono-num">{rt.totalBags.toLocaleString()}</td>
                        <td className="px-3 py-2 text-right font-mono-num font-bold text-teal-800">
                          {rt.plannedMt.toFixed(2)} MT
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num">{rt.sharePct.toFixed(1)}%</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>

            {/* Party-Wise Dispatch History */}
            <div className="min-w-0 bg-white border border-slate-200 rounded-lg overflow-hidden">
              <div className="px-4 py-2.5 bg-blue-900 text-white text-xs font-semibold">
                Party-Wise Dispatch Ranking ({misReport.parties.length} dealers)
              </div>
              <div className="overflow-x-auto max-h-80">
                <table className="w-full border-collapse text-xs">
                  <thead>
                    <tr className="bg-slate-100 text-slate-700 border-b border-slate-200">
                      <th className="px-3 py-2 text-left">Party / DR</th>
                      <th className="px-3 py-2 text-center">Route</th>
                      <th className="px-3 py-2 text-right">Trips</th>
                      <th className="px-3 py-2 text-right">Bags</th>
                      <th className="px-3 py-2 text-right">MT</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {misReport.parties.map((p) => (
                      <tr key={`${p.drCode}_${p.partyName}`} className="hover:bg-slate-50">
                        <td className="px-3 py-2">
                          <div className="font-semibold text-slate-900 flex flex-wrap items-center gap-1.5">
                            <span>{p.partyName}</span>
                            {p.creditBlock && (
                              <span className="px-1.5 py-0.5 rounded bg-red-100 text-red-800 border border-red-200 text-[10px] font-bold">
                                {p.creditBlock}
                                {p.overdueDays ? ` (${p.overdueDays}d)` : ''}
                              </span>
                            )}
                          </div>
                          <div className="text-[10px] font-mono-num text-slate-500">
                            {p.agNo ? `AG ${p.agNo} · ` : ''}
                            {p.drCode}
                          </div>
                        </td>
                        <td className="px-3 py-2 text-center font-mono-num">{p.route}</td>
                        <td className="px-3 py-2 text-right font-mono-num">{p.demandsCount}</td>
                        <td className="px-3 py-2 text-right font-mono-num">{p.totalBags.toLocaleString()}</td>
                        <td className="px-3 py-2 text-right font-mono-num font-bold text-blue-800">
                          {p.totalMt.toFixed(2)} MT
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          </div>
        </div>
      ) : (
        <>
          {/* Controls & Search Bar ALWAYS visible at top */}
          <div className="no-print bg-white border border-slate-200 rounded-lg px-4 py-3 flex flex-wrap items-center justify-between gap-3">
            <div className="flex flex-wrap items-center gap-2">
              <div className="relative">
                <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
                <input
                  type="text"
                  value={search}
                  onChange={(e) => setSearch(e.target.value)}
                  placeholder="Search Gaadi, Route, Transporter, Bill..."
                  className="pl-8 pr-7 py-1.5 text-xs border border-slate-300 rounded-md w-60 focus:outline-none focus:ring-2 focus:ring-blue-600"
                />
                {search && (
                  <button
                    type="button"
                    onClick={() => setSearch('')}
                    title="Clear search"
                    className="absolute right-2 top-1/2 -translate-y-1/2 text-xs text-slate-400 hover:text-slate-700"
                  >
                    ✕
                  </button>
                )}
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

              <div className="flex flex-wrap items-center gap-1 p-0.5 bg-slate-100 rounded-md">
                {(['ALL', 'PENDING', 'APPROVED', 'SETTLED', 'OVER_RATE', 'POD_PENDING'] as const).map((st) => (
                  <button
                    key={st}
                    type="button"
                    onClick={() => setStatusFilter(st)}
                    className={`px-2 py-1 text-[11px] font-semibold rounded whitespace-nowrap ${
                      statusFilter === st
                        ? st === 'OVER_RATE'
                          ? 'bg-red-700 text-white shadow-xs'
                          : st === 'POD_PENDING'
                          ? 'bg-amber-600 text-white shadow-xs'
                          : 'bg-white text-slate-900 shadow-xs'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    {st === 'OVER_RATE' ? 'Over-Rate' : st === 'POD_PENDING' ? 'POD Pending' : st}
                  </button>
                ))}
              </div>
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <div className="inline-flex items-center gap-1 px-2 py-1 bg-indigo-50 border border-indigo-200 rounded-md text-[11px]">
                <select
                  aria-label="Quick freight rate basis"
                  value={quickRateMode}
                  onChange={(e) => {
                    const m = e.target.value as 'PER_BAG' | 'PER_MT';
                    setQuickRateMode(m);
                    setQuickRateInput(m === 'PER_BAG' ? '30' : '600');
                  }}
                  className="bg-white border border-indigo-200 rounded px-1.5 py-0.5 font-semibold text-indigo-950"
                >
                  <option value="PER_BAG">₹/50kg Bag (25kg=½)</option>
                  <option value="PER_MT">₹/MT</option>
                </select>
                <input
                  type="number"
                  min={0}
                  step={quickRateMode === 'PER_BAG' ? 0.5 : 10}
                  value={quickRateInput}
                  onChange={(e) => setQuickRateInput(e.target.value)}
                  className="w-16 px-1.5 py-0.5 font-mono-num font-bold bg-white border border-indigo-200 rounded text-right text-slate-900"
                />
                {quickRateMode === 'PER_BAG' && (
                  <span className="font-mono-num text-[10px] text-emerald-800 font-semibold whitespace-nowrap">
                    25kg ₹{((Number(quickRateInput) || 0) / 2).toFixed(1).replace(/\.0$/, '')}
                  </span>
                )}
                <button
                  type="button"
                  onClick={handleApplyQuickRateToVisible}
                  title="Fill empty Base Freight cells using this rate"
                  className="px-2 py-0.5 font-semibold text-white bg-indigo-700 hover:bg-indigo-800 rounded whitespace-nowrap"
                >
                  Apply Blank
                </button>
              </div>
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
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-emerald-700 hover:bg-emerald-800 rounded-md whitespace-nowrap"
              >
                <FileSpreadsheet className="w-3.5 h-3.5" />
                Freight .xlsx
              </button>
              <button
                type="button"
                onClick={() =>
                  exportTallyFreightLedgerCsv(
                    filteredRows,
                    `${transporterFilter === 'ALL' ? 'All_Transporters' : transporterFilter}_${statusFilter}`
                  )
                }
                title="Download Tally-ready Freight Voucher CSV (with TDS & UTR)"
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-slate-800 bg-slate-100 border border-slate-300 hover:bg-slate-200 rounded-md whitespace-nowrap"
              >
                <FileSpreadsheet className="w-3.5 h-3.5 text-indigo-700" />
                Tally CSV
              </button>
            </div>
          </div>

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
                <th className="py-2.5 px-2.5 text-right">TDS % / After TDS</th>
                <th className="py-2.5 px-2.5 text-left">POD / Short</th>
                <th className="py-2.5 px-2.5 text-left">Bill / LR No</th>
                <th className="py-2.5 px-2.5 text-left">UTR / Pay Date</th>
                <th className="py-2.5 px-2.5 text-center">Status</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-200">
              {filteredRows.map((r) => {
                const theme = getDemandColorTheme(r.colorCode);
                const rowMeta = getDemandMetaEntry(demandMeta, r.demandId);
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
                        value={rowMeta?.kantaNetMt || ''}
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
                      <div className="inline-flex items-center gap-1 justify-end">
                        <input
                          type="number"
                          min={0}
                          step={100}
                          value={
                            rowMeta?.freightAmount && rowMeta.freightAmount > 0
                              ? rowMeta.freightAmount
                              : r.baseFreight
                          }
                          onChange={(e) =>
                            onUpdateLogisticsMeta(r.demandId, {
                              freightAmount: Math.max(0, Number(e.target.value) || 0),
                            })
                          }
                          className="w-24 px-1.5 py-1 border border-slate-300 rounded font-mono-num text-right font-semibold bg-white"
                        />
                        {onOpenCalculatorForDemand && (
                          <button
                            type="button"
                            onClick={() => onOpenCalculatorForDemand(r.demandId, r.vehicleNo)}
                            title={`Open ${r.vehicleNo} (${r.demandId}) in Mixed Bag & Freight Calculator`}
                            className="p-1.5 text-indigo-700 bg-indigo-50 border border-indigo-200 hover:bg-indigo-100 rounded shrink-0"
                          >
                            <Calculator className="w-3 h-3" />
                          </button>
                        )}
                      </div>
                      {r.freightRate && r.freightRate > 0 ? (
                        <div className="text-[10px] font-mono-num text-indigo-700 font-semibold mt-0.5 whitespace-nowrap">
                          {r.freightMode === 'PER_BAG'
                            ? `Rate ₹${r.freightRate}/Bag`
                            : r.freightMode === 'PER_MT'
                            ? `Rate ₹${r.freightRate}/MT`
                            : `Fixed ₹${r.freightRate}`}
                        </div>
                      ) : null}
                      {r.isOverRate && (
                        <div
                          title={
                            r.routeBenchmarkFreight
                              ? `Benchmark ₹${r.routeBenchmarkFreight.toLocaleString()} (+${r.overRatePct}%)`
                              : 'Route rate card benchmark exceeded'
                          }
                          className="mt-0.5 inline-flex items-center gap-1 px-1.5 py-0.5 rounded bg-red-100 text-red-800 border border-red-300 text-[10px] font-bold whitespace-nowrap"
                        >
                          <AlertTriangle className="w-2.5 h-2.5" />
                          Over-Rate{r.overRatePct ? ` +${r.overRatePct}%` : ''}
                        </div>
                      )}
                    </td>
                    <td className="py-2 px-2 text-right">
                      <input
                        type="number"
                        min={0}
                        step={0.5}
                        value={rowMeta?.detentionHours || ''}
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
                        value={rowMeta?.detentionCharge || ''}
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
                        value={rowMeta?.freightAdjustment || ''}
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
                    <td className="py-2 px-2 whitespace-nowrap">
                      <div className="flex items-center justify-end gap-1">
                        <input
                          type="number"
                          min={0}
                          max={20}
                          step={0.5}
                          value={rowMeta?.freightTdsPct ?? ''}
                          onChange={(e) =>
                            onUpdateLogisticsMeta(r.demandId, {
                              freightTdsPct: Math.max(0, Math.min(20, Number(e.target.value) || 0)),
                            })
                          }
                          placeholder="0%"
                          title="TDS %"
                          className="w-12 px-1 py-0.5 border border-slate-300 rounded font-mono-num text-right bg-white text-[11px]"
                        />
                        <span className="font-mono-num text-[11px] font-bold text-slate-900">
                          ₹{r.payableAfterTds.toLocaleString()}
                        </span>
                      </div>
                      {r.tdsAmount > 0 && (
                        <div className="text-[10px] font-mono-num text-slate-500 text-right">
                          TDS -₹{r.tdsAmount.toLocaleString()}
                        </div>
                      )}
                    </td>
                    <td className="py-2 px-2 whitespace-nowrap">
                      <div className="flex items-center gap-1">
                        <select
                          aria-label={`POD status for ${r.demandId}`}
                          value={r.podStatus}
                          onChange={(e) =>
                            onUpdateLogisticsMeta(r.demandId, {
                              podStatus: e.target.value as PodStatus,
                              podReceivedAt:
                                e.target.value !== 'PENDING'
                                  ? rowMeta?.podReceivedAt || new Date().toISOString()
                                  : undefined,
                            })
                          }
                          className={`px-1.5 py-0.5 rounded text-[10px] font-bold border ${
                            r.podStatus === 'RECEIVED'
                              ? 'bg-emerald-50 text-emerald-800 border-emerald-300'
                              : r.podStatus === 'SHORTAGE' || r.podStatus === 'RETURNED'
                              ? 'bg-red-50 text-red-800 border-red-300'
                              : 'bg-slate-50 text-slate-700 border-slate-300'
                          }`}
                        >
                          <option value="PENDING">PENDING</option>
                          <option value="RECEIVED">RECEIVED</option>
                          <option value="SHORTAGE">SHORTAGE</option>
                          <option value="RETURNED">RETURNED</option>
                        </select>
                        <input
                          type="number"
                          min={0}
                          value={rowMeta?.podShortageBags || ''}
                          onChange={(e) =>
                            onUpdateLogisticsMeta(r.demandId, {
                              podShortageBags: Math.max(0, Number(e.target.value) || 0),
                            })
                          }
                          placeholder="S"
                          title="Shortage Bags"
                          className="w-11 px-1 py-0.5 border border-slate-300 rounded font-mono-num text-right text-[10px] bg-white"
                        />
                      </div>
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
                    <td className="py-2 px-2 whitespace-nowrap">
                      <div className="space-y-1">
                        <input
                          type="text"
                          maxLength={40}
                          value={rowMeta?.paymentUtrNo || ''}
                          onChange={(e) =>
                            onUpdateLogisticsMeta(r.demandId, { paymentUtrNo: e.target.value })
                          }
                          placeholder="UTR / NEFT..."
                          className="w-28 px-1.5 py-0.5 border border-slate-300 rounded font-mono-num text-[11px] bg-white block"
                        />
                        <input
                          type="date"
                          value={rowMeta?.paymentDateIso || ''}
                          onChange={(e) =>
                            onUpdateLogisticsMeta(r.demandId, { paymentDateIso: e.target.value })
                          }
                          className="w-28 px-1 py-0.5 border border-slate-200 rounded font-mono-num text-[10px] bg-white block"
                        />
                      </div>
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
                      {r.settlementStatus === 'SETTLED' && r.podStatus === 'PENDING' && (
                        <div className="mt-0.5 text-[9px] font-bold text-amber-800 bg-amber-100 border border-amber-300 rounded px-1 py-0.2 whitespace-nowrap">
                          POD Pending!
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

      <div className="text-[11px] text-slate-500 flex items-center gap-1.5">
        <CheckCircle2 className="w-3.5 h-3.5 text-emerald-600 shrink-0" />
        <span>
          Har Freight, Detention, Kanta Weight aur Bill No edit instantly save &amp; cloud-sync hota hai.
        </span>
      </div>
        </>
      )}
    </div>
  );
});
