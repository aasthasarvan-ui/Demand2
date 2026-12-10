import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  ArrowLeft,
  ArrowRight,
  ArrowRightLeft,
  Lock,
  Truck,
  X,
} from 'lucide-react';
import {
  ArchiveRecord,
  CleanedOrderRow,
  DemandLogisticsMeta,
  DemandSummaryItem,
} from '../types/demand';
import {
  buildDemandMatrixFromArchiveIds,
  computeMatrixWeightSummary,
  getDemandMetaEntry,
  getDistinctDemandSummaries,
} from '../utils/demandEngine';
import { getDemandColorTheme } from '../utils/colorEngine';
import { TruckLoadGauge } from './VisualEffects';
import { playSoundFx } from '../utils/soundFx';

interface TruckBalancerModalProps {
  open: boolean;
  onClose: () => void;
  archive: ArchiveRecord[];
  cleanedData: CleanedOrderRow[];
  demandMeta: Record<string, DemandLogisticsMeta>;
  defaultBagWeightKg: number;
  initialLeftDemandId?: string;
  isDemandIdLocked: (demandId: string) => boolean;
  onMoveRowBetweenDemands: (
    sourceDemandId: string,
    targetDemandId: string,
    rowIndex: number
  ) => boolean;
}

export const TruckBalancerModal: React.FC<TruckBalancerModalProps> = ({
  open,
  onClose,
  archive,
  cleanedData: _cleanedData,
  demandMeta,
  defaultBagWeightKg,
  initialLeftDemandId,
  isDemandIdLocked,
  onMoveRowBetweenDemands,
}) => {
  const summaries = useMemo<DemandSummaryItem[]>(
    () => [...getDistinctDemandSummaries(archive)].reverse(),
    [archive]
  );

  const [leftId, setLeftId] = useState('');
  const [rightId, setRightId] = useState('');
  const wasOpenRef = useRef(false);

  useEffect(() => {
    if (!open) {
      wasOpenRef.current = false;
      return;
    }
    const validIds = new Set(summaries.map((d) => d.demandId));
    const justOpened = !wasOpenRef.current;
    wasOpenRef.current = true;

    const nextLeft = justOpened
      ? (initialLeftDemandId && validIds.has(initialLeftDemandId) && initialLeftDemandId) ||
        summaries[0]?.demandId ||
        ''
      : (leftId && validIds.has(leftId) && leftId) || summaries[0]?.demandId || '';

    const nextRight =
      (rightId && validIds.has(rightId) && rightId !== nextLeft && rightId) ||
      summaries.find((d) => d.demandId !== nextLeft)?.demandId ||
      '';

    if (nextLeft !== leftId) setLeftId(nextLeft);
    if (nextRight !== rightId) setRightId(nextRight);
  }, [open, summaries, initialLeftDemandId, leftId, rightId]);

  useEffect(() => {
    if (!open) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.stopPropagation();
        onClose();
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [open, onClose]);

  const leftMatrix = useMemo(
    () => (leftId ? buildDemandMatrixFromArchiveIds(archive, [leftId]) : null),
    [archive, leftId]
  );
  const rightMatrix = useMemo(
    () => (rightId ? buildDemandMatrixFromArchiveIds(archive, [rightId]) : null),
    [archive, rightId]
  );

  const leftMeta = leftId ? getDemandMetaEntry(demandMeta, leftId) : undefined;
  const rightMeta = rightId ? getDemandMetaEntry(demandMeta, rightId) : undefined;

  const leftWeight = useMemo(
    () => computeMatrixWeightSummary(leftMatrix, defaultBagWeightKg, leftMeta?.truckCapacityMt || 0),
    [leftMatrix, defaultBagWeightKg, leftMeta?.truckCapacityMt]
  );
  const rightWeight = useMemo(
    () =>
      computeMatrixWeightSummary(rightMatrix, defaultBagWeightKg, rightMeta?.truckCapacityMt || 0),
    [rightMatrix, defaultBagWeightKg, rightMeta?.truckCapacityMt]
  );

  if (!open) return null;

  const leftLocked = Boolean(leftId && isDemandIdLocked(leftId));
  const rightLocked = Boolean(rightId && isDemandIdLocked(rightId));
  const sameTruck = Boolean(leftId && rightId && leftId === rightId);

  const renderTruckPane = (
    side: 'left' | 'right',
    selectedId: string,
    onSelectId: (id: string) => void,
    matrix: ReturnType<typeof buildDemandMatrixFromArchiveIds>,
    weight: ReturnType<typeof computeMatrixWeightSummary>,
    meta: DemandLogisticsMeta | undefined,
    locked: boolean,
    otherLocked: boolean
  ) => {
    const theme = matrix ? getDemandColorTheme(matrix.colorCode) : null;
    const transferDisabled = !matrix || sameTruck || locked || otherLocked || !leftId || !rightId;

    return (
      <div className="border border-slate-200 rounded-lg bg-white flex flex-col overflow-hidden min-h-[380px]">
        <div className="p-3 border-b border-slate-200 bg-slate-50 space-y-2">
          <div className="flex items-center justify-between gap-2">
            <span className="text-xs font-bold text-slate-800 flex items-center gap-1.5">
              <Truck className="w-3.5 h-3.5 text-blue-700" />
              {side === 'left' ? 'Truck A (Source / Left)' : 'Truck B (Target / Right)'}
            </span>
            {locked && (
              <span className="inline-flex items-center gap-1 px-1.5 py-0.5 text-[10px] font-bold rounded bg-amber-100 text-amber-900 border border-amber-300">
                <Lock className="w-3 h-3" />
                Locked
              </span>
            )}
          </div>

          <select
            value={selectedId}
            onChange={(e) => onSelectId(e.target.value)}
            className="w-full px-2.5 py-1.5 text-xs font-mono-num border border-slate-300 rounded bg-white font-semibold"
          >
            <option value="">-- Select Truck Demand --</option>
            {summaries.map((d) => (
              <option key={d.demandId} value={d.demandId}>
                {d.vehicleNo} ({d.colorCode}) · {d.totalQty}b · Rt {d.route || 'ALL'} · {d.demandId}
              </option>
            ))}
          </select>

          {matrix && theme && (
            <div className="space-y-1.5">
              <div
                className="px-2.5 py-1.5 rounded border border-black/10 flex flex-wrap items-center justify-between gap-2 text-[11px]"
                style={{ backgroundColor: theme.rowFill, color: theme.rowFont }}
              >
                <span className="font-mono-num font-bold">
                  {matrix.vehicleNo} · {matrix.colorCode} · {matrix.rows.length} rows
                </span>
                <span className="font-mono-num font-bold">
                  {weight.totalBags} bags · {weight.totalMt.toFixed(2)} MT
                  {weight.capacityMt > 0 ? ` / ${weight.capacityMt}T` : ''}
                </span>
              </div>
              {weight.capacityMt > 0 && (
                <TruckLoadGauge
                  totalMt={weight.totalMt}
                  capacityMt={weight.capacityMt}
                  totalBags={weight.totalBags}
                  maxBags={meta?.maxBags || 0}
                />
              )}
            </div>
          )}
        </div>

        <div className="flex-1 overflow-y-auto divide-y divide-slate-100 max-h-[50vh]">
          {!matrix || matrix.rows.length === 0 ? (
            <div className="p-6 text-center text-xs text-slate-400">
              Select a truck demand above to inspect &amp; balance party rows.
            </div>
          ) : (
            matrix.rows.map((row, rIdx) => {
              const rowQty = matrix.products.reduce(
                (s, p) => s + (Number(row.quantities[p.key]) || 0),
                0
              );
              const canMoveThisRow = !transferDisabled && matrix.rows.length > 1;
              return (
                <div
                  key={`${row.orderKey}_${rIdx}`}
                  className="px-3 py-2 flex items-center justify-between gap-2 text-xs hover:bg-slate-50"
                >
                  <div className="min-w-0 flex-1">
                    <div className="font-semibold text-slate-900 truncate">
                      #{rIdx + 1} · {row.partyName}
                    </div>
                    <div className="text-[11px] text-slate-500 font-mono-num">
                      DR {row.drCode || '—'} · SO {row.salesOrder || '—'} · Rt {row.route || '—'}
                    </div>
                  </div>
                  <div className="flex items-center gap-2 shrink-0">
                    <span className="font-mono-num font-bold text-slate-900 px-2 py-0.5 rounded bg-slate-100 border border-slate-200">
                      {rowQty} b
                    </span>
                    {side === 'left' ? (
                      <button
                        type="button"
                        disabled={!canMoveThisRow}
                        title={
                          matrix.rows.length <= 1
                            ? 'Last remaining row cannot be moved (at least 1 row must stay)'
                            : transferDisabled
                            ? 'Unlock both trucks and choose two different demands'
                            : `Move ${row.partyName} (${rowQty} bags) → Truck B`
                        }
                        onClick={() => {
                          const ok = onMoveRowBetweenDemands(leftId, rightId, rIdx);
                          if (ok) playSoundFx('demand_created');
                        }}
                        className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold text-white bg-blue-700 hover:bg-blue-800 disabled:opacity-35 rounded transition-colors"
                      >
                        <span>Move</span>
                        <ArrowRight className="w-3 h-3" />
                      </button>
                    ) : (
                      <button
                        type="button"
                        disabled={!canMoveThisRow}
                        title={
                          matrix.rows.length <= 1
                            ? 'Last remaining row cannot be moved (at least 1 row must stay)'
                            : transferDisabled
                            ? 'Unlock both trucks and choose two different demands'
                            : `Move ${row.partyName} (${rowQty} bags) → Truck A`
                        }
                        onClick={() => {
                          const ok = onMoveRowBetweenDemands(rightId, leftId, rIdx);
                          if (ok) playSoundFx('demand_created');
                        }}
                        className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold text-white bg-indigo-700 hover:bg-indigo-800 disabled:opacity-35 rounded transition-colors"
                      >
                        <ArrowLeft className="w-3 h-3" />
                        <span>Move</span>
                      </button>
                    )}
                  </div>
                </div>
              );
            })
          )}
        </div>
      </div>
    );
  };

  return (
    <div
      className="no-print fixed inset-0 z-50 bg-slate-900/60 flex items-center justify-center p-3 sm:p-4"
      onClick={onClose}
    >
      <div
        className="bg-white border border-slate-200 rounded-xl shadow-2xl w-full max-w-6xl max-h-[92vh] flex flex-col overflow-hidden"
        onClick={(e) => e.stopPropagation()}
      >
        <div className="px-5 py-3.5 border-b border-slate-200 bg-slate-50 flex items-center justify-between gap-3">
          <div>
            <h2 className="text-base font-bold text-slate-900 flex items-center gap-2">
              <ArrowRightLeft className="w-4 h-4 text-blue-700" />
              Side-by-Side 2-Truck Load Balancer
            </h2>
            <p className="text-xs text-slate-500 mt-0.5">
              Ek truck overloaded ho to party rows ko 1-click mein dusre truck par shift karein — Archive &amp; totals turant update honge.
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Close 2-Truck Balancer"
            className="p-1.5 text-slate-400 hover:text-slate-700 rounded-md hover:bg-slate-200/70"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="p-4 overflow-y-auto flex-1 space-y-3 bg-slate-50/40">
          {summaries.length < 2 ? (
            <div className="bg-white border border-slate-200 rounded-lg p-8 text-center text-xs text-slate-600">
              2-Truck Load Balancer use karne ke liye kam se kam 2 saved demands Archive me hone chahiye.
            </div>
          ) : (
            <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
              {renderTruckPane(
                'left',
                leftId,
                setLeftId,
                leftMatrix,
                leftWeight,
                leftMeta,
                leftLocked,
                rightLocked
              )}
              {renderTruckPane(
                'right',
                rightId,
                setRightId,
                rightMatrix,
                rightWeight,
                rightMeta,
                rightLocked,
                leftLocked
              )}
            </div>
          )}
        </div>

        <div className="px-5 py-3 border-t border-slate-200 bg-slate-50 flex flex-wrap items-center justify-between gap-2 text-xs">
          <span className="text-slate-600">
            Combined Total:{' '}
            <strong className="font-mono-num text-slate-900">
              {(leftWeight.totalBags + rightWeight.totalBags).toLocaleString()} bags ·{' '}
              {(leftWeight.totalMt + rightWeight.totalMt).toFixed(2)} MT
            </strong>
          </span>
          <button
            type="button"
            onClick={onClose}
            className="px-4 py-1.5 text-xs font-semibold text-white bg-slate-900 hover:bg-slate-800 rounded-md"
          >
            Done
          </button>
        </div>
      </div>
    </div>
  );
};
