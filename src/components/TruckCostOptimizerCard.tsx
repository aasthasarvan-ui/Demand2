import React, { useMemo, useState } from 'react';
import { ChevronDown, ChevronUp, Scale, Sparkles, Truck } from 'lucide-react';
import { VehicleDirectoryEntry } from '../types/demand';
import { compareHeavyVsSplitTruckOptions } from '../utils/opsEngine';

interface TruckCostOptimizerCardProps {
  totalMt: number;
  totalBags: number;
  vehicleDirectory?: VehicleDirectoryEntry[];
  compact?: boolean;
}

export const TruckCostOptimizerCard: React.FC<TruckCostOptimizerCardProps> = ({
  totalMt,
  totalBags,
  vehicleDirectory = [],
  compact = false,
}) => {
  const [expanded, setExpanded] = useState(false);

  const suggestedDefaults = useMemo(() => {
    const rateToTripInr = (v: VehicleDirectoryEntry) =>
      v.freightMode === 'PER_MT'
        ? v.freightRate * v.defaultCapacityMt
        : v.freightMode === 'PER_BAG'
        ? v.freightRate * 20 * v.defaultCapacityMt
        : v.freightRate;
    const heavyRates = vehicleDirectory
      .filter((v) => v.defaultCapacityMt >= 15 && v.freightRate > 0)
      .map(rateToTripInr);
    const smallRates = vehicleDirectory
      .filter((v) => v.defaultCapacityMt > 0 && v.defaultCapacityMt <= 12 && v.freightRate > 0)
      .map(rateToTripInr);

    const avgHeavy =
      heavyRates.length > 0
        ? Math.round(heavyRates.reduce((s, x) => s + x, 0) / heavyRates.length)
        : 14500;
    const avgSmall =
      smallRates.length > 0
        ? Math.round(smallRates.reduce((s, x) => s + x, 0) / smallRates.length)
        : 9200;
    return { avgHeavy, avgSmall };
  }, [vehicleDirectory]);

  const [heavyCapMt, setHeavyCapMt] = useState<number>(totalMt > 16 ? 20 : 16);
  const [smallCapMt, setSmallCapMt] = useState<number>(9);
  const [heavyFreightInr, setHeavyFreightInr] = useState<number>(suggestedDefaults.avgHeavy);
  const [smallFreightEachInr, setSmallFreightEachInr] = useState<number>(suggestedDefaults.avgSmall);

  const comparison = useMemo(
    () =>
      compareHeavyVsSplitTruckOptions({
        totalMt,
        totalBags,
        heavyCapMt,
        smallCapMt,
        heavyFreightInr,
        smallFreightEachInr,
      }),
    [totalMt, totalBags, heavyCapMt, smallCapMt, heavyFreightInr, smallFreightEachInr]
  );

  if (totalMt <= 0 && totalBags <= 0) return null;

  return (
    <div className="bg-white border border-slate-200 rounded-lg overflow-hidden text-xs">
      <button
        type="button"
        onClick={() => setExpanded((v) => !v)}
        className="w-full px-3.5 py-2 flex flex-wrap items-center justify-between gap-2 bg-slate-50/80 hover:bg-slate-100/80 transition-colors text-left"
      >
        <div className="flex flex-wrap items-center gap-2 min-w-0">
          <Scale className="w-3.5 h-3.5 text-indigo-700 shrink-0" />
          <span className="font-semibold text-slate-900">
            1 Heavy Truck vs Chhoti Gaadi Split Cost Optimizer
          </span>
          <span
            className={`gd-chip-btn px-2 py-0.5 rounded font-mono-num text-[11px] font-semibold ${
              comparison.recommended === 'HEAVY'
                ? 'bg-emerald-100 text-emerald-900'
                : comparison.recommended === 'SPLIT'
                ? 'bg-amber-100 text-amber-900'
                : 'bg-slate-200 text-slate-800'
            }`}
          >
            {comparison.recommended === 'HEAVY'
              ? `Best: ${comparison.heavyOption.label} (Save ₹${comparison.savingsInr.toLocaleString()})`
              : comparison.recommended === 'SPLIT'
              ? `Best: ${comparison.splitOption.label}${
                  comparison.savingsInr > 0 && !comparison.heavyOption.isOverloaded
                    ? ` (Save ₹${comparison.savingsInr.toLocaleString()})`
                    : ' (Legal Capacity Fit)'
                }`
              : 'Tie Freight Cost'}
          </span>
        </div>
        <span className="inline-flex items-center gap-1 text-[11px] font-medium text-slate-600 shrink-0">
          {expanded ? 'Hide Costing' : 'Compare Freight'}
          {expanded ? <ChevronUp className="w-3.5 h-3.5" /> : <ChevronDown className="w-3.5 h-3.5" />}
        </span>
      </button>

      {expanded && (
        <div className={`p-3.5 space-y-3 border-t border-slate-200 ${compact ? '' : 'bg-white'}`}>
          <div className="grid grid-cols-2 sm:grid-cols-4 gap-2.5">
            <div>
              <label className="block text-[11px] font-medium text-slate-600 mb-1">
                Heavy Truck (MT)
              </label>
              <select
                value={heavyCapMt}
                onChange={(e) => setHeavyCapMt(Number(e.target.value) || 16)}
                className="gd-form-input w-full px-2.5 py-1.5 border border-slate-300 rounded font-mono-num bg-white"
              >
                {[15, 16, 18, 20, 22, 25].map((cap) => (
                  <option key={cap} value={cap}>
                    {cap} MT
                  </option>
                ))}
              </select>
            </div>
            <div>
              <label className="block text-[11px] font-medium text-slate-600 mb-1">
                Heavy Freight (₹)
              </label>
              <input
                type="number"
                min={0}
                step={250}
                value={heavyFreightInr}
                onChange={(e) => setHeavyFreightInr(Math.max(0, Number(e.target.value) || 0))}
                className="gd-form-input w-full px-2.5 py-1.5 border border-slate-300 rounded font-mono-num bg-amber-50/40"
              />
            </div>
            <div>
              <label className="block text-[11px] font-medium text-slate-600 mb-1">
                Small Gaadi Each (MT)
              </label>
              <select
                value={smallCapMt}
                onChange={(e) => setSmallCapMt(Number(e.target.value) || 9)}
                className="gd-form-input w-full px-2.5 py-1.5 border border-slate-300 rounded font-mono-num bg-white"
              >
                {[6, 7.5, 9, 10, 12].map((cap) => (
                  <option key={cap} value={cap}>
                    {cap} MT
                  </option>
                ))}
              </select>
            </div>
            <div>
              <label className="block text-[11px] font-medium text-slate-600 mb-1">
                Per Small Freight (₹)
              </label>
              <input
                type="number"
                min={0}
                step={250}
                value={smallFreightEachInr}
                onChange={(e) => setSmallFreightEachInr(Math.max(0, Number(e.target.value) || 0))}
                className="gd-form-input w-full px-2.5 py-1.5 border border-slate-300 rounded font-mono-num bg-amber-50/40"
              />
            </div>
          </div>

          <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
            {/* Option A: Heavy Truck */}
            <div
              className={`rounded-md border p-3 space-y-1.5 ${
                comparison.recommended === 'HEAVY'
                  ? 'border-emerald-400 bg-emerald-50/60'
                  : comparison.heavyOption.isOverloaded
                  ? 'border-red-300 bg-red-50/60'
                  : 'border-slate-200 bg-slate-50/60'
              }`}
            >
              <div className="flex items-center justify-between">
                <span className="font-semibold text-slate-900 flex items-center gap-1.5">
                  <Truck className="w-3.5 h-3.5 text-slate-700" />
                  Option A: {comparison.heavyOption.label}
                </span>
                {comparison.heavyOption.isOverloaded ? (
                  <span className="px-1.5 py-0.5 rounded bg-red-700 text-white text-[10px] font-bold">
                    OVERLOAD +{comparison.heavyOption.overloadMt.toFixed(2)}T
                  </span>
                ) : comparison.recommended === 'HEAVY' ? (
                  <span className="px-1.5 py-0.5 rounded bg-emerald-700 text-white text-[10px] font-bold">
                    RECOMMENDED
                  </span>
                ) : null}
              </div>
              <div className="flex flex-wrap items-baseline justify-between gap-2 font-mono-num">
                <span className="text-lg font-bold text-slate-900">
                  ₹{comparison.heavyOption.estimatedFreightInr.toLocaleString()}
                </span>
                <span className="text-[11px] text-slate-600">
                  Load {comparison.heavyOption.utilizationPct}% ({comparison.totalMt.toFixed(2)} /{' '}
                  {comparison.heavyOption.capacityMtEach} MT)
                </span>
              </div>
              <div className="flex items-center gap-4 text-[11px] text-slate-600 font-mono-num">
                <span>₹{comparison.heavyOption.costPerMtInr.toLocaleString()}/MT</span>
                <span>₹{comparison.heavyOption.costPerBagInr}/bag</span>
              </div>
            </div>

            {/* Option B: Split Small Trucks */}
            <div
              className={`rounded-md border p-3 space-y-1.5 ${
                comparison.recommended === 'SPLIT'
                  ? 'border-emerald-400 bg-emerald-50/60'
                  : 'border-slate-200 bg-slate-50/60'
              }`}
            >
              <div className="flex items-center justify-between">
                <span className="font-semibold text-slate-900 flex items-center gap-1.5">
                  <Truck className="w-3.5 h-3.5 text-blue-700" />
                  Option B: {comparison.splitOption.label}
                </span>
                {comparison.recommended === 'SPLIT' && (
                  <span className="px-1.5 py-0.5 rounded bg-emerald-700 text-white text-[10px] font-bold">
                    RECOMMENDED
                  </span>
                )}
              </div>
              <div className="flex flex-wrap items-baseline justify-between gap-2 font-mono-num">
                <span className="text-lg font-bold text-slate-900">
                  ₹{comparison.splitOption.estimatedFreightInr.toLocaleString()}
                </span>
                <span className="text-[11px] text-slate-600">
                  Load {comparison.splitOption.utilizationPct}% ({comparison.splitOption.trucksCount} ×{' '}
                  {comparison.splitOption.capacityMtEach} MT)
                </span>
              </div>
              <div className="flex items-center gap-4 text-[11px] text-slate-600 font-mono-num">
                <span>₹{comparison.splitOption.costPerMtInr.toLocaleString()}/MT</span>
                <span>₹{comparison.splitOption.costPerBagInr}/bag</span>
              </div>
            </div>
          </div>

          <div className="flex items-center gap-2 text-[11px] font-medium text-indigo-950 bg-indigo-50 border border-indigo-200 rounded px-3 py-2">
            <Sparkles className="w-3.5 h-3.5 text-indigo-700 shrink-0" />
            <span>{comparison.reason}</span>
          </div>
        </div>
      )}
    </div>
  );
};
