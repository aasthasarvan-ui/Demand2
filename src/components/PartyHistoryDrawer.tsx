import React, { useEffect, useMemo } from 'react';
import {
  AlertTriangle,
  Copy,
  Eye,
  History,
  Package,
  Truck,
  X,
} from 'lucide-react';
import { ArchiveRecord, CleanedOrderRow } from '../types/demand';
import {
  formatDisplayDateTime,
  parseUnitWeightKg,
} from '../utils/demandEngine';
import { buildCreditAlertLookup } from '../utils/opsEngine';
import { copyTextToClipboard } from '../utils/clipboard';

export interface PartyHistoryTarget {
  drCode?: string;
  agNo?: string;
  partyName?: string;
}

interface PartyHistoryDrawerProps {
  target: PartyHistoryTarget | null;
  onClose: () => void;
  archive: ArchiveRecord[];
  cleanedData: CleanedOrderRow[];
  defaultBagWeightKg: number;
  onLoadDemand: (demandId: string) => void;
  onQueueToken?: (token: string, preferredVehicle?: string) => void;
}

export const PartyHistoryDrawer: React.FC<PartyHistoryDrawerProps> = ({
  target,
  onClose,
  archive,
  cleanedData,
  defaultBagWeightKg,
  onLoadDemand,
  onQueueToken,
}) => {
  useEffect(() => {
    if (!target) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.stopPropagation();
        onClose();
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [target, onClose]);

  const creditLookup = useMemo(() => buildCreditAlertLookup(cleanedData), [cleanedData]);

  const stats = useMemo(() => {
    if (!target) return null;
    const drTarget = (target.drCode || '').trim().toUpperCase();
    const agTarget = (target.agNo || '').trim().toUpperCase();
    const nameTarget = (target.partyName || '').trim().toUpperCase();

    const matchedArchive = archive.filter((r) => {
      const rDr = (r.drCode || '').trim().toUpperCase();
      const rAg = (r.agNo || '').trim().toUpperCase();
      const rName = (r.partyName || '').trim().toUpperCase();
      if (drTarget && rDr === drTarget) return true;
      if (agTarget && rAg === agTarget) return true;
      if (!drTarget && !agTarget && nameTarget && rName === nameTarget) return true;
      return false;
    });

    const demandMap = new Map<
      string,
      {
        demandId: string;
        dateTime: string;
        vehicleNo: string;
        colorCode: string;
        route: string;
        bags: number;
        mt: number;
        status: string;
        sapObdNo: string;
      }
    >();

    const skuMap = new Map<
      string,
      { materialCode: string; productDescription: string; bags: number }
    >();

    let totalBags = 0;
    let totalMt = 0;

    for (const r of matchedArchive) {
      const qty = Number(r.qty) || 0;
      if (qty <= 0) continue;
      const unitKg = parseUnitWeightKg(
        r.productDescription,
        defaultBagWeightKg
      ).kg;
      const mt = (qty * unitKg) / 1000;
      totalBags += qty;
      totalMt += mt;

      const dKey = r.demandId;
      const existingD = demandMap.get(dKey);
      if (existingD) {
        existingD.bags += qty;
        existingD.mt += mt;
      } else {
        demandMap.set(dKey, {
          demandId: r.demandId,
          dateTime: r.dateTime,
          vehicleNo: r.vehicleNo,
          colorCode: r.colorCode,
          route: r.route,
          bags: qty,
          mt,
          status: r.status,
          sapObdNo: r.sapObdNo,
        });
      }

      const skuKey = (r.materialCode || r.productDescription).toUpperCase();
      const prevSku = skuMap.get(skuKey);
      if (prevSku) prevSku.bags += qty;
      else {
        skuMap.set(skuKey, {
          materialCode: r.materialCode,
          productDescription: r.productDescription,
          bags: qty,
        });
      }
    }

    const demands = Array.from(demandMap.values()).sort((a, b) =>
      b.dateTime.localeCompare(a.dateTime)
    );
    const topSkus = Array.from(skuMap.values())
      .sort((a, b) => b.bags - a.bags)
      .slice(0, 6);

    const openOrders = cleanedData.filter((c) => {
      const cDr = (c.drCode || '').trim().toUpperCase();
      const cAg = (c.agency || '').trim().toUpperCase();
      if (drTarget && cDr === drTarget) return true;
      if (agTarget && cAg === agTarget) return true;
      return false;
    });
    const openBags = openOrders.reduce((s, r) => s + (Number(r.openQuantity) || 0), 0);
    const creditInfo =
      (drTarget && creditLookup.get(drTarget)) ||
      (agTarget && creditLookup.get(agTarget)) ||
      undefined;

    const firstRow = matchedArchive[0] || openOrders[0];
    const displayPartyName =
      target.partyName || firstRow?.partyName || drTarget || agTarget || 'Party';
    const displayDr = drTarget || firstRow?.drCode || '';
    const displayAg = agTarget || (matchedArchive[0]?.agNo ?? openOrders[0]?.agency) || '';

    return {
      displayPartyName,
      displayDr,
      displayAg,
      totalTrucks: demands.length,
      totalBags,
      totalMt,
      openBags,
      demands,
      topSkus,
      lastTruck: demands[0] || null,
      creditInfo,
    };
  }, [target, archive, cleanedData, defaultBagWeightKg, creditLookup]);

  if (!target || !stats) return null;

  const preferredToken = stats.displayAg || stats.displayDr;

  return (
    <div
      className="no-print fixed inset-0 z-50 bg-slate-900/50 flex justify-end"
      onClick={onClose}
    >
      <aside
        className="w-full max-w-lg bg-white border-l border-slate-200 h-full shadow-2xl flex flex-col overflow-hidden"
        onClick={(e) => e.stopPropagation()}
      >
        <div className="px-5 py-4 border-b border-slate-200 bg-slate-50 flex items-start justify-between gap-3">
          <div className="min-w-0">
            <div className="flex items-center gap-2">
              <History className="w-4 h-4 text-blue-700 shrink-0" />
              <h2 className="text-sm font-bold text-slate-900 truncate">
                {stats.displayPartyName}
              </h2>
            </div>
            <div className="flex flex-wrap items-center gap-2 mt-1 text-xs font-mono-num text-slate-600">
              {stats.displayAg && <span>AG {stats.displayAg}</span>}
              {stats.displayDr && <span>DR {stats.displayDr}</span>}
              {stats.lastTruck?.route && <span>Rt {stats.lastTruck.route}</span>}
              {preferredToken && (
                <button
                  type="button"
                  onClick={() => void copyTextToClipboard(preferredToken, 'Party Code')}
                  className="inline-flex items-center gap-1 px-1.5 py-0.5 text-[10px] font-semibold bg-white border border-slate-300 rounded hover:bg-slate-100"
                >
                  <Copy className="w-2.5 h-2.5" />
                  Copy {preferredToken}
                </button>
              )}
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Close party history"
            className="p-1.5 text-slate-400 hover:text-slate-700 rounded-md hover:bg-slate-200/70"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="p-4 overflow-y-auto flex-1 space-y-4 text-xs">
          {stats.creditInfo && (
            <div className="p-3 rounded-lg bg-red-50 border border-red-200 text-red-900 flex items-start gap-2">
              <AlertTriangle className="w-4 h-4 text-red-700 shrink-0 mt-0.5" />
              <div>
                <div className="font-bold">Credit / Overdue Alert</div>
                <div className="text-[11px] mt-0.5">
                  {stats.creditInfo.creditBlock || 'Overdue'} ·{' '}
                  {stats.creditInfo.overdueDays > 0
                    ? `${stats.creditInfo.overdueDays} days overdue`
                    : ''}
                  {stats.creditInfo.overdueAmount > 0
                    ? ` · ₹${stats.creditInfo.overdueAmount.toLocaleString('en-IN')}`
                    : ''}
                </div>
              </div>
            </div>
          )}

          {/* KPI Strip */}
          <div className="grid grid-cols-4 gap-2">
            <div className="p-2.5 rounded-lg border border-slate-200 bg-slate-50">
              <div className="text-[10px] text-slate-500 font-semibold uppercase">Past Trucks</div>
              <div className="text-base font-bold font-mono-num text-slate-900 mt-0.5">
                {stats.totalTrucks}
              </div>
            </div>
            <div className="p-2.5 rounded-lg border border-slate-200 bg-slate-50">
              <div className="text-[10px] text-slate-500 font-semibold uppercase">Dispatched</div>
              <div className="text-base font-bold font-mono-num text-slate-900 mt-0.5">
                {stats.totalBags.toLocaleString()} b
              </div>
            </div>
            <div className="p-2.5 rounded-lg border border-slate-200 bg-slate-50">
              <div className="text-[10px] text-slate-500 font-semibold uppercase">Weight</div>
              <div className="text-base font-bold font-mono-num text-slate-900 mt-0.5">
                {stats.totalMt.toFixed(1)} T
              </div>
            </div>
            <div className="p-2.5 rounded-lg border border-emerald-200 bg-emerald-50">
              <div className="text-[10px] text-emerald-800 font-semibold uppercase">SAP Open</div>
              <div className="text-base font-bold font-mono-num text-emerald-900 mt-0.5">
                {stats.openBags.toLocaleString()} b
              </div>
            </div>
          </div>

          {onQueueToken && preferredToken && stats.openBags > 0 && (
            <button
              type="button"
              onClick={() => {
                onQueueToken(preferredToken, stats.lastTruck?.vehicleNo);
                onClose();
              }}
              className="w-full py-2 px-3 rounded-md bg-blue-700 hover:bg-blue-800 text-white font-semibold flex items-center justify-center gap-2 transition-colors"
            >
              <Truck className="w-3.5 h-3.5" />
              Queue {preferredToken} in Quick Input
              {stats.lastTruck?.vehicleNo ? ` (Last Gaadi: ${stats.lastTruck.vehicleNo})` : ''}
            </button>
          )}

          {/* Top Ordered SKUs */}
          <div className="space-y-2">
            <h3 className="text-[11px] font-bold uppercase tracking-wide text-slate-600 flex items-center gap-1.5">
              <Package className="w-3.5 h-3.5 text-slate-500" />
              Top Ordered Materials (Archive)
            </h3>
            {stats.topSkus.length === 0 ? (
              <div className="p-3 border border-dashed border-slate-200 rounded text-slate-400 text-center">
                No past dispatches found in Archive.
              </div>
            ) : (
              <div className="border border-slate-200 rounded-lg divide-y divide-slate-100">
                {stats.topSkus.map((sku) => (
                  <div
                    key={sku.materialCode || sku.productDescription}
                    className="px-3 py-2 flex items-center justify-between gap-2"
                  >
                    <div className="min-w-0">
                      <div className="font-medium text-slate-900 truncate">
                        {sku.productDescription}
                      </div>
                      <div className="text-[10px] font-mono-num text-slate-500">
                        {sku.materialCode}
                      </div>
                    </div>
                    <span className="font-mono-num font-bold text-slate-900 shrink-0">
                      {sku.bags.toLocaleString()} bags
                    </span>
                  </div>
                ))}
              </div>
            )}
          </div>

          {/* Past Truck Dispatches */}
          <div className="space-y-2">
            <h3 className="text-[11px] font-bold uppercase tracking-wide text-slate-600 flex items-center gap-1.5">
              <Truck className="w-3.5 h-3.5 text-slate-500" />
              Recent Truck Dispatches ({stats.demands.length})
            </h3>
            {stats.demands.length === 0 ? (
              <div className="p-3 border border-dashed border-slate-200 rounded text-slate-400 text-center">
                Is party ka koi previous demand Archive me nahi hai.
              </div>
            ) : (
              <div className="border border-slate-200 rounded-lg divide-y divide-slate-100">
                {stats.demands.map((d) => (
                  <div
                    key={d.demandId}
                    className="px-3 py-2.5 flex items-center justify-between gap-2 hover:bg-slate-50"
                  >
                    <div className="min-w-0">
                      <div className="font-mono-num font-bold text-slate-900">
                        {d.vehicleNo} · {d.colorCode}
                      </div>
                      <div className="text-[11px] text-slate-500 font-mono-num">
                        {formatDisplayDateTime(d.dateTime)} · {d.bags}b ({d.mt.toFixed(2)} MT)
                        {d.sapObdNo ? ` · OBD ${d.sapObdNo}` : ''}
                      </div>
                    </div>
                    <button
                      type="button"
                      onClick={() => {
                        onLoadDemand(d.demandId);
                        onClose();
                      }}
                      className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold text-blue-800 bg-blue-50 hover:bg-blue-100 border border-blue-200 rounded shrink-0"
                    >
                      <Eye className="w-3 h-3" />
                      Open
                    </button>
                  </div>
                ))}
              </div>
            )}
          </div>
        </div>
      </aside>
    </div>
  );
};
