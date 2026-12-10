import React, { useMemo, useState } from 'react';
import {
  AlertTriangle,
  CheckSquare,
  ListPlus,
  Plus,
  Search,
  Square,
  Truck,
  X,
} from 'lucide-react';
import { ArchiveRecord, CleanedOrderRow, DemandMatrixData } from '../types/demand';
import {
  buildOrderPlanKey,
  buildPlannedQtyMap,
  computeOrderAgeDays,
  extractAgency,
  isArchiveDeducted,
  routeMatches,
} from '../utils/demandEngine';
import { buildCreditAlertLookup } from '../utils/opsEngine';

export interface SkippedOrderGroupItem {
  key: string;
  token: string;
  agNo: string;
  drCode: string;
  posCode: string;
  salesOrder: string;
  partyName: string;
  route: string;
  availQty: number;
  lineCount: number;
  oldestAgeDays: number | null;
}

interface SkippedOrdersModalProps {
  open: boolean;
  onClose: () => void;
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  currentMatrix: DemandMatrixData | null;
  isCurrentMatrixLocked: boolean;
  onAddTokensToDemand: (tokens: string[], targetVehicleNo?: string) => void;
}

export const SkippedOrdersModal: React.FC<SkippedOrdersModalProps> = ({
  open,
  onClose,
  cleanedData,
  archive,
  currentMatrix,
  isCurrentMatrixLocked,
  onAddTokensToDemand,
}) => {
  const [search, setSearch] = useState('');
  const [routeFilter, setRouteFilter] = useState('ALL');
  const [onlyCurrentTruckRoute, setOnlyCurrentTruckRoute] = useState(false);
  const [selectedKeys, setSelectedKeys] = useState<Set<string>>(new Set());
  const [newVehicleNo, setNewVehicleNo] = useState('');

  const canAppendToActive = Boolean(
    currentMatrix && !currentMatrix.isMultiDemand && !isCurrentMatrixLocked
  );

  const creditAlertMap = useMemo(() => buildCreditAlertLookup(cleanedData), [cleanedData]);

  const skippedItems = useMemo<SkippedOrderGroupItem[]>(() => {
    const excludeDemandId = currentMatrix && !currentMatrix.isMultiDemand ? currentMatrix.demandId : undefined;
    const plannedMap = buildPlannedQtyMap(archive, excludeDemandId);

    if (currentMatrix && !currentMatrix.isMultiDemand) {
      const targetIdUp = currentMatrix.demandId.trim().toUpperCase();
      const isDeducted = archive.some(
        (r) => r.demandId.trim().toUpperCase() === targetIdUp && isArchiveDeducted(r)
      );
      if (!isDeducted) {
        for (const row of currentMatrix.rows) {
          for (const prod of currentMatrix.products) {
            const q = Number(row.quantities[prod.key]) || 0;
            if (q > 0 && prod.materialCode) {
              const pk = buildOrderPlanKey(
                row.drCode,
                row.salesOrder,
                prod.materialCode,
                row.agNo,
                row.posCode || '',
                row.partyName
              );
              if (pk) plannedMap.set(pk, (plannedMap.get(pk) || 0) + q);
            }
          }
        }
      }
    }

    const grouped = new Map<string, SkippedOrderGroupItem>();
    for (const row of cleanedData) {
      if (row.openQuantity <= 0) continue;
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
      const token = so || ag || pos || dr;
      const key = `${dr}||${so}||${ag}||${pos}`;
      const rowAge = computeOrderAgeDays(row.orderDate);
      const prev = grouped.get(key);
      if (prev) {
        prev.availQty += avail;
        prev.lineCount += 1;
        if (
          rowAge !== null &&
          (prev.oldestAgeDays === null || rowAge > prev.oldestAgeDays)
        ) {
          prev.oldestAgeDays = rowAge;
        }
      } else {
        grouped.set(key, {
          key,
          token,
          agNo: ag,
          drCode: dr,
          posCode: pos,
          salesOrder: so,
          partyName: row.partyName,
          route: row.route,
          availQty: avail,
          lineCount: 1,
          oldestAgeDays: rowAge,
        });
      }
    }
    return Array.from(grouped.values()).sort((a, b) => {
      const aAge = a.oldestAgeDays ?? -1;
      const bAge = b.oldestAgeDays ?? -1;
      if (bAge !== aAge) return bAge - aAge;
      return b.availQty - a.availQty;
    });
  }, [cleanedData, archive, currentMatrix]);

  const routeOptions = useMemo(() => {
    const s = new Set<string>();
    skippedItems.forEach((it) => {
      if (it.route.trim()) s.add(it.route.trim());
    });
    return Array.from(s).sort();
  }, [skippedItems]);

  const filtered = useMemo(() => {
    const q = search.trim().toLowerCase();
    return skippedItems.filter((it) => {
      if (
        onlyCurrentTruckRoute &&
        currentMatrix?.route &&
        currentMatrix.route !== 'ALL' &&
        currentMatrix.route !== 'MULTI' &&
        !routeMatches(it.route, currentMatrix.route)
      ) {
        return false;
      }
      if (routeFilter !== 'ALL' && it.route.trim() !== routeFilter) return false;
      if (!q) return true;
      return (
        it.partyName.toLowerCase().includes(q) ||
        it.drCode.toLowerCase().includes(q) ||
        it.agNo.toLowerCase().includes(q) ||
        it.posCode.toLowerCase().includes(q) ||
        it.salesOrder.toLowerCase().includes(q) ||
        it.route.toLowerCase().includes(q)
      );
    });
  }, [skippedItems, search, routeFilter, onlyCurrentTruckRoute, currentMatrix?.route]);

  if (!open) return null;

  const toggleSelect = (k: string) => {
    setSelectedKeys((prev) => {
      const next = new Set(prev);
      if (next.has(k)) next.delete(k);
      else next.add(k);
      return next;
    });
  };

  const selectedItems = filtered.filter((it) => selectedKeys.has(it.key));
  const selectedTotalQty = selectedItems.reduce((s, it) => s + it.availQty, 0);

  const handleAddSingle = (item: SkippedOrderGroupItem) => {
    const veh = canAppendToActive ? undefined : newVehicleNo.trim().toUpperCase() || undefined;
    if (!canAppendToActive && !veh) return;
    onAddTokensToDemand([item.token], veh);
    setSelectedKeys((prev) => {
      const next = new Set(prev);
      next.delete(item.key);
      return next;
    });
  };

  const handleAddSelected = () => {
    if (selectedItems.length === 0) return;
    const veh = canAppendToActive ? undefined : newVehicleNo.trim().toUpperCase() || undefined;
    if (!canAppendToActive && !veh) return;
    onAddTokensToDemand(
      selectedItems.map((it) => it.token),
      veh
    );
    setSelectedKeys(new Set());
  };

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/55 flex items-center justify-center p-4">
      <div className="bg-white border border-slate-200 rounded-lg shadow-xl w-full max-w-5xl max-h-[90vh] flex flex-col overflow-hidden">
        <div className="px-5 py-3.5 border-b border-slate-200 flex flex-wrap items-center justify-between gap-3 bg-amber-50/70 shrink-0">
          <div className="flex items-center gap-2.5">
            <ListPlus className="w-5 h-5 text-amber-700" />
            <div>
              <h2 className="text-base font-bold text-slate-900 flex items-center gap-2">
                <span>Fast Skipped / Unplanned Orders Drawer</span>
                <kbd className="px-1.5 py-0.5 text-[10px] font-mono-num bg-white border border-amber-300 rounded text-amber-900">
                  Ctrl+Alt+S
                </kbd>
              </h2>
              <p className="text-xs text-slate-600 mt-0.5">
                {canAppendToActive && currentMatrix
                  ? `Active Unlocked Truck: ${currentMatrix.vehicleNo} (${currentMatrix.colorCode}) — 1-click "+ Add" turant isi Demand mein order jod dega.`
                  : 'Koi active unlocked demand nahi hai — niche Gaadi Number daalkar naya truck demand bana sakte hain.'}
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-1.5 rounded-md text-slate-500 hover:text-slate-900 hover:bg-slate-200/70"
            aria-label="Close Fast Skipped Drawer"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="px-5 py-3 border-b border-slate-200 bg-slate-50 flex flex-wrap items-center justify-between gap-2.5 text-xs">
          <div className="flex flex-wrap items-center gap-2 flex-1 min-w-[260px]">
            <div className="relative flex-1 min-w-[200px] max-w-sm">
              <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
              <input
                type="text"
                autoFocus
                value={search}
                onChange={(e) => setSearch(e.target.value)}
                placeholder="Fast search DR Code, AG, SO, Party, Route..."
                className="w-full pl-8 pr-3 py-1.5 bg-white border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
              />
            </div>
            <select
              value={routeFilter}
              onChange={(e) => setRouteFilter(e.target.value)}
              className="px-2.5 py-1.5 bg-white border border-slate-300 rounded-md font-medium text-slate-700"
            >
              <option value="ALL">All Routes ({skippedItems.length})</option>
              {routeOptions.map((r) => (
                <option key={r} value={r}>
                  Route {r}
                </option>
              ))}
            </select>
            {currentMatrix?.route && currentMatrix.route !== 'ALL' && currentMatrix.route !== 'MULTI' && (
              <label className="inline-flex items-center gap-1.5 px-2.5 py-1.5 bg-white border border-slate-300 rounded-md cursor-pointer font-medium text-slate-700">
                <input
                  type="checkbox"
                  checked={onlyCurrentTruckRoute}
                  onChange={(e) => setOnlyCurrentTruckRoute(e.target.checked)}
                  className="rounded border-slate-300 text-blue-700"
                />
                <span>Only Truck Route ({currentMatrix.route})</span>
              </label>
            )}
          </div>

          {!canAppendToActive && (
            <div className="flex items-center gap-1.5">
              <Truck className="w-4 h-4 text-slate-500" />
              <input
                type="text"
                value={newVehicleNo}
                onChange={(e) => setNewVehicleNo(e.target.value.toUpperCase())}
                placeholder="New Truck No (e.g. HR38X1446)"
                className="px-2.5 py-1.5 text-xs font-mono-num uppercase bg-white border border-blue-300 rounded-md w-48 focus:outline-none focus:ring-2 focus:ring-blue-600"
              />
            </div>
          )}

          <div className="flex items-center gap-2">
            {filtered.length > 0 && (
              <button
                type="button"
                onClick={() => {
                  if (selectedKeys.size === filtered.length) setSelectedKeys(new Set());
                  else setSelectedKeys(new Set(filtered.map((it) => it.key)));
                }}
                className="inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-100 rounded-md"
              >
                {selectedKeys.size === filtered.length ? (
                  <CheckSquare className="w-3.5 h-3.5 text-blue-700" />
                ) : (
                  <Square className="w-3.5 h-3.5 text-slate-400" />
                )}
                <span>{selectedKeys.size === filtered.length ? 'Clear All' : 'Select All'}</span>
              </button>
            )}
            <button
              type="button"
              disabled={selectedItems.length === 0 || (!canAppendToActive && !newVehicleNo.trim())}
              onClick={handleAddSelected}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md disabled:opacity-45 whitespace-nowrap"
            >
              <Plus className="w-3.5 h-3.5" />
              {canAppendToActive && currentMatrix
                ? `Add Selected (${selectedItems.length} · ${selectedTotalQty}u) → ${currentMatrix.vehicleNo}`
                : `Create Demand (${selectedItems.length} · ${selectedTotalQty}u)`}
            </button>
          </div>
        </div>

        <div className="flex-1 overflow-y-auto divide-y divide-slate-100">
          {filtered.length === 0 ? (
            <div className="py-12 text-center text-sm text-slate-500">
              {skippedItems.length === 0
                ? 'Saare Pending Orders already plan ho chuke hain!'
                : 'Filter se koi skipped order match nahi hua.'}
            </div>
          ) : (
            filtered.map((it) => {
              const checked = selectedKeys.has(it.key);
              const creditHit =
                creditAlertMap.get(it.drCode) ||
                (it.agNo ? creditAlertMap.get(it.agNo.toUpperCase()) : undefined);
              return (
                <div
                  key={it.key}
                  className={`px-5 py-2.5 flex flex-wrap items-center justify-between gap-3 text-xs transition-colors ${
                    creditHit
                      ? 'bg-rose-50/70 hover:bg-rose-50'
                      : checked
                      ? 'bg-blue-50/70'
                      : 'hover:bg-slate-50'
                  }`}
                >
                  <div className="flex items-center gap-3 min-w-0 flex-1">
                    <input
                      type="checkbox"
                      checked={checked}
                      onChange={() => toggleSelect(it.key)}
                      aria-label={`Select skipped order ${it.partyName} ${it.salesOrder}`}
                      className="rounded border-slate-300 text-blue-700 focus:ring-blue-600 shrink-0"
                    />
                    <div className="min-w-0 flex flex-wrap items-center gap-x-2 gap-y-0.5">
                      <span className="font-mono-num font-bold text-slate-900">
                        {it.agNo ? `AG ${it.agNo}` : it.posCode || it.drCode}
                      </span>
                      <span className="text-slate-300">·</span>
                      <span className="font-mono-num text-slate-600">{it.drCode || '—'}</span>
                      <span className="text-slate-300">·</span>
                      <span className="font-mono-num font-semibold text-blue-900">
                        SO {it.salesOrder || '—'}
                      </span>
                      <span className="text-slate-300">·</span>
                      <span className="font-medium text-slate-800 truncate max-w-[280px]">
                        {it.partyName}
                      </span>
                      {it.route && (
                        <span className="px-1.5 py-0.2 rounded bg-slate-100 border border-slate-200 font-mono-num text-[10px] text-slate-700">
                          {it.route}
                        </span>
                      )}
                      {it.oldestAgeDays !== null && it.oldestAgeDays >= 1 && (
                        <span
                          className={`px-1.5 py-0.2 rounded font-mono-num text-[10px] font-bold ${
                            it.oldestAgeDays >= 7
                              ? 'bg-red-100 text-red-800'
                              : it.oldestAgeDays >= 3
                              ? 'bg-amber-100 text-amber-900'
                              : 'bg-slate-100 text-slate-700'
                          }`}
                        >
                          {it.oldestAgeDays}d Old
                        </span>
                      )}
                      {creditHit && (
                        <span className="inline-flex items-center gap-0.5 px-1.5 py-0.2 rounded bg-rose-700 text-white text-[10px] font-bold">
                          <AlertTriangle className="w-2.5 h-2.5" />
                          {creditHit.overdueDays > 0 ? `OD ${creditHit.overdueDays}d` : 'CREDIT'}
                        </span>
                      )}
                    </div>
                  </div>
                  <div className="flex items-center gap-3 shrink-0">
                    <span className="font-mono-num text-[11px] text-slate-500">
                      {it.lineCount} SKU{it.lineCount === 1 ? '' : 's'}
                    </span>
                    <span className="font-mono-num font-bold text-slate-900 w-16 text-right">
                      Qty {it.availQty}
                    </span>
                    <button
                      type="button"
                      disabled={!canAppendToActive && !newVehicleNo.trim()}
                      onClick={() => handleAddSingle(it)}
                      title={
                        canAppendToActive && currentMatrix
                          ? `Add SO ${it.salesOrder || it.drCode} directly to ${currentMatrix.vehicleNo}`
                          : 'Enter New Truck No above to create demand'
                      }
                      className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold text-white bg-emerald-700 hover:bg-emerald-800 rounded disabled:opacity-45 whitespace-nowrap"
                    >
                      <Plus className="w-3 h-3" />
                      + Add
                    </button>
                  </div>
                </div>
              );
            })
          )}
        </div>
      </div>
    </div>
  );
};
