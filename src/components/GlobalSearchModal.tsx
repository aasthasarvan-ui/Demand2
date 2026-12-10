import React, { useDeferredValue, useEffect, useMemo, useRef, useState } from 'react';
import { Archive, ArrowRight, Package, Route as RouteIcon, Search, Truck, X } from 'lucide-react';
import { ArchiveRecord, CleanedOrderRow, FgStockItem } from '../types/demand';
import { extractAgency, getDistinctDemandSummaries } from '../utils/demandEngine';

interface GlobalSearchModalProps {
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  fgStock: FgStockItem[];
  onClose: () => void;
  onSelectDemand: (demandId: string) => void;
  onOpenRoute: (route: string) => void;
  onQueuePartyToken: (token: string, route?: string) => void;
  onOpenFgMaster: () => void;
}

export const GlobalSearchModal: React.FC<GlobalSearchModalProps> = ({
  cleanedData,
  archive,
  fgStock,
  onClose,
  onSelectDemand,
  onOpenRoute,
  onQueuePartyToken,
  onOpenFgMaster,
}) => {
  const [query, setQuery] = useState('');
  const deferredQuery = useDeferredValue(query);
  const inputRef = useRef<HTMLInputElement | null>(null);

  useEffect(() => {
    inputRef.current?.focus();
    const handleKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', handleKey);
    return () => window.removeEventListener('keydown', handleKey);
  }, [onClose]);

  const demandMatches = useMemo(() => {
    const q = deferredQuery.trim().toLowerCase();
    const summaries = getDistinctDemandSummaries(archive).reverse();
    if (!q) return summaries.slice(0, 5);
    return summaries
      .filter(
        (s) =>
          s.demandId.toLowerCase().includes(q) ||
          s.vehicleNo.toLowerCase().includes(q) ||
          s.colorCode.toLowerCase().includes(q) ||
          s.route.toLowerCase().includes(q) ||
          s.sapObdNo.toLowerCase().includes(q)
      )
      .slice(0, 6);
  }, [archive, deferredQuery]);

  const routeMatchesList = useMemo(() => {
    const q = deferredQuery.trim().toLowerCase();
    const map = new Map<string, { route: string; qty: number; lines: number }>();
    for (const row of cleanedData) {
      const rt = (row.route || '').trim() || 'UNASSIGNED';
      const prev = map.get(rt);
      if (prev) {
        prev.qty += Number(row.openQuantity) || 0;
        prev.lines += 1;
      } else {
        map.set(rt, { route: rt, qty: Number(row.openQuantity) || 0, lines: 1 });
      }
    }
    const all = Array.from(map.values()).sort((a, b) => a.route.localeCompare(b.route));
    if (!q) return all.slice(0, 5);
    return all.filter((r) => r.route.toLowerCase().includes(q)).slice(0, 6);
  }, [cleanedData, deferredQuery]);

  const pendingPartyMatches = useMemo(() => {
    const q = deferredQuery.trim().toLowerCase();
    if (!q) return [];
    const byOrder = new Map<
      string,
      {
        token: string;
        drCode: string;
        agNo: string;
        partyName: string;
        route: string;
        salesOrder: string;
        qty: number;
      }
    >();
    for (const r of cleanedData) {
      const ag = extractAgency(r.agency, r.partyName);
      const token = ag || r.posCode || r.drCode;
      const hit =
        r.partyName.toLowerCase().includes(q) ||
        r.drCode.toLowerCase().includes(q) ||
        ag.toLowerCase().includes(q) ||
        r.salesOrder.toLowerCase().includes(q) ||
        (r.posCode || '').toLowerCase().includes(q);
      if (!hit) continue;
      const key = `${r.drCode}||${r.salesOrder}`;
      const existing = byOrder.get(key);
      const lineQty = Number(r.openQuantity) || 0;
      if (existing) {
        existing.qty += lineQty;
      } else {
        byOrder.set(key, {
          token,
          drCode: r.drCode,
          agNo: ag,
          partyName: r.partyName,
          route: r.route,
          salesOrder: r.salesOrder,
          qty: lineQty,
        });
      }
    }
    return Array.from(byOrder.values()).slice(0, 6);
  }, [cleanedData, deferredQuery]);

  const fgMatches = useMemo(() => {
    const q = deferredQuery.trim().toLowerCase();
    if (!q) return fgStock.slice(0, 4);
    return fgStock
      .filter(
        (f) =>
          f.materialCode.toLowerCase().includes(q) ||
          f.productDescription.toLowerCase().includes(q)
      )
      .slice(0, 5);
  }, [fgStock, deferredQuery]);

  return (
    <div
      className="no-print fixed inset-0 z-50 bg-slate-900/50 flex items-start justify-center pt-16 px-4"
      onClick={onClose}
    >
      <div
        className="bg-white border border-slate-200 rounded-lg shadow-xl max-w-2xl w-full max-h-[86vh] flex flex-col overflow-hidden"
        onClick={(e) => e.stopPropagation()}
      >
        <div className="px-4 py-3 border-b border-slate-200 flex items-center gap-3">
          <Search className="w-4 h-4 text-slate-400 shrink-0" />
          <input
            ref={inputRef}
            type="text"
            value={query}
            onChange={(e) => setQuery(e.target.value)}
            placeholder="Search Vehicle No, CLR-001, OBD, Route, AG / DR / POS, Party, or Material SKU..."
            className="flex-1 text-sm text-slate-900 placeholder:text-slate-400 focus:outline-none"
          />
          <button
            type="button"
            onClick={onClose}
            aria-label="Close search"
            className="p-1 text-slate-400 hover:text-slate-700"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="max-h-[65vh] overflow-y-auto divide-y divide-slate-100">
          {/* Archived Demands */}
          {demandMatches.length > 0 && (
            <div className="p-3 space-y-1">
              <div className="px-2 text-[11px] font-semibold uppercase tracking-wide text-slate-500">
                Saved Truck Demands
              </div>
              {demandMatches.map((d) => (
                <button
                  key={d.demandId}
                  type="button"
                  onClick={() => {
                    onSelectDemand(d.demandId);
                    onClose();
                  }}
                  className="w-full px-2.5 py-2 rounded-md hover:bg-slate-50 flex items-center justify-between gap-3 text-left text-xs"
                >
                  <div className="flex items-center gap-2.5 min-w-0">
                    <Truck className="w-3.5 h-3.5 text-blue-700 shrink-0" />
                    <span className="font-mono-num font-semibold text-slate-900">
                      {d.vehicleNo}
                    </span>
                    <span className="font-mono-num text-slate-500">{d.colorCode}</span>
                    <span className="text-slate-400">·</span>
                    <span className="truncate text-slate-600">{d.route || 'ALL'}</span>
                    {d.sapObdNo && (
                      <span className="font-mono-num text-emerald-700">OBD {d.sapObdNo}</span>
                    )}
                  </div>
                  <div className="flex items-center gap-2 shrink-0 font-mono-num text-slate-700">
                    <span>Qty {d.totalQty}</span>
                    <ArrowRight className="w-3.5 h-3.5 text-slate-400" />
                  </div>
                </button>
              ))}
            </div>
          )}

          {/* Routes */}
          {routeMatchesList.length > 0 && (
            <div className="p-3 space-y-1">
              <div className="px-2 text-[11px] font-semibold uppercase tracking-wide text-slate-500">
                Routes (FG Stock Planner)
              </div>
              {routeMatchesList.map((r) => (
                <button
                  key={r.route}
                  type="button"
                  onClick={() => {
                    onOpenRoute(r.route);
                    onClose();
                  }}
                  className="w-full px-2.5 py-2 rounded-md hover:bg-slate-50 flex items-center justify-between gap-3 text-left text-xs"
                >
                  <div className="flex items-center gap-2.5">
                    <RouteIcon className="w-3.5 h-3.5 text-sky-700 shrink-0" />
                    <span className="font-semibold text-slate-900">Route {r.route}</span>
                    <span className="text-slate-500 font-mono-num">{r.lines} order lines</span>
                  </div>
                  <div className="flex items-center gap-2 font-mono-num text-slate-700">
                    <span>Pending {r.qty}</span>
                    <ArrowRight className="w-3.5 h-3.5 text-slate-400" />
                  </div>
                </button>
              ))}
            </div>
          )}

          {/* Pending Parties */}
          {pendingPartyMatches.length > 0 && (
            <div className="p-3 space-y-1">
              <div className="px-2 text-[11px] font-semibold uppercase tracking-wide text-slate-500">
                Pending Parties (Click to Queue in Quick Input)
              </div>
              {pendingPartyMatches.map((p) => (
                <button
                  key={`${p.drCode}_${p.salesOrder}`}
                  type="button"
                  onClick={() => {
                    onQueuePartyToken(p.token, p.route);
                    onClose();
                  }}
                  className="w-full px-2.5 py-2 rounded-md hover:bg-slate-50 flex items-center justify-between gap-3 text-left text-xs"
                >
                  <div className="flex items-center gap-2 min-w-0">
                    <Archive className="w-3.5 h-3.5 text-indigo-700 shrink-0" />
                    <span className="font-mono-num font-semibold text-slate-900">
                      {p.agNo ? `AG ${p.agNo}` : p.drCode}
                    </span>
                    <span className="font-mono-num text-slate-500">{p.salesOrder}</span>
                    <span className="truncate text-slate-700">{p.partyName}</span>
                  </div>
                  <span className="font-mono-num text-slate-600 shrink-0">
                    {p.route || '—'} · Qty {p.qty}
                  </span>
                </button>
              ))}
            </div>
          )}

          {/* FG Stock SKUs */}
          {fgMatches.length > 0 && (
            <div className="p-3 space-y-1">
              <div className="px-2 text-[11px] font-semibold uppercase tracking-wide text-slate-500">
                FG Stock Master
              </div>
              {fgMatches.map((f) => (
                <button
                  key={f.id}
                  type="button"
                  onClick={() => {
                    onOpenFgMaster();
                    onClose();
                  }}
                  className="w-full px-2.5 py-2 rounded-md hover:bg-slate-50 flex items-center justify-between gap-3 text-left text-xs"
                >
                  <div className="flex items-center gap-2 min-w-0">
                    <Package className="w-3.5 h-3.5 text-emerald-700 shrink-0" />
                    <span className="font-mono-num font-semibold text-slate-900">
                      {f.materialCode}
                    </span>
                    <span className="truncate text-slate-700">{f.productDescription}</span>
                  </div>
                  <span className="font-mono-num font-semibold text-emerald-700 shrink-0">
                    Stock {f.stockQty}
                  </span>
                </button>
              ))}
            </div>
          )}

          {demandMatches.length === 0 &&
            routeMatchesList.length === 0 &&
            pendingPartyMatches.length === 0 &&
            fgMatches.length === 0 && (
              <div className="p-10 text-center text-xs text-slate-500">
                No matching trucks, routes, parties, or FG SKUs found for &ldquo;{query}&rdquo;.
              </div>
            )}
        </div>

        <div className="px-4 py-2 bg-slate-50 border-t border-slate-200 flex items-center justify-between text-[11px] text-slate-500">
          <span>Shortcut: Ctrl+K to open · Esc to close</span>
          <span>Ctrl+S on Demand View saves changes</span>
        </div>
      </div>
    </div>
  );
};
