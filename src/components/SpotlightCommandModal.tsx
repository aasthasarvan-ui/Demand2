import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  Archive,
  ArrowRightLeft,
  Calculator,
  CornerDownLeft,
  Eye,
  Focus,
  History,
  Palette,
  Printer,
  QrCode,
  Receipt,
  Scale,
  Search,
  Sparkles,
  Stamp,
  Terminal,
  Truck,
  Volume2,
  X,
} from 'lucide-react';
import { ArchiveRecord, CleanedOrderRow, DemandSummaryItem, SheetTabId } from '../types/demand';
import { formatDisplayDateTime } from '../utils/demandEngine';

export interface SpotlightNavTarget {
  id: SheetTabId;
  label: string;
  shortcut: string;
}

export interface SpotlightActionItem {
  id: string;
  label: string;
  hint: string;
  keywords: string;
  icon:
    | 'theme'
    | 'focus'
    | 'calc'
    | 'balancer'
    | 'thermal'
    | 'qr'
    | 'sound'
    | 'backup'
    | 'brand'
    | 'billing';
  run: () => void;
}

export interface SpotlightTCodeItem {
  tcode: string;
  label: string;
  module: string;
  shortcut?: string;
  run: () => void;
}

interface SpotlightCommandModalProps {
  open: boolean;
  onClose: () => void;
  navTargets: SpotlightNavTarget[];
  demandSummaries: DemandSummaryItem[];
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  actions: SpotlightActionItem[];
  tcodeItems?: SpotlightTCodeItem[];
  tcodeFocusHint?: boolean;
  onNavigateTab: (tab: SheetTabId) => void;
  onLoadDemand: (demandId: string) => void;
  onOpenPartyHistory: (partyKey: { drCode?: string; agNo?: string; partyName?: string }) => void;
  onQueuePartyToken?: (token: string) => void;
}

interface SpotlightResultRow {
  key: string;
  group: 'SAP T-Code' | 'Action' | 'Tab / Sheet' | 'Saved Demand' | 'Party / Dealer';
  title: string;
  subtitle: string;
  badge?: string;
  run: () => void;
}

export const SpotlightCommandModal: React.FC<SpotlightCommandModalProps> = ({
  open,
  onClose,
  navTargets,
  demandSummaries,
  cleanedData,
  archive,
  actions,
  tcodeItems = [],
  tcodeFocusHint = false,
  onNavigateTab,
  onLoadDemand,
  onOpenPartyHistory,
  onQueuePartyToken,
}) => {
  const [query, setQuery] = useState('');
  const [activeIndex, setActiveIndex] = useState(0);
  const inputRef = useRef<HTMLInputElement | null>(null);

  useEffect(() => {
    if (open) {
      setQuery('');
      setActiveIndex(0);
      setTimeout(() => inputRef.current?.focus(), 30);
    }
  }, [open]);

  const knownParties = useMemo(() => {
    const map = new Map<
      string,
      {
        key: string;
        drCode: string;
        agNo: string;
        partyName: string;
        route: string;
        openBags: number;
        archivedBags: number;
      }
    >();
    for (const r of cleanedData) {
      const dr = (r.drCode || '').trim().toUpperCase();
      const ag = (r.agency || '').trim().toUpperCase();
      const k = dr || ag || (r.partyName || '').trim().toUpperCase();
      if (!k) continue;
      const cur = map.get(k);
      if (cur) {
        cur.openBags += Number(r.openQuantity) || 0;
        if (!cur.route && r.route) cur.route = r.route;
      } else {
        map.set(k, {
          key: k,
          drCode: dr,
          agNo: ag,
          partyName: (r.partyName || '').trim() || k,
          route: (r.route || '').trim(),
          openBags: Number(r.openQuantity) || 0,
          archivedBags: 0,
        });
      }
    }
    for (const r of archive) {
      const dr = (r.drCode || '').trim().toUpperCase();
      const ag = (r.agNo || '').trim().toUpperCase();
      const k = dr || ag || (r.partyName || '').trim().toUpperCase();
      if (!k) continue;
      const cur = map.get(k);
      if (cur) {
        cur.archivedBags += Number(r.qty) || 0;
      } else {
        map.set(k, {
          key: k,
          drCode: dr,
          agNo: ag,
          partyName: (r.partyName || '').trim() || k,
          route: (r.route || '').trim(),
          openBags: 0,
          archivedBags: Number(r.qty) || 0,
        });
      }
    }
    return Array.from(map.values());
  }, [cleanedData, archive]);

  const results = useMemo<SpotlightResultRow[]>(() => {
    const q = query.trim().toLowerCase();
    const qTCode = q.replace(/^\/[no]/i, '');
    const out: SpotlightResultRow[] = [];

    if (tcodeItems.length > 0 && (tcodeFocusHint || qTCode.length > 0)) {
      const exactMatches: SpotlightTCodeItem[] = [];
      const partialMatches: SpotlightTCodeItem[] = [];
      for (const tc of tcodeItems) {
        const codeL = tc.tcode.toLowerCase();
        const hay = `${codeL} ${tc.label} ${tc.module} ${tc.shortcut || ''}`.toLowerCase();
        if (!qTCode) {
          partialMatches.push(tc);
        } else if (codeL === qTCode) {
          exactMatches.push(tc);
        } else if (hay.includes(qTCode) || hay.includes(q)) {
          partialMatches.push(tc);
        }
      }
      const orderedTCodes = [...exactMatches, ...partialMatches];
      for (const tc of orderedTCodes.slice(0, tcodeFocusHint && !qTCode ? 14 : 8)) {
        out.push({
          key: `tc_${tc.tcode}`,
          group: 'SAP T-Code',
          title: `${tc.tcode} — ${tc.label}`,
          subtitle: `SAP ${tc.module} Transaction${tc.shortcut ? ` · Shortcut: ${tc.shortcut}` : ''}`,
          badge: tc.tcode,
          run: () => {
            onClose();
            tc.run();
          },
        });
      }
    }

    for (const act of actions) {
      const hay = `${act.label} ${act.hint} ${act.keywords}`.toLowerCase();
      if (!q || hay.includes(q)) {
        out.push({
          key: `act_${act.id}`,
          group: 'Action',
          title: act.label,
          subtitle: act.hint,
          badge: 'ACTION',
          run: () => {
            onClose();
            act.run();
          },
        });
      }
    }

    for (const nav of navTargets) {
      const hay = `${nav.label} ${nav.id} ${nav.shortcut}`.toLowerCase();
      if (!q || hay.includes(q)) {
        out.push({
          key: `tab_${nav.id}`,
          group: 'Tab / Sheet',
          title: nav.label,
          subtitle: `Jump to sheet · ${nav.shortcut}`,
          badge: nav.shortcut,
          run: () => {
            onClose();
            onNavigateTab(nav.id);
          },
        });
      }
    }

    const recentDemands = [...demandSummaries].reverse();
    let demandMatches = 0;
    for (const d of recentDemands) {
      const hay = `${d.demandId} ${d.vehicleNo} ${d.colorCode} ${d.route} ${d.sapObdNo} ${d.status}`.toLowerCase();
      if (!q || hay.includes(q)) {
        out.push({
          key: `dem_${d.demandId}`,
          group: 'Saved Demand',
          title: `${d.vehicleNo} · ${d.colorCode} (${d.totalQty} bags)`,
          subtitle: `${d.demandId} · ${formatDisplayDateTime(d.dateTime)}${
            d.sapObdNo ? ` · OBD ${d.sapObdNo}` : ''
          }`,
          badge: d.status,
          run: () => {
            onClose();
            onLoadDemand(d.demandId);
          },
        });
        demandMatches += 1;
        if (demandMatches >= (q ? 10 : 5)) break;
      }
    }

    let partyMatches = 0;
    for (const p of knownParties) {
      const hay = `${p.partyName} ${p.drCode} ${p.agNo} ${p.route}`.toLowerCase();
      if (q && hay.includes(q)) {
        out.push({
          key: `pty_${p.key}`,
          group: 'Party / Dealer',
          title: `${p.partyName}${p.agNo ? ` (AG ${p.agNo})` : ''}`,
          subtitle: `DR ${p.drCode || '—'} · Route ${p.route || '—'} · Open ${p.openBags} · Past ${p.archivedBags} bags`,
          badge: 'HISTORY',
          run: () => {
            onClose();
            onOpenPartyHistory({ drCode: p.drCode, agNo: p.agNo, partyName: p.partyName });
          },
        });
        partyMatches += 1;
        if (partyMatches >= 8) break;
      }
    }

    if (q && onQueuePartyToken && partyMatches > 0) {
      const firstParty = knownParties.find((p) =>
        `${p.partyName} ${p.drCode} ${p.agNo}`.toLowerCase().includes(q)
      );
      if (firstParty) {
        const tok = firstParty.agNo || firstParty.drCode;
        if (tok) {
          out.unshift({
            key: `qadd_${firstParty.key}`,
            group: 'Action',
            title: `Quick Add "${tok}" (${firstParty.partyName}) to Quick Input`,
            subtitle: `Append token ${tok} & open Quick Input planner`,
            badge: 'ADD TOKEN',
            run: () => {
              onClose();
              onQueuePartyToken(tok);
            },
          });
        }
      }
    }

    return out.slice(0, 24);
  }, [
    query,
    actions,
    tcodeItems,
    tcodeFocusHint,
    navTargets,
    demandSummaries,
    knownParties,
    onClose,
    onNavigateTab,
    onLoadDemand,
    onOpenPartyHistory,
    onQueuePartyToken,
  ]);

  useEffect(() => {
    setActiveIndex(0);
  }, [results.length]);

  useEffect(() => {
    if (!open) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        e.stopPropagation();
        onClose();
      } else if (e.key === 'ArrowDown') {
        e.preventDefault();
        setActiveIndex((prev) => (results.length > 0 ? (prev + 1) % results.length : 0));
      } else if (e.key === 'ArrowUp') {
        e.preventDefault();
        setActiveIndex((prev) =>
          results.length > 0 ? (prev - 1 + results.length) % results.length : 0
        );
      } else if (e.key === 'Enter' && results[activeIndex]) {
        e.preventDefault();
        results[activeIndex].run();
      }
    };
    window.addEventListener('keydown', onKeyDown, true);
    return () => window.removeEventListener('keydown', onKeyDown, true);
  }, [open, onClose, results, activeIndex]);

  if (!open) return null;

  const renderGroupIcon = (group: SpotlightResultRow['group'], key: string) => {
    if (group === 'SAP T-Code') return <Terminal className="w-4 h-4 text-[#0070f2] shrink-0" />;
    if (group === 'Saved Demand') return <Truck className="w-4 h-4 text-blue-600 shrink-0" />;
    if (group === 'Party / Dealer') return <History className="w-4 h-4 text-indigo-600 shrink-0" />;
    if (group === 'Tab / Sheet') return <Eye className="w-4 h-4 text-slate-500 shrink-0" />;
    if (key.includes('theme')) return <Palette className="w-4 h-4 text-purple-600 shrink-0" />;
    if (key.includes('focus')) return <Focus className="w-4 h-4 text-emerald-600 shrink-0" />;
    if (key.includes('calc')) return <Calculator className="w-4 h-4 text-amber-600 shrink-0" />;
    if (key.includes('balancer')) return <ArrowRightLeft className="w-4 h-4 text-sky-600 shrink-0" />;
    if (key.includes('thermal')) return <Printer className="w-4 h-4 text-rose-600 shrink-0" />;
    if (key.includes('qr')) return <QrCode className="w-4 h-4 text-sky-700 shrink-0" />;
    if (key.includes('sound')) return <Volume2 className="w-4 h-4 text-slate-600 shrink-0" />;
    if (key.includes('backup')) return <Archive className="w-4 h-4 text-emerald-700 shrink-0" />;
    if (key.includes('brand') || key.includes('stamp'))
      return <Stamp className="w-4 h-4 text-indigo-700 shrink-0" />;
    if (key.includes('challan') || key.includes('billing'))
      return <Receipt className="w-4 h-4 text-blue-700 shrink-0" />;
    return <Sparkles className="w-4 h-4 text-blue-600 shrink-0" />;
  };

  return (
    <div
      className="no-print fixed inset-0 z-50 bg-slate-900/60 backdrop-blur-[1px] flex items-start justify-center pt-[10vh] p-3"
      onClick={onClose}
    >
      <div
        className="bg-white border border-slate-300 rounded-xl shadow-2xl w-full max-w-2xl overflow-hidden flex flex-col max-h-[75vh]"
        onClick={(e) => e.stopPropagation()}
      >
        <div className="px-4 py-3 border-b border-slate-200 flex items-center gap-2.5 bg-slate-50">
          {tcodeFocusHint ? (
            <Terminal className="w-4 h-4 text-[#0070f2] shrink-0" />
          ) : (
            <Search className="w-4 h-4 text-blue-700 shrink-0" />
          )}
          <input
            ref={inputRef}
            type="text"
            value={query}
            onChange={(e) => setQuery(e.target.value)}
            placeholder={
              tcodeFocusHint
                ? 'Type SAP T-Code (ZQI01, VL01N, VL06O, VA05N, MB52, VF04, /n...) or Sheet name...'
                : 'T-Code (/nVL06O, ZQI01) or Sheet, Vehicle No, CLR, Party, Action...'
            }
            className="flex-1 text-sm bg-transparent text-slate-900 placeholder:text-slate-400 focus:outline-none"
          />
          <kbd className="hidden sm:inline-block px-1.5 py-0.5 text-[10px] font-mono-num bg-white border border-slate-300 rounded text-slate-500">
            {tcodeFocusHint ? '/ · Ctrl+/ · F9' : 'Ctrl+Space · /'}
          </kbd>
          <button
            type="button"
            onClick={onClose}
            aria-label="Close Spotlight"
            className="p-1 text-slate-400 hover:text-slate-700 rounded"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="overflow-y-auto divide-y divide-slate-100 flex-1">
          {results.length === 0 ? (
            <div className="py-10 px-4 text-center text-xs text-slate-500">
              No matching T-Codes, tabs, demands, parties, or actions for &ldquo;{query}&rdquo;.
            </div>
          ) : (
            results.map((item, idx) => {
              const selected = idx === activeIndex;
              return (
                <button
                  key={item.key}
                  type="button"
                  onMouseEnter={() => setActiveIndex(idx)}
                  onClick={item.run}
                  className={`w-full px-4 py-2.5 text-left flex items-center justify-between gap-3 transition-colors ${
                    selected ? 'bg-blue-50 text-blue-950' : 'hover:bg-slate-50 text-slate-800'
                  }`}
                >
                  <div className="flex items-center gap-3 min-w-0">
                    {renderGroupIcon(item.group, item.key)}
                    <div className="min-w-0">
                      <div className="text-xs font-semibold truncate">{item.title}</div>
                      <div className="text-[11px] text-slate-500 truncate">{item.subtitle}</div>
                    </div>
                  </div>
                  <div className="flex items-center gap-2 shrink-0">
                    {item.badge && (
                      <span
                        className={`px-1.5 py-0.5 text-[10px] font-mono-num font-semibold rounded border ${
                          item.group === 'SAP T-Code'
                            ? 'bg-[#ebf3ff] border-[#b6d4fe] text-[#0057c2]'
                            : 'bg-slate-100 border-slate-200 text-slate-700'
                        }`}
                      >
                        {item.badge}
                      </span>
                    )}
                    {selected && <CornerDownLeft className="w-3.5 h-3.5 text-blue-600" />}
                  </div>
                </button>
              );
            })
          )}
        </div>

        <div className="px-4 py-2 border-t border-slate-200 bg-slate-50 flex flex-wrap items-center justify-between gap-2 text-[10px] text-slate-500">
          <div className="flex items-center gap-3">
            <span>↑↓ Navigate</span>
            <span>↵ Execute / Open</span>
            <span>Esc Close</span>
          </div>
          <span className="font-mono-num">
            {tcodeItems.length} T-Codes · {demandSummaries.length} Demands · {knownParties.length} Parties
          </span>
        </div>
      </div>
    </div>
  );
};
