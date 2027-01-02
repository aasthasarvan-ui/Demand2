import React, { useEffect, useState } from 'react';
import {
  AlertTriangle,
  Bot,
  CheckCircle2,
  ChevronDown,
  ChevronUp,
  Package,
  Play,
  Printer,
  Radio,
  RefreshCw,
  Square,
} from 'lucide-react';
import { ArchiveRecord, DemandMatrixData } from '../types/demand';
import {
  findSkuLedgerEntry,
  getLocalDateIso,
  getTodayDemandSummaries,
  SkuLedgerEntry,
} from '../utils/fioriVl01nExtension';
import {
  SAP_SYNC_LIVE_STATUS_KEY,
  SapSyncBotLiveStatus,
} from '../utils/fioriSapSyncExtension';
import { isAndroidMobileRuntime } from '../utils/watchFolderSync';

export interface Vl01nBotLiveStatus {
  app: 'VL01N';
  version?: string;
  running: boolean;
  phase: string;
  pauseBeforePgi?: boolean;
  saveObdOnly?: boolean;
  demandId?: string;
  vehicleNo?: string;
  colorCode?: string;
  salesOrder?: string;
  partyName?: string;
  orderIndex?: number;
  truckOrders?: number;
  truckIndex?: number;
  totalTrucks?: number;
  obdCount?: number;
  lastObdNo?: string;
  skippedCount?: number;
  balanceCount?: number;
  balanceBags?: number;
  reObdCount?: number;
  newOrderCount?: number;
  speedProfile?: 'sync' | 'turbo' | 'normal' | 'slow' | string;
  autoContinueTruck?: boolean;
  batchSplitMode?: 'with_picking_plus' | 'button_only' | string;
  ignoreDoneSku?: boolean;
  skipOnError?: boolean;
  drCode?: string;
  splitIndex?: number;
  splitTotal?: number;
  recentLogs?: Array<{
    demandId?: string;
    vehicleNo?: string;
    salesOrder?: string;
    obdNo?: string;
    drCode?: string;
    at?: number;
  }>;
  skippedOrders?: Array<{
    demandId?: string;
    vehicleNo?: string;
    salesOrder?: string;
    reason?: string;
    at?: number;
  }>;
  statusMsg?: string;
  tally?: {
    demandQty: number;
    punchedQty: number;
    shortQty: number;
    doneOrders: number;
    totalOrders: number;
    status: 'EMPTY' | 'OPEN' | 'MATCH' | 'SHORT' | string;
  };
  sapBaseUrl?: string;
  sapTabOpen?: boolean;
  updatedAt?: number;
}

export interface BillBotLiveStatus {
  app: 'BILL_PRINT';
  version?: string;
  running: boolean;
  phase: string;
  cursor?: number;
  totalBills?: number;
  activeBillNo?: string;
  nextBillNo?: string;
  lastPrintedBillNo?: string;
  totalPrintedHistory?: number;
  failedCount?: number;
  failedBills?: Array<{ billNo: string; reason?: string }>;
  recentPrinted?: Array<{ billNo: string; obdNo?: string; partyName?: string; at?: string }>;
  autoReturnSec?: number;
  copies?: number;
  printEngine?: string;
  loopMode?: string;
  pauseOnPrintError?: boolean;
  requireCreatedByFilter?: boolean;
  lockedCreatedBy?: string;
  autoPrintOnGo?: boolean;
  keepInOwnWindow?: boolean;
  sapTabOpen?: boolean;
  statusMsg?: string;
  updatedAt?: number;
}

export interface LiveBotTodayArchiveStats {
  pendingObdTrucks: number;
  punchedObdToday: number;
  billPendingTrucks: number;
  billsPrintedToday: number;
  orderedBagsToday: number;
  punchedBagsToday: number;
  shortBagsToday: number;
}

export const VL01N_BOT_LIVE_STATUS_KEY = 'gd_vl01n_bot_live_status_v1';
export const BILL_BOT_LIVE_STATUS_KEY = 'gd_bill_bot_live_status_v1';

export function readCachedVl01nLiveStatus(): Vl01nBotLiveStatus | null {
  try {
    const raw = localStorage.getItem(VL01N_BOT_LIVE_STATUS_KEY);
    if (!raw) return null;
    const parsed = JSON.parse(raw);
    return parsed && typeof parsed === 'object' ? (parsed as Vl01nBotLiveStatus) : null;
  } catch {
    return null;
  }
}

export function readCachedBillLiveStatus(): BillBotLiveStatus | null {
  try {
    const raw = localStorage.getItem(BILL_BOT_LIVE_STATUS_KEY);
    if (!raw) return null;
    const parsed = JSON.parse(raw);
    return parsed && typeof parsed === 'object' ? (parsed as BillBotLiveStatus) : null;
  } catch {
    return null;
  }
}

export function computeLiveBotTodayStats(
  archive: ArchiveRecord[],
  currentMatrix: DemandMatrixData | null,
  skuLedger: Record<string, SkuLedgerEntry>
): LiveBotTodayArchiveStats {
  const todayIso = getLocalDateIso();
  const summaries = getTodayDemandSummaries(archive, currentMatrix, todayIso, skuLedger);
  let pendingObdTrucks = 0;
  let punchedObdToday = 0;
  for (const s of summaries) {
    if (s.obdState !== 'PUNCHED') {
      pendingObdTrucks += 1;
    } else if (s.isToday) {
      punchedObdToday += 1;
    }
  }

  const billPendingDemands = new Set<string>();
  const printedBillsTodaySet = new Set<string>();
  let orderedBagsToday = 0;
  let punchedBagsToday = 0;
  const archivedDemands = new Set<string>();

  for (const rec of archive) {
    const did = String(rec.demandId || '').trim();
    if (did) archivedDemands.add(did);
    const hasObd = Boolean((rec.sapObdNo || '').trim()) || /SAP\s*PUNCHED|BILLED/i.test(rec.status || '');
    const billTokens = String(rec.sapBillNo || '')
      .split(/[\s,;]+/)
      .map((x) => x.trim().toUpperCase())
      .filter(Boolean);
    const isToday = getLocalDateIso(rec.dateTime) === todayIso;
    if (did && hasObd && billTokens.length === 0) {
      billPendingDemands.add(did);
    }
    if (isToday) {
      billTokens.forEach((b) => printedBillsTodaySet.add(b));
      const qty = Math.max(0, Number(rec.qty) || 0);
      orderedBagsToday += qty;
      if (hasObd) {
        punchedBagsToday += qty;
      } else {
        const le = findSkuLedgerEntry(
          skuLedger,
          rec.demandId,
          rec.salesOrder,
          rec.materialCode,
          rec.lineItemNo,
          rec.drCode
        );
        if (le) {
          punchedBagsToday += Math.min(qty, Math.max(0, Number(le.punchedQty) || 0));
        }
      }
    }
  }

  if (currentMatrix && !currentMatrix.isMultiDemand) {
    const did = String(currentMatrix.demandId || '').trim();
    if (did && !archivedDemands.has(did)) {
      for (const r of currentMatrix.rows) {
        for (const p of currentMatrix.products) {
          const q = Math.max(0, Number(r.quantities[p.key]) || 0);
          if (q > 0) orderedBagsToday += q;
        }
      }
    }
  }

  orderedBagsToday = Math.round(orderedBagsToday * 100) / 100;
  punchedBagsToday = Math.round(punchedBagsToday * 100) / 100;
  const shortBagsToday = Math.max(0, Math.round((orderedBagsToday - punchedBagsToday) * 100) / 100);

  return {
    pendingObdTrucks,
    punchedObdToday,
    billPendingTrucks: billPendingDemands.size,
    billsPrintedToday: printedBillsTodaySet.size,
    orderedBagsToday,
    punchedBagsToday,
    shortBagsToday,
  };
}

export function readCachedSapSyncLiveStatus(): SapSyncBotLiveStatus | null {
  try {
    const raw = localStorage.getItem(SAP_SYNC_LIVE_STATUS_KEY);
    if (!raw) return null;
    const parsed = JSON.parse(raw);
    return parsed && typeof parsed === 'object' ? (parsed as SapSyncBotLiveStatus) : null;
  } catch {
    return null;
  }
}

interface LiveBotStatusStripProps {
  vl01nStatus: Vl01nBotLiveStatus | null;
  billStatus: BillBotLiveStatus | null;
  sapSyncStatus: SapSyncBotLiveStatus | null;
  todayStats: LiveBotTodayArchiveStats;
  onOpenVl01nBot: () => void;
  onOpenBillBot: () => void;
  onOpenSyncBot: () => void;
  onOpenStockView?: () => void;
  onRunVl01nBot?: (focusTab?: boolean) => void;
  onRunSyncBot?: () => void;
  onStopVl01nBot: () => void;
  onStopBillBot: () => void;
  watchNeedsResume?: boolean;
  watchFolderLabel?: string;
  onResumeWatchPermission?: () => void;
  inAppHudOpen?: boolean;
  onToggleInAppHud?: () => void;
  onOpenRemoteControl?: () => void;
  remotePcOnline?: boolean;
  remoteBotRunning?: boolean;
}

const STRIP_HIDDEN_KEY = 'gd_live_bot_strip_hidden_v1';

const fmtQty = (n: number | undefined): string => {
  const num = Math.round((Number(n) || 0) * 100) / 100;
  return Number.isInteger(num) ? String(num) : num.toFixed(2).replace(/\.?0+$/, '');
};

const fmtAgo = (ts: number | undefined, nowMs: number): string => {
  if (!ts || !Number.isFinite(ts)) return '';
  const diffSec = Math.max(0, Math.floor((nowMs - ts) / 1000));
  if (diffSec < 5) return 'just now';
  if (diffSec < 60) return `${diffSec}s ago`;
  const mins = Math.floor(diffSec / 60);
  if (mins < 60) return `${mins}m ago`;
  return `${Math.floor(mins / 60)}h ago`;
};

export const LiveBotStatusStrip: React.FC<LiveBotStatusStripProps> = ({
  vl01nStatus,
  billStatus,
  sapSyncStatus,
  todayStats,
  onOpenVl01nBot,
  onOpenBillBot,
  onOpenSyncBot,
  onOpenStockView,
  onRunVl01nBot,
  onRunSyncBot,
  onStopVl01nBot,
  onStopBillBot,
  watchNeedsResume,
  watchFolderLabel,
  onResumeWatchPermission,
  inAppHudOpen,
  onToggleInAppHud,
  onOpenRemoteControl,
  remotePcOnline,
  remoteBotRunning,
}) => {
  const [collapsed, setCollapsed] = useState<boolean>(() => {
    try {
      return localStorage.getItem(STRIP_HIDDEN_KEY) === '1';
    } catch {
      return false;
    }
  });
  const [nowMs, setNowMs] = useState<number>(() => Date.now());
  const isAndroidRuntime = isAndroidMobileRuntime();

  const anyRunning = Boolean(vl01nStatus?.running || billStatus?.running || sapSyncStatus?.scanning);

  useEffect(() => {
    const id = window.setInterval(
      () => setNowMs(Date.now()),
      anyRunning ? 3000 : 15000
    );
    return () => window.clearInterval(id);
  }, [anyRunning]);

  const toggleCollapsed = (next: boolean) => {
    setCollapsed(next);
    try {
      localStorage.setItem(STRIP_HIDDEN_KEY, next ? '1' : '0');
    } catch {
      // ignore storage errors
    }
  };

  // Determine VL01N live badge & details
  const vlRunning = Boolean(vl01nStatus?.running);
  const vlPhase = String(vl01nStatus?.phase || 'IDLE').toUpperCase();
  const vlPausedAtPgi = vlRunning && vlPhase === 'PAUSED_PGI';
  const vlFresh = Boolean(vl01nStatus?.updatedAt && nowMs - vl01nStatus.updatedAt < 180000);
  const vlTally = vl01nStatus?.tally;
  const hasBotTally = Boolean(vlTally && vlTally.demandQty > 0 && vlTally.status !== 'EMPTY');

  // Determine Bill Bot live badge & details
  const billRunning = Boolean(billStatus?.running);
  const billPhase = String(billStatus?.phase || 'IDLE').toUpperCase();
  const billFresh = Boolean(billStatus?.updatedAt && nowMs - billStatus.updatedAt < 180000);

  if (collapsed && !anyRunning) {
    return (
      <div className="no-print gd-live-bot-strip w-full border-b border-slate-200 bg-slate-50 px-3 lg:px-5 py-1 flex items-center justify-between gap-2 text-[11px] text-slate-600">
        <div className="flex items-center gap-3 min-w-0 font-mono-num">
          <span className="font-sans font-semibold text-slate-700 flex items-center gap-1.5">
            <Bot className="w-3.5 h-3.5 text-indigo-600" />
            Live Bot Strip
          </span>
          <span className="truncate">
            Pending OBD: <strong className="text-slate-900">{todayStats.pendingObdTrucks}</strong>
            {' · '}
            Bill Pending: <strong className="text-slate-900">{todayStats.billPendingTrucks}</strong>
            {todayStats.orderedBagsToday > 0 && (
              <>
                {' · '}
                Today Tally:{' '}
                <strong className={todayStats.shortBagsToday > 0 ? 'text-amber-700' : 'text-emerald-700'}>
                  {fmtQty(todayStats.punchedBagsToday)}/{fmtQty(todayStats.orderedBagsToday)} CS
                </strong>
              </>
            )}
          </span>
        </div>
        <div className="flex items-center gap-1.5 shrink-0">
          {onOpenRemoteControl && (
            <button
              type="button"
              onClick={onOpenRemoteControl}
              className={`inline-flex items-center gap-1 px-2 py-0.5 rounded font-bold whitespace-nowrap border ${
                remoteBotRunning
                  ? 'bg-emerald-700 text-white border-emerald-700'
                  : remotePcOnline
                  ? 'bg-emerald-50 text-emerald-900 border-emerald-300 hover:bg-emerald-100'
                  : 'bg-indigo-600 text-white border-indigo-700 hover:bg-indigo-700'
              }`}
              title="Phone ↔ PC Remote SAP Bot Control"
            >
              <Bot className="w-3 h-3" />
              <span>{isAndroidRuntime ? 'Bot Remote' : 'Remote Bot'}</span>
            </button>
          )}
          {onToggleInAppHud && (
            <button
              type="button"
              onClick={onToggleInAppHud}
              className={`hidden sm:inline-flex items-center gap-1 px-2 py-0.5 rounded font-bold whitespace-nowrap border ${
                inAppHudOpen
                  ? 'bg-indigo-700 text-white border-indigo-700'
                  : 'bg-indigo-50 text-indigo-900 border-indigo-300 hover:bg-indigo-100'
              }`}
              title="App ke andar Floating Add-In Bot HUD kholein/band karein"
            >
              <Bot className="w-2.5 h-2.5" />
              Live HUD
            </button>
          )}
          {onRunVl01nBot && (
            <button
              type="button"
              onClick={() => onRunVl01nBot()}
              className="hidden sm:inline-flex items-center gap-1 px-2 py-0.5 rounded bg-emerald-700 hover:bg-emerald-800 text-white font-bold whitespace-nowrap"
              title="SAP tab par VL01N Auto-Run shuru karein"
            >
              <Play className="w-2.5 h-2.5 fill-current" />
              Run
            </button>
          )}
          <button
            type="button"
            onClick={onOpenVl01nBot}
            className="hidden md:inline-block px-2 py-0.5 rounded border border-indigo-200 bg-white hover:bg-indigo-50 text-indigo-800 font-semibold whitespace-nowrap"
          >
            VL01N Bot
          </button>
          <button
            type="button"
            onClick={onOpenBillBot}
            className="hidden md:inline-block px-2 py-0.5 rounded border border-teal-200 bg-white hover:bg-teal-50 text-teal-800 font-semibold whitespace-nowrap"
          >
            Print Bot
          </button>
          {onOpenStockView && (
            <button
              type="button"
              onClick={onOpenStockView}
              className="inline-flex items-center gap-1 px-2 py-0.5 rounded border border-amber-200 bg-white hover:bg-amber-50 text-amber-900 font-semibold whitespace-nowrap"
              title="FG Stock / Pipeline & MB52 view kholein"
            >
              <Package className="w-2.5 h-2.5" />
              Stock
            </button>
          )}
          {watchNeedsResume && watchFolderLabel && onResumeWatchPermission && (
            <button
              type="button"
              onClick={onResumeWatchPermission}
              className="px-2 py-0.5 rounded border border-amber-400 bg-amber-100 hover:bg-amber-200 text-amber-950 font-bold whitespace-nowrap"
              title={`Browser refresh ke baad "${watchFolderLabel}" Watch Folder resume karein`}
            >
              Resume Watch
            </button>
          )}
          <button
            type="button"
            onClick={isAndroidRuntime && onRunSyncBot ? onRunSyncBot : onOpenSyncBot}
            className="hidden sm:inline-block px-2 py-0.5 rounded border border-sky-200 bg-white hover:bg-sky-50 text-sky-800 font-semibold whitespace-nowrap"
            title={
              isAndroidRuntime
                ? 'Android: PC Cloud Pull ya Phone SAP Excel Sync kholein'
                : sapSyncStatus?.lastCycleMsg || 'SAP Auto-Sync Bot v1.4 (Pending + Stock)'
            }
          >
            {isAndroidRuntime
              ? 'SAP Sync (Android)'
              : `SAP Sync v1.4${sapSyncStatus?.scheduleMinutes ? ` (${sapSyncStatus.scheduleMinutes}m)` : ''}`}
          </button>
          <button
            type="button"
            onClick={() => toggleCollapsed(false)}
            className="inline-flex items-center gap-1 px-2 py-0.5 rounded border border-slate-300 bg-white hover:bg-slate-100 text-slate-700 font-medium whitespace-nowrap"
            title="Live Bot Status Strip expand karein"
          >
            <ChevronDown className="w-3 h-3" />
            Show
          </button>
        </div>
      </div>
    );
  }

  return (
    <section
      aria-label="Live SAP Bot Status Strip"
      className="no-print gd-live-bot-strip w-full border-b border-slate-200 bg-slate-50/95 px-3 lg:px-5 py-1.5 text-[11px] text-slate-700"
    >
      <div className="flex flex-wrap items-center justify-between gap-x-4 gap-y-1.5 min-w-0">
        {/* Left: VL01N Auto-Punch Bot v7.4 Live Telemetry */}
        <div className="flex flex-wrap items-center gap-x-2.5 gap-y-1 min-w-0">
          <div className="flex items-center gap-1.5 shrink-0">
            <Bot className="w-3.5 h-3.5 text-indigo-700 shrink-0" />
            <span className="font-bold text-slate-900 tracking-tight whitespace-nowrap">
              VL01N Bot
            </span>
            <span
              className={`inline-flex items-center gap-1 px-1.5 py-0.5 rounded text-[10px] font-bold font-mono-num border whitespace-nowrap ${
                vlPausedAtPgi
                  ? 'bg-amber-100 text-amber-900 border-amber-300'
                  : vlRunning
                  ? 'bg-emerald-100 text-emerald-900 border-emerald-300'
                  : vlPhase === 'DONE' && vlFresh
                  ? 'bg-blue-50 text-blue-800 border-blue-200'
                  : 'bg-white text-slate-600 border-slate-300'
              }`}
            >
              {vlRunning && (
                <span
                  className={`w-1.5 h-1.5 rounded-xs ${
                    vlPausedAtPgi ? 'bg-amber-600' : 'bg-emerald-600'
                  }`}
                />
              )}
              {vlPausedAtPgi
                ? 'PAUSE @ PGI'
                : vlRunning
                ? `RUNNING · ${vlPhase}`
                : vlPhase === 'DONE' && vlFresh
                ? 'DONE'
                : 'IDLE'}
            </span>
            {vl01nStatus?.saveObdOnly && (
              <span
                className="inline-flex items-center px-1.5 py-0.5 rounded text-[9.5px] font-bold bg-sky-100 text-sky-900 border border-sky-300 whitespace-nowrap"
                title="OBD Save (No PGI) Toggle ON hai — Bot PGI ki jagah sirf SAP Save button se OBD save karega"
              >
                SAVE ONLY
              </span>
            )}
            {(vl01nStatus?.balanceCount || 0) > 0 && (
              <span
                className="inline-flex items-center px-1.5 py-0.5 rounded text-[9.5px] font-bold bg-amber-100 text-amber-950 border border-amber-300 whitespace-nowrap font-mono-num"
                title="Force-OBD (ATP) remaining balance orders ready for 1-click sweep"
              >
                Bal: {vl01nStatus?.balanceCount}
                {(vl01nStatus?.balanceBags || 0) > 0 ? ` (${fmtQty(vl01nStatus?.balanceBags)}b)` : ''}
              </span>
            )}
            {(vl01nStatus?.reObdCount || 0) > 0 && (
              <span
                className="inline-flex items-center px-1.5 py-0.5 rounded text-[9.5px] font-bold bg-amber-500 text-slate-950 whitespace-nowrap"
                title="Cancelled/Updated OBD — Re-OBD Active in Bot"
              >
                Re-OBD: {vl01nStatus?.reObdCount}
              </span>
            )}
            {(vl01nStatus?.newOrderCount || 0) > 0 && (
              <span
                className="inline-flex items-center px-1.5 py-0.5 rounded text-[9.5px] font-bold bg-sky-600 text-white whitespace-nowrap"
                title="Existing demand me Naya Party / Order add hua hai"
              >
                New SO: {vl01nStatus?.newOrderCount}
              </span>
            )}
          </div>

          {/* Active Truck / SO / OBD info */}
          <div className="flex flex-wrap items-center gap-x-2 gap-y-0.5 font-mono-num text-[11px] text-slate-700 min-w-0">
            {vl01nStatus && (vl01nStatus.vehicleNo || vl01nStatus.demandId || (vl01nStatus.totalTrucks || 0) > 0) ? (
              <>
                {(vl01nStatus.vehicleNo || vl01nStatus.demandId) && (
                  <span className="truncate max-w-[260px]" title={`${vl01nStatus.vehicleNo || ''} ${vl01nStatus.demandId || ''} ${vl01nStatus.salesOrder || ''}`}>
                    <strong className="text-slate-900">{vl01nStatus.vehicleNo || 'TRUCK'}</strong>
                    {vl01nStatus.demandId ? ` · ${vl01nStatus.demandId}` : ''}
                    {vl01nStatus.salesOrder ? ` · SO ${vl01nStatus.salesOrder}` : ''}
                  </span>
                )}
                {(vl01nStatus.truckOrders || 0) > 0 && (
                  <span className="text-slate-600 whitespace-nowrap">
                    SO <strong className="text-slate-900">{vl01nStatus.orderIndex || 0}/{vl01nStatus.truckOrders}</strong>
                    {(vl01nStatus.totalTrucks || 0) > 1 && (
                      <> · Trk {vl01nStatus.truckIndex || 0}/{vl01nStatus.totalTrucks}</>
                    )}
                  </span>
                )}
                <span className="text-slate-600 whitespace-nowrap">
                  OBD: <strong className="text-emerald-800">{vl01nStatus.obdCount || 0}</strong>
                  {vl01nStatus.lastObdNo ? ` (${vl01nStatus.lastObdNo})` : ''}
                </span>
                {(vl01nStatus.skippedCount || 0) > 0 && (
                  <span className="text-rose-700 font-bold whitespace-nowrap">
                    Skip: {vl01nStatus.skippedCount}
                  </span>
                )}
              </>
            ) : (
              <span className="text-slate-600 whitespace-nowrap">
                Pending: <strong className="text-slate-900">{todayStats.pendingObdTrucks}</strong>
                {' · '}
                Today Punched: <strong className="text-emerald-800">{todayStats.punchedObdToday}</strong>
              </span>
            )}

            {/* Truck Tally Match Check (Ordered vs Punched) */}
            {hasBotTally && vlTally ? (
              <span
                className={`inline-flex items-center gap-1 px-1.5 py-0.5 rounded text-[10px] font-bold border whitespace-nowrap ${
                  vlTally.status === 'MATCH'
                    ? 'bg-emerald-50 text-emerald-900 border-emerald-300'
                    : vlTally.status === 'SHORT'
                    ? 'bg-amber-50 text-amber-900 border-amber-300'
                    : 'bg-white text-slate-700 border-slate-300'
                }`}
                title="Active Truck Tally Check (Ordered vs SAP Punched)"
              >
                {vlTally.status === 'MATCH' ? (
                  <CheckCircle2 className="w-3 h-3 text-emerald-600 shrink-0" />
                ) : vlTally.status === 'SHORT' ? (
                  <AlertTriangle className="w-3 h-3 text-amber-600 shrink-0" />
                ) : null}
                {vlTally.status === 'MATCH'
                  ? `Tally OK · ${fmtQty(vlTally.punchedQty)}/${fmtQty(vlTally.demandQty)} CS`
                  : vlTally.status === 'SHORT'
                  ? `Short: -${fmtQty(vlTally.shortQty)} CS (${fmtQty(vlTally.punchedQty)}/${fmtQty(vlTally.demandQty)})`
                  : `Punched ${fmtQty(vlTally.punchedQty)}/${fmtQty(vlTally.demandQty)} CS`}
              </span>
            ) : todayStats.orderedBagsToday > 0 ? (
              <span
                className={`inline-flex items-center gap-1 px-1.5 py-0.5 rounded text-[10px] font-bold border whitespace-nowrap ${
                  todayStats.shortBagsToday === 0
                    ? 'bg-emerald-50 text-emerald-900 border-emerald-300'
                    : 'bg-white text-slate-700 border-slate-300'
                }`}
                title="Aaj ka Total Ordered vs Punched Tally"
              >
                {todayStats.shortBagsToday === 0 ? (
                  <CheckCircle2 className="w-3 h-3 text-emerald-600 shrink-0" />
                ) : null}
                Today Tally: {fmtQty(todayStats.punchedBagsToday)}/{fmtQty(todayStats.orderedBagsToday)} CS
                {todayStats.shortBagsToday > 0 ? ` (Bal ${fmtQty(todayStats.shortBagsToday)})` : ' ✓'}
              </span>
            ) : null}

            {vl01nStatus?.updatedAt && (
              <span className="text-[10px] text-slate-400 font-sans whitespace-nowrap hidden xl:inline">
                {fmtAgo(vl01nStatus.updatedAt, nowMs)}
              </span>
            )}
          </div>

          <div className="flex items-center gap-1.5 shrink-0">
            {vlRunning ? (
              <button
                type="button"
                onClick={onStopVl01nBot}
                className="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-rose-600 hover:bg-rose-700 text-white text-[10px] font-bold whitespace-nowrap transition-colors"
                title="SAP Tab par chal raha VL01N Bot turant stop karein"
              >
                <Square className="w-2.5 h-2.5 fill-current" />
                Stop
              </button>
            ) : (
              onRunVl01nBot && (
                <button
                  type="button"
                  onClick={() => onRunVl01nBot()}
                  className="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-emerald-700 hover:bg-emerald-800 text-white text-[10px] font-bold whitespace-nowrap transition-colors"
                  title="SAP tab par VL01N Auto-Run shuru karein"
                >
                  <Play className="w-2.5 h-2.5 fill-current" />
                  Run
                </button>
              )
            )}
            <button
              type="button"
              onClick={onStopVl01nBot}
              className="inline-flex items-center gap-1 px-1.5 py-0.5 rounded border border-rose-300 bg-white hover:bg-rose-50 text-rose-700 text-[10px] font-bold whitespace-nowrap transition-colors"
              title="Emergency Stop: SAP VL01N Bot turant rokein"
              style={{ display: vlRunning ? 'none' : 'inline-flex' }}
            >
              <Square className="w-2 h-2 fill-current" />
              Stop
            </button>
            {onOpenStockView && (
              <button
                type="button"
                onClick={onOpenStockView}
                className="inline-flex items-center gap-1 px-2 py-0.5 rounded border border-amber-300 bg-white hover:bg-amber-50 text-amber-900 text-[10.5px] font-bold whitespace-nowrap transition-colors"
                title="FG Stock / Pipeline & MB52 view kholein"
              >
                <Package className="w-3 h-3" />
                Stock
              </button>
            )}
            {onOpenRemoteControl && (
              <button
                type="button"
                onClick={onOpenRemoteControl}
                className={`inline-flex items-center gap-1 px-2 py-0.5 rounded border text-[10.5px] font-bold whitespace-nowrap transition-colors ${
                  remoteBotRunning
                    ? 'bg-emerald-700 text-white border-emerald-700'
                    : remotePcOnline
                    ? 'bg-emerald-50 text-emerald-900 border-emerald-300 hover:bg-emerald-100'
                    : 'bg-indigo-600 text-white border-indigo-700 hover:bg-indigo-700'
                }`}
                title="Phone se PC SAP Bot chalane ya PC Remote Receiver status dekhne ke liye kholein"
              >
                <Bot className="w-3 h-3" />
                <span>{isAndroidRuntime ? 'Bot Remote' : 'Remote Bot'}</span>
              </button>
            )}
            <button
              type="button"
              onClick={onOpenVl01nBot}
              className="hidden sm:inline-block px-2 py-0.5 rounded border border-indigo-300 bg-white hover:bg-indigo-50 text-indigo-800 text-[10.5px] font-bold whitespace-nowrap transition-colors"
            >
              VL01N Bot v8.17
            </button>
          </div>
        </div>

        {/* Right: Bill Print Bot v3.4 Live Telemetry & Strip Collapse */}
        <div className="hidden sm:flex flex-wrap items-center gap-x-2.5 gap-y-1 min-w-0">
          <div className="flex items-center gap-1.5 shrink-0">
            <Printer className="w-3.5 h-3.5 text-teal-700 shrink-0" />
            <span className="font-bold text-slate-900 tracking-tight whitespace-nowrap">
              Bill Print
            </span>
            <span
              className={`inline-flex items-center gap-1 px-1.5 py-0.5 rounded text-[10px] font-bold font-mono-num border whitespace-nowrap ${
                billRunning
                  ? 'bg-teal-100 text-teal-900 border-teal-300'
                  : billPhase === 'PAUSED_POWERCUT'
                  ? 'bg-amber-100 text-amber-950 border-amber-400'
                  : billPhase === 'DONE' && billFresh
                  ? 'bg-emerald-50 text-emerald-800 border-emerald-200'
                  : 'bg-white text-slate-600 border-slate-300'
              }`}
            >
              {billRunning && (
                <span className="w-1.5 h-1.5 rounded-xs bg-teal-600" />
              )}
              {billRunning
                ? `PRINTING · ${billPhase}`
                : billPhase === 'PAUSED_POWERCUT'
                ? 'RECOVERY'
                : billPhase === 'DONE' && billFresh
                ? 'DONE'
                : 'IDLE'}
            </span>
          </div>

          <div className="flex flex-wrap items-center gap-x-2 gap-y-0.5 font-mono-num text-[11px] text-slate-700">
            {billStatus && (billStatus.totalBills || billStatus.totalPrintedHistory || billStatus.lastPrintedBillNo) ? (
              <>
                {(billStatus.totalBills || 0) > 0 && (
                  <span className="whitespace-nowrap">
                    Q: <strong className="text-slate-900">{billStatus.cursor || 0}/{billStatus.totalBills}</strong>
                    {billStatus.activeBillNo ? ` (${billStatus.activeBillNo})` : ''}
                  </span>
                )}
                {billStatus.lastPrintedBillNo && (
                  <span className="text-slate-600 whitespace-nowrap">
                    Last: <strong className="text-teal-800">{billStatus.lastPrintedBillNo}</strong>
                  </span>
                )}
                {(billStatus.totalPrintedHistory || 0) > 0 && (
                  <span className="text-slate-600 whitespace-nowrap">
                    Count: <strong className="text-slate-900">{billStatus.totalPrintedHistory}</strong>
                  </span>
                )}
                {(billStatus.failedCount || 0) > 0 && (
                  <span className="text-rose-700 font-bold whitespace-nowrap">
                    Fail: {billStatus.failedCount}
                  </span>
                )}
                <span className="text-slate-500 text-[10px] whitespace-nowrap hidden sm:inline">
                  {billStatus.copies || 1}× · {billStatus.autoReturnSec || 2}s
                </span>
              </>
            ) : (
              <span className="text-slate-600 whitespace-nowrap">
                Pending Print: <strong className="text-rose-700">{todayStats.billPendingTrucks}</strong>
                {' · '}
                Printed Today: <strong className="text-teal-800">{todayStats.billsPrintedToday}</strong>
              </span>
            )}
          </div>

          <div className="flex items-center gap-1.5 shrink-0">
            {billRunning && (
              <button
                type="button"
                onClick={onStopBillBot}
                className="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-rose-600 hover:bg-rose-700 text-white text-[10px] font-bold whitespace-nowrap transition-colors"
                title="Bill Print Bot loop turant stop karein"
              >
                <Square className="w-2.5 h-2.5 fill-current" />
                Stop
              </button>
            )}
            <button
              type="button"
              onClick={onOpenBillBot}
              className="px-2 py-0.5 rounded border border-teal-300 bg-white hover:bg-teal-50 text-teal-800 text-[10.5px] font-bold whitespace-nowrap transition-colors"
            >
              Print Bot v3.4
            </button>
            <span className="h-3.5 w-px bg-slate-300 hidden sm:inline-block" aria-hidden="true" />
            <div className="flex items-center gap-1.5 shrink-0">
              <RefreshCw
                className={`w-3 h-3 text-sky-700 shrink-0 ${
                  sapSyncStatus?.scanning ? 'animate-spin' : ''
                }`}
              />
              {watchNeedsResume && watchFolderLabel && onResumeWatchPermission && (
                <button
                  type="button"
                  onClick={onResumeWatchPermission}
                  className="inline-flex items-center gap-1 px-2 py-0.5 rounded border border-amber-400 bg-amber-100 hover:bg-amber-200 text-amber-950 text-[10px] font-bold whitespace-nowrap transition-colors"
                  title={`Page reload ke baad "${watchFolderLabel}" folder auto-sync permission resume karein`}
                >
                  Resume Watch
                </button>
              )}
              {sapSyncStatus && (sapSyncStatus.scheduleMinutes || 0) > 0 && (
                <span
                  className="hidden md:inline font-mono-num text-[10px] text-sky-700 font-semibold whitespace-nowrap"
                  title={sapSyncStatus.lastCycleMsg || 'Hourly Tab Smart Go -> Export schedule active'}
                >
                  Auto {sapSyncStatus.scheduleMinutes}m
                </span>
              )}
              {sapSyncStatus && (sapSyncStatus.lastRowCount || 0) > 0 && (
                <span className="hidden lg:inline font-mono-num text-[10px] text-slate-600 whitespace-nowrap">
                  {sapSyncStatus.lastReportType === 'fg_stock'
                    ? 'MB52'
                    : sapSyncStatus.lastReportType === 'billing_obd'
                    ? 'VL06O'
                    : 'VA05'}{' '}
                  <strong className="text-sky-800">{sapSyncStatus.lastRowCount}r</strong>
                </span>
              )}
              {onRunSyncBot && !sapSyncStatus?.scanning && (
                <button
                  type="button"
                  onClick={onRunSyncBot}
                  className="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-sky-700 hover:bg-sky-800 text-white text-[10px] font-bold whitespace-nowrap transition-colors"
                  title={
                    isAndroidRuntime
                      ? 'Android: Office PC Cloud se latest SAP data pull karein (ya Phone SAP Sync Center kholein)'
                      : 'SAP tabs (Stock + VA05) par 1-click Live Sync + Export abhi chalayein'
                  }
                >
                  <Play className="w-2.5 h-2.5 fill-current" />
                  {isAndroidRuntime ? 'Cloud Pull' : 'Sync'}
                </button>
              )}
              <button
                type="button"
                onClick={onOpenSyncBot}
                className={`px-2 py-0.5 rounded border text-[10.5px] font-bold whitespace-nowrap transition-colors ${
                  sapSyncStatus?.phase === 'ERR_NO_TAB' || sapSyncStatus?.phase === 'NO_DATA'
                    ? 'border-amber-400 bg-amber-50 hover:bg-amber-100 text-amber-900'
                    : 'border-sky-300 bg-white hover:bg-sky-50 text-sky-800'
                }`}
                title={
                  isAndroidRuntime
                    ? 'Android SAP Sync Options: PC Cloud Pull ya Phone Excel (VA05/MB52/VL06O)'
                    : sapSyncStatus?.lastCycleMsg
                    ? `SAP Auto-Sync Bot v1.4 — ${sapSyncStatus.lastCycleMsg}`
                    : 'SAP Auto-Sync Bot v1.4 (Dual-Tab: Stock Multiple Material + Pending Order)'
                }
              >
                {sapSyncStatus?.scanning
                  ? sapSyncStatus.phase === 'RELOADING_TAB'
                    ? 'Reloading SAP...'
                    : sapSyncStatus.phase === 'CLICKING_GO'
                    ? 'Waiting Go (13s)...'
                    : sapSyncStatus.phase === 'EXPORTING'
                    ? 'Exporting...'
                    : 'Scanning SAP...'
                  : isAndroidRuntime
                  ? 'SAP Sync (Android)'
                  : sapSyncStatus?.phase === 'ERR_NO_TAB'
                  ? 'SAP Sync (No Tab)'
                  : sapSyncStatus?.phase === 'NO_DATA'
                  ? 'SAP Sync (0 Rows)'
                  : 'SAP Sync v1.4'}
              </button>
            </div>
            {onToggleInAppHud && (
              <button
                type="button"
                onClick={onToggleInAppHud}
                className={`inline-flex items-center gap-1 px-2 py-0.5 rounded text-[10.5px] font-bold whitespace-nowrap border transition-colors ${
                  inAppHudOpen
                    ? 'bg-[#1e1b4b] text-white border-[#1e1b4b]'
                    : 'bg-indigo-50 hover:bg-indigo-100 text-indigo-900 border-indigo-300'
                }`}
                title="App ke andar Floating Add-In HUD panel kholein"
              >
                <Bot className="w-3 h-3" />
                Live HUD
              </button>
            )}
            {!anyRunning && (
              <button
                type="button"
                onClick={() => toggleCollapsed(true)}
                className="inline-flex items-center gap-0.5 px-1.5 py-0.5 rounded border border-slate-200 bg-white hover:bg-slate-100 text-slate-500 hover:text-slate-800 text-[10px] whitespace-nowrap transition-colors"
                title="Compact / Hide Live Bot Strip"
              >
                <ChevronUp className="w-3 h-3" />
                Hide
              </button>
            )}
          </div>
        </div>
        {!anyRunning && (
          <div className="flex sm:hidden items-center justify-between pt-0.5">
            <span className="text-[10px] text-slate-500">
              Pending OBD: <strong>{todayStats.pendingObdTrucks}</strong>
            </span>
            <button
              type="button"
              onClick={() => toggleCollapsed(true)}
              className="inline-flex items-center gap-0.5 px-1.5 py-0.5 rounded border border-slate-200 bg-white text-slate-600 text-[10px] whitespace-nowrap"
            >
              <ChevronUp className="w-3 h-3" />
              Compact
            </button>
          </div>
        )}
      </div>
    </section>
  );
};
