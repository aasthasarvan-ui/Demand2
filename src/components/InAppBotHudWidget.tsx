import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  Bot,
  Check,
  CheckCircle2,
  ChevronLeft,
  ChevronRight,
  ClipboardCheck,
  ExternalLink,
  FastForward,
  FileText,
  GripHorizontal,
  Maximize2,
  Minimize2,
  Play,
  Printer,
  RefreshCw,
  RotateCcw,
  Settings2,
  ShieldCheck,
  SkipForward,
  Sparkles,
  Square,
  Truck,
  X,
  Zap,
} from 'lucide-react';
import { ArchiveRecord, CleanedOrderRow, DemandMatrixData, FgStockItem } from '../types/demand';
import {
  applySkuLedgerToQueuePayload,
  buildFioriVl01nQueuePayload,
  buildForceObdBalanceGroups,
  buildSeedLedgerFromArchive,
  getLocalDateIso,
  getTodayDemandSummaries,
  loadBatchSplitModeSetting,
  loadDc10SeparateSkuPatterns,
  loadPauseBeforePgiSetting,
  loadSaveObdOnlySetting,
  publishVl01nQueueToExtension,
  saveBatchSplitModeSetting,
  savePauseBeforePgiSetting,
  saveSaveObdOnlySetting,
  SKU_LEDGER_MIRROR_KEY,
  SkuLedgerEntry,
} from '../utils/fioriVl01nExtension';
import { SapSyncBotLiveStatus } from '../utils/fioriSapSyncExtension';
import {
  BillBotLiveStatus,
  LiveBotTodayArchiveStats,
  Vl01nBotLiveStatus,
} from './LiveBotStatusStrip';

export type InAppHudTab = 'vl01n' | 'billing' | 'sync_notes' | 'audit';

interface InAppBotHudWidgetProps {
  open: boolean;
  onClose: () => void;
  activeTab: InAppHudTab;
  onChangeTab: (tab: InAppHudTab) => void;
  vl01nStatus: Vl01nBotLiveStatus | null;
  billStatus: BillBotLiveStatus | null;
  sapSyncStatus: SapSyncBotLiveStatus | null;
  todayStats: LiveBotTodayArchiveStats;
  currentMatrix: DemandMatrixData | null;
  archive: ArchiveRecord[];
  cleanedData: CleanedOrderRow[];
  fgStock: FgStockItem[];
  materialSlocs: Record<string, string>;
  demandMeta?: Record<string, { driverMobile?: string }>;
  onRunVl01nBot: (focusTab?: boolean) => void;
  onStopVl01nBot: () => void;
  onStopBillBot: () => void;
  onOpenSetupModal: (mode: 'vl01n' | 'billing' | 'delivery_print' | 'sap_sync') => void;
  onOpenBulkObdModal?: () => void;
  onOpenVl06oReco?: () => void;
}

const HUD_POS_STORAGE_KEY = 'gd_inapp_bot_hud_pos_v1';
const HUD_MINIMIZED_STORAGE_KEY = 'gd_inapp_bot_hud_mini_v1';
const HUD_FOCUS_SAP_STORAGE_KEY = 'gd_inapp_bot_focus_sap_v1';

const fmtQty = (n: number | undefined): string => {
  const num = Math.round((Number(n) || 0) * 100) / 100;
  return Number.isInteger(num) ? String(num) : num.toFixed(2).replace(/\.?0+$/, '');
};

const normMatKey = (raw: string | undefined): string =>
  String(raw || '').trim().toUpperCase().replace(/^0+/, '') || '';

export const InAppBotHudWidget: React.FC<InAppBotHudWidgetProps> = ({
  open,
  onClose,
  activeTab,
  onChangeTab,
  vl01nStatus,
  billStatus,
  sapSyncStatus,
  todayStats,
  currentMatrix,
  archive,
  cleanedData,
  fgStock,
  materialSlocs,
  demandMeta,
  onRunVl01nBot,
  onStopVl01nBot,
  onStopBillBot,
  onOpenSetupModal,
  onOpenBulkObdModal,
  onOpenVl06oReco,
}) => {
  const [minimized, setMinimized] = useState<boolean>(() => {
    try {
      return localStorage.getItem(HUD_MINIMIZED_STORAGE_KEY) === '1';
    } catch {
      return false;
    }
  });
  const [focusSapOnCmd, setFocusSapOnCmd] = useState<boolean>(() => {
    try {
      return localStorage.getItem(HUD_FOCUS_SAP_STORAGE_KEY) !== '0';
    } catch {
      return true;
    }
  });
  const [pos, setPos] = useState<{ left: number; top: number } | null>(() => {
    try {
      const raw = localStorage.getItem(HUD_POS_STORAGE_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (parsed && Number.isFinite(parsed.left) && Number.isFinite(parsed.top)) {
          return { left: Number(parsed.left), top: Number(parsed.top) };
        }
      }
    } catch {
      // ignore
    }
    return null;
  });
  const [queueScope, setQueueScope] = useState<'today_and_pending' | 'today' | 'date' | 'current'>('today_and_pending');
  const [selectedDateIso, setSelectedDateIso] = useState<string>(() => getLocalDateIso());
  const [hudToast, setHudToast] = useState<string>('');
  const [showPreflightDetails, setShowPreflightDetails] = useState<boolean>(false);
  const [auditOnlyIssues, setAuditOnlyIssues] = useState<boolean>(false);
  const [pauseBeforePgiLocal, setPauseBeforePgiLocal] = useState<boolean>(() => loadPauseBeforePgiSetting());
  const [saveObdOnlyLocal, setSaveObdOnlyLocal] = useState<boolean>(() => loadSaveObdOnlySetting());
  const [batchModeLocal, setBatchModeLocal] = useState<'with_picking_plus' | 'button_only'>(() => loadBatchSplitModeSetting());

  const dragRef = useRef<{
    active: boolean;
    startX: number;
    startY: number;
    origLeft: number;
    origTop: number;
  }>({ active: false, startX: 0, startY: 0, origLeft: 0, origTop: 0 });
  const boxRef = useRef<HTMLDivElement | null>(null);

  useEffect(() => {
    if (typeof vl01nStatus?.pauseBeforePgi === 'boolean') {
      setPauseBeforePgiLocal(vl01nStatus.pauseBeforePgi);
    }
    if (typeof vl01nStatus?.saveObdOnly === 'boolean') {
      setSaveObdOnlyLocal(vl01nStatus.saveObdOnly);
    }
    if (vl01nStatus?.batchSplitMode === 'button_only' || vl01nStatus?.batchSplitMode === 'with_picking_plus') {
      setBatchModeLocal(vl01nStatus.batchSplitMode);
    }
  }, [vl01nStatus?.pauseBeforePgi, vl01nStatus?.saveObdOnly, vl01nStatus?.batchSplitMode]);

  useEffect(() => {
    if (!hudToast) return;
    const t = window.setTimeout(() => setHudToast(''), 2800);
    return () => window.clearTimeout(t);
  }, [hudToast]);

  useEffect(() => {
    if (!open) return;
    window.postMessage({ source: 'GD_APP_QUEUE', action: 'REQUEST_LIVE_STATUS' }, '*');
    window.postMessage({ source: 'GD_APP_CMD', action: 'REQUEST_BILL_LIVE_STATUS' }, '*');
    window.postMessage({ source: 'GD_APP_CMD', action: 'REQUEST_SYNC_STATUS' }, '*');
  }, [open]);

  useEffect(() => {
    const onMove = (ev: MouseEvent) => {
      if (!dragRef.current.active) return;
      const dx = ev.clientX - dragRef.current.startX;
      const dy = ev.clientY - dragRef.current.startY;
      const w = boxRef.current?.offsetWidth || 364;
      const h = boxRef.current?.offsetHeight || 160;
      const nextLeft = Math.max(8, Math.min(window.innerWidth - Math.min(w, 280) - 8, dragRef.current.origLeft + dx));
      const nextTop = Math.max(8, Math.min(window.innerHeight - Math.min(h, 80) - 8, dragRef.current.origTop + dy));
      setPos({ left: Math.round(nextLeft), top: Math.round(nextTop) });
    };
    const onUp = () => {
      if (!dragRef.current.active) return;
      dragRef.current.active = false;
      setPos((cur) => {
        if (cur) {
          try {
            localStorage.setItem(HUD_POS_STORAGE_KEY, JSON.stringify(cur));
          } catch {
            // ignore
          }
        }
        return cur;
      });
    };
    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
    return () => {
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
    };
  }, []);

  const readLocalLedger = (): Record<string, SkuLedgerEntry> => {
    try {
      const raw = localStorage.getItem(SKU_LEDGER_MIRROR_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (parsed && typeof parsed === 'object') return parsed as Record<string, SkuLedgerEntry>;
      }
    } catch {
      // ignore
    }
    return {};
  };

  const demandSummaries = useMemo(
    () => getTodayDemandSummaries(archive, currentMatrix, selectedDateIso, readLocalLedger()),
    [archive, currentMatrix, selectedDateIso]
  );

  const pendingSummariesCount = useMemo(
    () => demandSummaries.filter((d) => d.obdState !== 'PUNCHED').length,
    [demandSummaries]
  );

  // Live Pre-Run Preflight Analysis (Stock Shortage + Missing SLOC + Already Punched Check)
  const preflightReport = useMemo(() => {
    const stockByMat = new Map<string, number>();
    for (const item of fgStock) {
      const mk = normMatKey(item.materialCode);
      if (!mk) continue;
      stockByMat.set(mk, (stockByMat.get(mk) || 0) + Math.max(0, Number(item.stockQty) || 0));
    }

    const slocMap = new Map<string, string>();
    Object.entries(materialSlocs || {}).forEach(([k, v]) => {
      const mk = normMatKey(k);
      if (mk && String(v || '').trim()) slocMap.set(mk, String(v).trim());
    });

    const localLedger = readLocalLedger();
    const seed = buildSeedLedgerFromArchive(archive, localLedger);
    const effectiveLedger = { ...localLedger, ...seed };
    const dc10Skus = loadDc10SeparateSkuPatterns();

    const basePayload = buildFioriVl01nQueuePayload({
      scope: queueScope,
      targetDateIso: selectedDateIso,
      focusDemandId: currentMatrix && !currentMatrix.isMultiDemand ? currentMatrix.demandId : undefined,
      currentMatrix,
      archive,
      cleanedData,
      materialSlocs,
      demandMeta,
      dc10SeparateSkus: dc10Skus,
    });
    const filtered = applySkuLedgerToQueuePayload(basePayload, effectiveLedger, true).payload;

    const demandNeedByMat = new Map<string, number>();
    const shortIssues: Array<{
      demandId: string;
      vehicleNo: string;
      salesOrder: string;
      materialCode: string;
      needQty: number;
      availQty: number;
    }> = [];
    const missingSlocSet = new Set<string>();
    const blockedDemandIds = new Set<string>();

    for (const tr of filtered.trucks) {
      for (const ord of tr.orders) {
        for (const ln of ord.lines) {
          const mk = normMatKey(ln.materialNorm || ln.materialCode);
          if (!mk) continue;
          const need = Math.max(0, Number(ln.qty) || 0);
          demandNeedByMat.set(mk, (demandNeedByMat.get(mk) || 0) + need);
          const avail = stockByMat.get(mk);
          if (fgStock.length > 0 && (avail === undefined || avail + 0.001 < need)) {
            shortIssues.push({
              demandId: tr.demandId,
              vehicleNo: tr.vehicleNo,
              salesOrder: ord.salesOrder,
              materialCode: ln.materialCode || mk,
              needQty: need,
              availQty: Math.round((avail || 0) * 100) / 100,
            });
            blockedDemandIds.add(tr.demandId.trim().toUpperCase());
          }
          if (!ln.sloc && !slocMap.has(mk)) {
            missingSlocSet.add(ln.materialCode || mk);
          }
        }
      }
    }

    const cleanTrucks = filtered.trucks.filter(
      (t) => !blockedDemandIds.has(t.demandId.trim().toUpperCase())
    );
    const totalOrders = filtered.trucks.reduce((s, t) => s + t.orders.length, 0);
    const punchedDoneCount = demandSummaries.filter((d) => d.obdState === 'PUNCHED').length;

    return {
      totalTrucks: filtered.trucks.length,
      cleanTruckCount: cleanTrucks.length,
      cleanPayload: { ...filtered, trucks: cleanTrucks },
      totalOrders,
      punchedDoneCount,
      shortIssues,
      missingSlocs: Array.from(missingSlocSet),
      hasFgData: fgStock.length > 0,
    };
  }, [fgStock, materialSlocs, demandMeta, archive, currentMatrix, cleanedData, queueScope, selectedDateIso, demandSummaries]);

  // Shift-End 1-Page Reconciliation (Demand -> OBD -> Billing -> Print)
  const shiftAuditRows = useMemo(() => {
    const byDemand = new Map<
      string,
      {
        demandId: string;
        vehicleNo: string;
        dateIso: string;
        orderedQty: number;
        punchedQty: number;
        obdNos: Set<string>;
        billNos: Set<string>;
        rowCount: number;
        obdRows: number;
        billedRows: number;
      }
    >();

    for (const rec of archive) {
      const dIso = getLocalDateIso(rec.dateTime);
      if (selectedDateIso && dIso !== selectedDateIso) continue;
      const did = String(rec.demandId || '').trim().toUpperCase();
      if (!did) continue;
      let b = byDemand.get(did);
      if (!b) {
        b = {
          demandId: did,
          vehicleNo: String(rec.vehicleNo || '').trim().toUpperCase() || 'TRUCK',
          dateIso: dIso,
          orderedQty: 0,
          punchedQty: 0,
          obdNos: new Set<string>(),
          billNos: new Set<string>(),
          rowCount: 0,
          obdRows: 0,
          billedRows: 0,
        };
        byDemand.set(did, b);
      }
      const q = Math.max(0, Number(rec.qty) || 0);
      b.orderedQty += q;
      b.rowCount += 1;
      const obd = String(rec.sapObdNo || '').trim().toUpperCase();
      const bill = String(rec.sapBillNo || '').trim().toUpperCase();
      const isPunched = Boolean(obd) || /SAP\s*PUNCHED|BILLED/i.test(rec.status || '');
      if (isPunched) {
        b.punchedQty += q;
        b.obdRows += 1;
      }
      if (obd) obd.split(/[\s,;]+/).filter(Boolean).forEach((x) => b!.obdNos.add(x));
      if (bill) {
        b.billedRows += 1;
        bill.split(/[\s,;]+/).filter(Boolean).forEach((x) => b!.billNos.add(x));
      }
    }

    const list = Array.from(byDemand.values()).map((r) => {
      const ordered = Math.round(r.orderedQty * 100) / 100;
      const punched = Math.round(r.punchedQty * 100) / 100;
      const obdDone = r.obdRows > 0 && r.obdRows >= r.rowCount;
      const billDone = r.billedRows > 0 && r.billedRows >= r.rowCount;
      const isFullyMatched = obdDone && billDone && Math.abs(ordered - punched) < 0.01;
      return {
        ...r,
        ordered,
        punched,
        obdDone,
        billDone,
        isFullyMatched,
      };
    });

    list.sort((a, b) => Number(a.isFullyMatched) - Number(b.isFullyMatched) || a.demandId.localeCompare(b.demandId));
    return list;
  }, [archive, selectedDateIso]);

  if (!open) return null;

  const startDrag = (ev: React.MouseEvent<HTMLDivElement>) => {
    if ((ev.target as HTMLElement)?.closest('button')) return;
    const rect = boxRef.current?.getBoundingClientRect();
    if (!rect) return;
    dragRef.current = {
      active: true,
      startX: ev.clientX,
      startY: ev.clientY,
      origLeft: rect.left,
      origTop: rect.top,
    };
    ev.preventDefault();
  };

  const toggleMinimized = (next: boolean) => {
    setMinimized(next);
    try {
      localStorage.setItem(HUD_MINIMIZED_STORAGE_KEY, next ? '1' : '0');
    } catch {
      // ignore
    }
  };

  const toggleFocusSap = () => {
    setFocusSapOnCmd((prev) => {
      const next = !prev;
      try {
        localStorage.setItem(HUD_FOCUS_SAP_STORAGE_KEY, next ? '1' : '0');
      } catch {
        // ignore
      }
      setHudToast(next ? 'Mode: Click par SAP tab front me aayega' : 'Mode: Background Run (App me rahenge)');
      return next;
    });
  };

  const sendVlCmd = (action: string, extra?: Record<string, unknown>, toastMsg?: string) => {
    window.postMessage({ source: 'GD_APP_QUEUE', action, focusTab: focusSapOnCmd, ...(extra || {}) }, '*');
    if (toastMsg) setHudToast(toastMsg);
  };

  const sendBillCmd = (action: string, extra?: Record<string, unknown>, toastMsg?: string) => {
    const mergedExtra =
      action === 'REMOTE_BILL_ACTION'
        ? { ...extra, extra: { ...((extra?.extra as Record<string, unknown>) || {}), focusTab: focusSapOnCmd } }
        : extra;
    window.postMessage({ source: 'GD_APP_CMD', action, ...(mergedExtra || {}) }, '*');
    if (toastMsg) setHudToast(toastMsg);
  };

  const sendSyncCmd = (action: string, toastMsg?: string) => {
    window.postMessage({ source: 'GD_APP_CMD', action }, '*');
    if (toastMsg) setHudToast(toastMsg);
  };

  const handleQuickPushQueue = (mode: 'all' | 'balance_only' | 'clean_only') => {
    const localLedger = readLocalLedger();
    const seed = buildSeedLedgerFromArchive(archive, localLedger);
    const effectiveLedger = { ...localLedger, ...seed };
    const dc10Skus = loadDc10SeparateSkuPatterns();

    if (mode === 'clean_only') {
      if (!preflightReport.cleanPayload.trucks.length) {
        setHudToast('Koi 100% stock-ready clean truck nahi mila.');
        return;
      }
      publishVl01nQueueToExtension(preflightReport.cleanPayload, true);
      setHudToast(`Clean Only: ${preflightReport.cleanPayload.trucks.length} stock-ready truck(s) synced!`);
      return;
    }

    if (mode === 'balance_only') {
      const balGroups = buildForceObdBalanceGroups(effectiveLedger);
      const shortSet = new Set<string>();
      balGroups.forEach((g) => {
        if (g.demandId) shortSet.add(g.demandId.trim().toUpperCase());
      });
      demandSummaries.forEach((ds) => {
        if (ds.obdState === 'PARTIAL') shortSet.add(ds.demandId.trim().toUpperCase());
      });
      const targetIds = Array.from(shortSet);
      if (targetIds.length === 0) {
        setHudToast('Koi Short / Partial-ATP balance demand nahi mili.');
        return;
      }
      const rawShort = buildFioriVl01nQueuePayload({
        scope: 'pending_all',
        selectedDemandIds: targetIds,
        currentMatrix,
        archive,
        cleanedData,
        materialSlocs,
        demandMeta,
        skipAutoDc10Split: true,
        dc10SeparateSkus: dc10Skus,
      });
      const filtered = applySkuLedgerToQueuePayload(rawShort, effectiveLedger, true).payload;
      const finalTrucks =
        queueScope === 'date' && selectedDateIso
          ? filtered.trucks.filter((t) => String(t.dateIso || '') === selectedDateIso)
          : filtered.trucks;
      const balPayload = { ...filtered, trucks: finalTrucks };
      if (!balPayload.trucks.length) {
        setHudToast('Is date me koi Short / Balance OBD order pending nahi hai.');
        return;
      }
      publishVl01nQueueToExtension(balPayload, true);
      setHudToast(`Short / Balance Queue (${balPayload.trucks.length} truck) Extension me bheja!`);
      return;
    }

    const basePayload = buildFioriVl01nQueuePayload({
      scope: queueScope,
      targetDateIso: selectedDateIso,
      focusDemandId: currentMatrix && !currentMatrix.isMultiDemand ? currentMatrix.demandId : undefined,
      currentMatrix,
      archive,
      cleanedData,
      materialSlocs,
      demandMeta,
      dc10SeparateSkus: dc10Skus,
    });
    const payload = applySkuLedgerToQueuePayload(basePayload, effectiveLedger, true).payload;
    if (!payload.trucks.length) {
      setHudToast('Is filter me koi pending truck/order nahi mila.');
      return;
    }
    publishVl01nQueueToExtension(payload, true);
    setHudToast(`${payload.trucks.length} truck queue Extension me sync hua!`);
  };

  const vlRunning = Boolean(vl01nStatus?.running);
  const vlPhase = String(vl01nStatus?.phase || 'IDLE').toUpperCase();
  const billRunning = Boolean(billStatus?.running);
  const billPhase = String(billStatus?.phase || 'IDLE').toUpperCase();
  const syncScanning = Boolean(sapSyncStatus?.scanning);
  const anyRunning = vlRunning || billRunning || syncScanning;

  const billSec = Number(billStatus?.autoReturnSec ?? 4.5);
  const billCopies = Number(billStatus?.copies || 1) === 2 ? 2 : 1;
  const billEngine = String(billStatus?.printEngine || 'iframe');
  const billLoop = String(billStatus?.loopMode || 'single');

  const sapLinked = Boolean(vl01nStatus?.sapTabOpen || billStatus?.sapTabOpen || vlRunning || billRunning);
  const positionClass = pos ? '' : 'right-4 bottom-5';
  const dynamicStyle = pos ? { left: `${pos.left}px`, top: `${pos.top}px` } : undefined;

  if (minimized) {
    return (
      <div
        ref={boxRef}
        style={dynamicStyle}
        className={`no-print fixed z-[9990] ${positionClass} select-none rounded-md shadow-xl border border-slate-700 bg-slate-900 text-white px-2.5 py-1.5 flex items-center gap-2 text-[11px] font-mono`}
      >
        <div
          onMouseDown={startDrag}
          className="flex items-center gap-1.5 cursor-grab active:cursor-grabbing"
          title="Drag karke kahin bhi move karein"
        >
          <span
            className={`w-2 h-2 rounded-xs ${
              anyRunning ? 'bg-emerald-400' : sapLinked ? 'bg-emerald-400' : 'bg-amber-400'
            }`}
          />
          <Bot className="w-3.5 h-3.5 text-amber-300" />
          <span className="font-bold tracking-tight">
            {vlRunning
              ? `VL01N · ${vl01nStatus?.vehicleNo || vl01nStatus?.salesOrder || vlPhase}`
              : billRunning
              ? `Print · ${billStatus?.activeBillNo || billPhase}`
              : syncScanning
              ? `SAP Sync · ${sapSyncStatus?.phase || 'Scanning'}`
              : `SAP HUD · Pend ${todayStats.pendingObdTrucks} / Bill ${todayStats.billPendingTrucks}`}
          </span>
        </div>

        {activeTab === 'billing' ? (
          billRunning ? (
            <button
              type="button"
              onClick={onStopBillBot}
              className="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-rose-600 hover:bg-rose-500 text-white font-bold text-[10px]"
            >
              <Square className="w-2.5 h-2.5 fill-current" />
              Stop
            </button>
          ) : (
            <button
              type="button"
              onClick={() => sendBillCmd('REMOTE_BILL_ACTION', { cmd: 'auto_print' }, 'Bill Print start command sent!')}
              className="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-teal-600 hover:bg-teal-500 text-white font-bold text-[10px]"
            >
              <Play className="w-2.5 h-2.5 fill-current" />
              Print
            </button>
          )
        ) : vlRunning ? (
          <button
            type="button"
            onClick={onStopVl01nBot}
            className="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-rose-600 hover:bg-rose-500 text-white font-bold text-[10px]"
          >
            <Square className="w-2.5 h-2.5 fill-current" />
            Stop
          </button>
        ) : (
          <button
            type="button"
            onClick={() => onRunVl01nBot(focusSapOnCmd)}
            className="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-emerald-600 hover:bg-emerald-500 text-white font-bold text-[10px]"
          >
            <Play className="w-2.5 h-2.5 fill-current" />
            Run
          </button>
        )}

        <button
          type="button"
          onClick={() => toggleMinimized(false)}
          className="p-1 rounded hover:bg-white/15 text-slate-200"
          title="HUD Expand karein"
        >
          <Maximize2 className="w-3 h-3" />
        </button>
        <button
          type="button"
          onClick={onClose}
          className="p-1 rounded hover:bg-rose-500/30 text-slate-300 hover:text-white"
          title="Close In-App HUD"
        >
          <X className="w-3 h-3" />
        </button>
      </div>
    );
  }

  const visibleAuditRows = auditOnlyIssues ? shiftAuditRows.filter((r) => !r.isFullyMatched) : shiftAuditRows;
  const auditIssuesCount = shiftAuditRows.filter((r) => !r.isFullyMatched).length;

  return (
    <aside
      ref={boxRef}
      aria-label="In-App SAP Bot Floating HUD"
      style={dynamicStyle}
      className={`no-print fixed z-[9990] ${positionClass} w-[374px] max-w-[calc(100vw-16px)] rounded-md border border-slate-400 bg-white shadow-[0_14px_36px_rgba(15,23,42,0.28)] overflow-hidden flex flex-col text-[11px] text-slate-800`}
    >
      {/* Draggable Dark Add-In Header */}
      <div
        onMouseDown={startDrag}
        className="flex items-center justify-between gap-2 px-2.5 py-2 bg-slate-900 border-b border-slate-800 text-white cursor-grab active:cursor-grabbing select-none"
      >
        <div className="flex items-center gap-1.5 min-w-0">
          <GripHorizontal className="w-3.5 h-3.5 text-slate-400 shrink-0" />
          <span className="font-bold tracking-tight text-[11.5px] truncate">
            {activeTab === 'vl01n'
              ? 'VL01N Workstation HUD'
              : activeTab === 'billing'
              ? 'Bill Print Workstation'
              : activeTab === 'audit'
              ? 'Shift Audit & Tally'
              : 'Sync & Delivery HUD'}
          </span>
          <span className="px-1.5 py-0.5 rounded bg-sky-500 text-slate-950 font-mono font-extrabold text-[9.5px] leading-none shrink-0">
            {activeTab === 'vl01n' ? 'v8.17' : activeTab === 'billing' ? 'v3.4' : 'v1.4'}
          </span>
        </div>

        <div className="flex items-center gap-1 shrink-0">
          <button
            type="button"
            onClick={toggleFocusSap}
            className={`px-1.5 py-0.5 rounded text-[9px] font-bold border ${
              focusSapOnCmd
                ? 'bg-emerald-500/20 text-emerald-200 border-emerald-400/40'
                : 'bg-amber-500/25 text-amber-200 border-amber-400/50'
            }`}
            title={
              focusSapOnCmd
                ? 'Abhi: Run karne par SAP tab samne khulega'
                : 'Abhi: Background mode — SAP tab piche chalta rahega, aap App me rahenge'
            }
          >
            {focusSapOnCmd ? 'Focus SAP' : 'BG Run'}
          </button>
          <button
            type="button"
            onClick={() =>
              onOpenSetupModal(
                activeTab === 'billing'
                  ? 'billing'
                  : activeTab === 'sync_notes'
                  ? 'sap_sync'
                  : 'vl01n'
              )
            }
            className="inline-flex items-center gap-1 px-1.5 py-0.5 rounded bg-white/10 hover:bg-white/20 text-indigo-100 text-[9.5px] font-semibold"
            title="Full Bot Setup / Extension Download kholein"
          >
            <Settings2 className="w-2.5 h-2.5" />
            Setup
          </button>
          <button
            type="button"
            onClick={() => toggleMinimized(true)}
            className="p-1 rounded bg-white/10 hover:bg-white/20 text-white"
            title="Mini-Pill me chhota karein"
          >
            <Minimize2 className="w-3 h-3" />
          </button>
          <button
            type="button"
            onClick={onClose}
            className="p-1 rounded bg-rose-500/80 hover:bg-rose-500 text-white"
            title="HUD band karein (Live Bot Strip se kabhi bhi dubara kholein)"
          >
            <X className="w-3 h-3" />
          </button>
        </div>
      </div>

      {/* Mode Switcher Tabs (4 Tabs) */}
      <div className="grid grid-cols-4 border-b border-slate-300 bg-white text-[10px] font-bold">
        <button
          type="button"
          onClick={() => onChangeTab('vl01n')}
          className={`flex items-center justify-center gap-1 py-1.5 border-b-2 transition-colors ${
            activeTab === 'vl01n'
              ? 'border-teal-700 bg-teal-50/70 text-teal-900'
              : 'border-transparent text-slate-600 hover:bg-slate-50'
          }`}
        >
          <Truck className="w-3 h-3" />
          <span>VL01N</span>
          {vlRunning && <span className="w-1.5 h-1.5 rounded-xs bg-emerald-500" />}
        </button>
        <button
          type="button"
          onClick={() => onChangeTab('billing')}
          className={`flex items-center justify-center gap-1 py-1.5 border-b-2 transition-colors ${
            activeTab === 'billing'
              ? 'border-sky-700 bg-sky-50/70 text-sky-900'
              : 'border-transparent text-slate-600 hover:bg-slate-50'
          }`}
        >
          <Printer className="w-3 h-3" />
          <span>Print</span>
          {billRunning && <span className="w-1.5 h-1.5 rounded-xs bg-amber-500" />}
        </button>
        <button
          type="button"
          onClick={() => onChangeTab('audit')}
          className={`flex items-center justify-center gap-1 py-1.5 border-b-2 transition-colors ${
            activeTab === 'audit'
              ? 'border-emerald-700 bg-emerald-50/70 text-emerald-900'
              : 'border-transparent text-slate-600 hover:bg-slate-50'
          }`}
        >
          <ClipboardCheck className="w-3 h-3" />
          <span>Audit</span>
          {auditIssuesCount > 0 && (
            <span className="px-1 rounded bg-amber-400 text-slate-950 text-[8.5px] font-mono font-extrabold">
              {auditIssuesCount}
            </span>
          )}
        </button>
        <button
          type="button"
          onClick={() => onChangeTab('sync_notes')}
          className={`flex items-center justify-center gap-1 py-1.5 border-b-2 transition-colors ${
            activeTab === 'sync_notes'
              ? 'border-slate-800 bg-slate-100 text-slate-900'
              : 'border-transparent text-slate-600 hover:bg-slate-50'
          }`}
        >
          <RefreshCw className={`w-3 h-3 ${syncScanning ? 'animate-spin' : ''}`} />
          <span>Sync</span>
        </button>
      </div>

      {/* Direct SAP Fiori Tile Command Bar */}
      <div className="px-2.5 py-1.5 bg-slate-900 text-slate-100 flex items-center justify-between gap-1 text-[9.5px]">
        <span className="inline-flex items-center gap-1 font-bold text-slate-300 shrink-0">
          <span
            className={`w-1.5 h-1.5 rounded-full ${sapLinked ? 'bg-emerald-400' : 'bg-amber-400'}`}
          />
          SAP:
        </span>
        <div className="flex items-center gap-1 flex-wrap justify-end">
          {(
            [
              ['vl01n', 'VL01N'],
              ['billing', 'Billing'],
              ['delivery_notes', 'DN Out'],
              ['va05', 'VA05'],
              ['mb52', 'MB52'],
            ] as const
          ).map(([target, lbl]) => (
            <button
              key={target}
              type="button"
              onClick={() =>
                sendVlCmd(
                  'REMOTE_OPEN_SAP_APP',
                  { target },
                  `SAP ${lbl} tab focus / open kiya!`
                )
              }
              className="inline-flex items-center gap-0.5 px-1.5 py-0.5 rounded bg-slate-800 hover:bg-indigo-600 text-slate-100 border border-slate-700 font-semibold"
              title={`SAP Fiori me ${lbl} seedha kholein ya focus karein`}
            >
              <ExternalLink className="w-2 h-2 opacity-70" />
              {lbl}
            </button>
          ))}
        </div>
      </div>

      {/* Body */}
      <div className="p-2.5 space-y-2 max-h-[calc(100vh-185px)] overflow-y-auto bg-slate-50/70">
        {hudToast && (
          <div className="px-2 py-1 rounded-md bg-emerald-50 border border-emerald-300 text-emerald-900 font-semibold text-[10px] flex items-center gap-1.5">
            <Check className="w-3 h-3 text-emerald-700 shrink-0" />
            <span className="truncate">{hudToast}</span>
          </div>
        )}

        {activeTab === 'vl01n' && (
          <>
            {/* Quick Queue Builder + Pre-Run Preflight Guard */}
            <div className="rounded-lg border border-indigo-200 bg-white p-2 space-y-1.5">
              <div className="flex items-center justify-between gap-1.5">
                <div className="flex items-center gap-1 flex-wrap">
                  {(
                    [
                      ['today_and_pending', 'Today+Pend'],
                      ['today', 'Today'],
                      ['date', 'Date'],
                      ['current', 'Current'],
                    ] as const
                  ).map(([val, lbl]) => (
                    <button
                      key={val}
                      type="button"
                      onClick={() => setQueueScope(val)}
                      className={`px-1.5 py-0.5 rounded text-[9.5px] font-bold border ${
                        queueScope === val
                          ? 'bg-indigo-700 text-white border-indigo-700'
                          : 'bg-slate-50 text-slate-700 border-slate-200 hover:bg-slate-100'
                      }`}
                    >
                      {lbl}
                    </button>
                  ))}
                </div>
                {queueScope === 'date' && (
                  <input
                    type="date"
                    value={selectedDateIso}
                    onChange={(e) => setSelectedDateIso(e.target.value)}
                    className="px-1 py-0.5 rounded border border-slate-300 text-[9.5px] font-mono-num"
                  />
                )}
              </div>

              {/* Pre-Run Preflight Status Strip */}
              <div
                className={`rounded border px-2 py-1 text-[9.5px] ${
                  preflightReport.shortIssues.length > 0 || preflightReport.missingSlocs.length > 0
                    ? 'bg-amber-50 border-amber-300 text-amber-950'
                    : 'bg-emerald-50 border-emerald-200 text-emerald-950'
                }`}
              >
                <div className="flex items-center justify-between gap-1">
                  <span className="font-bold flex items-center gap-1">
                    <ShieldCheck className="w-3 h-3 shrink-0" />
                    Preflight: {preflightReport.cleanTruckCount}/{preflightReport.totalTrucks} Ready
                    {preflightReport.shortIssues.length > 0 && (
                      <span className="text-rose-700">· {preflightReport.shortIssues.length} Short</span>
                    )}
                    {preflightReport.missingSlocs.length > 0 && (
                      <span className="text-amber-800">· {preflightReport.missingSlocs.length} NoSLOC</span>
                    )}
                  </span>
                  {(preflightReport.shortIssues.length > 0 || preflightReport.missingSlocs.length > 0) && (
                    <button
                      type="button"
                      onClick={() => setShowPreflightDetails((v) => !v)}
                      className="font-extrabold underline text-[9px]"
                    >
                      {showPreflightDetails ? 'Hide' : 'Details'}
                    </button>
                  )}
                </div>
                {!preflightReport.hasFgData && (
                  <div className="text-[9px] text-slate-600 mt-0.5">
                    Tip: MB52 FG Stock sync hone par Zero-Stock SKUs pehle hi catch honge.
                  </div>
                )}
                {showPreflightDetails && (
                  <div className="mt-1 pt-1 border-t border-amber-200 space-y-0.5 max-h-20 overflow-y-auto font-mono-num text-[9px]">
                    {preflightReport.shortIssues.map((it, idx) => (
                      <div key={`${it.salesOrder}-${it.materialCode}-${idx}`} className="text-rose-900">
                        {it.vehicleNo} · SO {it.salesOrder} · {it.materialCode}: Need {fmtQty(it.needQty)} / FG {fmtQty(it.availQty)}
                      </div>
                    ))}
                    {preflightReport.missingSlocs.length > 0 && (
                      <div className="text-amber-900">
                        Missing SLOC: {preflightReport.missingSlocs.slice(0, 6).join(', ')}
                      </div>
                    )}
                  </div>
                )}
              </div>

              <div className="grid grid-cols-3 gap-1">
                <button
                  type="button"
                  onClick={() => handleQuickPushQueue('all')}
                  className="inline-flex items-center justify-center gap-1 py-1 px-1.5 rounded bg-indigo-600 hover:bg-indigo-700 text-white font-bold text-[10px]"
                  title="Selected trucks ka queue SAP Extension me load karein"
                >
                  <Zap className="w-2.5 h-2.5" />
                  Sync Q ({pendingSummariesCount})
                </button>
                <button
                  type="button"
                  onClick={() =>
                    handleQuickPushQueue(
                      preflightReport.shortIssues.length > 0 && preflightReport.cleanTruckCount > 0
                        ? 'clean_only'
                        : 'balance_only'
                    )
                  }
                  className="inline-flex items-center justify-center gap-1 py-1 px-1.5 rounded bg-amber-600 hover:bg-amber-700 text-white font-bold text-[10px]"
                  title={
                    preflightReport.shortIssues.length > 0 && preflightReport.cleanTruckCount > 0
                      ? 'Sirf stock-ready Clean trucks Extension me bhejein (short stock skip)'
                      : 'Sirf Short / Balance ATP orders alag queue me run karne ke liye bhejein'
                  }
                >
                  <Sparkles className="w-2.5 h-2.5" />
                  {preflightReport.shortIssues.length > 0 && preflightReport.cleanTruckCount > 0
                    ? `Clean (${preflightReport.cleanTruckCount})`
                    : 'Bal Sweep'}
                </button>
                {onOpenBulkObdModal ? (
                  <button
                    type="button"
                    onClick={onOpenBulkObdModal}
                    className="inline-flex items-center justify-center gap-1 py-1 px-1.5 rounded border border-slate-300 bg-white hover:bg-slate-100 text-slate-800 font-bold text-[10px]"
                    title="SAP OBDs ko App Archive rows se match/sync karein"
                  >
                    <RotateCcw className="w-2.5 h-2.5" />
                    Sync OBDs
                  </button>
                ) : (
                  <button
                    type="button"
                    onClick={() => onOpenSetupModal('vl01n')}
                    className="inline-flex items-center justify-center gap-1 py-1 px-1.5 rounded border border-slate-300 bg-white hover:bg-slate-100 text-slate-800 font-bold text-[10px]"
                  >
                    Full Modal
                  </button>
                )}
              </div>
            </div>

            {/* Active Job Telemetry Card */}
            <div className="rounded-lg border border-slate-200 bg-white p-2 space-y-1.5 shadow-xs">
              <div className="flex items-start justify-between gap-2">
                <div className="min-w-0">
                  <div className="flex items-center gap-1.5 flex-wrap">
                    <span className="font-mono-num font-extrabold text-[12px] text-slate-900">
                      {vl01nStatus?.vehicleNo || 'No Active Truck'}
                    </span>
                    {vl01nStatus?.demandId && (
                      <span className="px-1.5 py-0.5 rounded bg-indigo-50 text-indigo-800 border border-indigo-200 font-mono-num font-bold text-[9.5px]">
                        {vl01nStatus.demandId}
                      </span>
                    )}
                    {(vl01nStatus?.splitTotal || 0) > 1 && (
                      <span className="px-1.5 py-0.5 rounded bg-violet-100 text-violet-900 font-bold text-[9.5px]">
                        Split {vl01nStatus?.splitIndex || 1}/{vl01nStatus?.splitTotal}
                      </span>
                    )}
                  </div>
                  <div className="text-[10px] text-slate-600 font-mono-num truncate mt-0.5">
                    SO: <strong className="text-slate-900">{vl01nStatus?.salesOrder || '-'}</strong>
                    {vl01nStatus?.drCode ? ` · ${vl01nStatus.drCode}` : ''}
                    {vl01nStatus?.partyName ? ` · ${vl01nStatus.partyName}` : ''}
                  </div>
                </div>
                <span
                  className={`px-1.5 py-0.5 rounded text-[9.5px] font-extrabold font-mono-num border shrink-0 ${
                    vlPhase === 'PAUSED_PGI'
                      ? 'bg-amber-100 text-amber-900 border-amber-300'
                      : vlRunning
                      ? 'bg-emerald-100 text-emerald-900 border-emerald-300'
                      : 'bg-slate-100 text-slate-700 border-slate-300'
                  }`}
                >
                  {vlRunning ? vlPhase : vlPhase === 'DONE' ? 'DONE' : 'IDLE'}
                </span>
              </div>

              <div className="flex items-center justify-between gap-2 text-[10px] font-mono-num text-slate-600 pt-1 border-t border-slate-100">
                <span>
                  SO <strong>{vl01nStatus?.orderIndex || 0}/{vl01nStatus?.truckOrders || 0}</strong>
                  {' · '}
                  Trk <strong>{vl01nStatus?.truckIndex || 0}/{vl01nStatus?.totalTrucks || 0}</strong>
                </span>
                <span>
                  OBD: <strong className="text-emerald-700">{vl01nStatus?.obdCount || 0}</strong>
                  {vl01nStatus?.lastObdNo ? ` (${vl01nStatus.lastObdNo})` : ''}
                </span>
              </div>

              {vl01nStatus?.tally && vl01nStatus.tally.demandQty > 0 && (
                <div
                  className={`flex items-center justify-between px-2 py-1 rounded text-[10px] font-bold border ${
                    vl01nStatus.tally.status === 'MATCH'
                      ? 'bg-emerald-50 text-emerald-900 border-emerald-200'
                      : vl01nStatus.tally.status === 'SHORT'
                      ? 'bg-amber-50 text-amber-900 border-amber-200'
                      : 'bg-slate-50 text-slate-700 border-slate-200'
                  }`}
                >
                  <span className="flex items-center gap-1">
                    {vl01nStatus.tally.status === 'MATCH' ? (
                      <CheckCircle2 className="w-3 h-3 text-emerald-600" />
                    ) : vl01nStatus.tally.status === 'SHORT' ? (
                      <AlertTriangle className="w-3 h-3 text-amber-600" />
                    ) : null}
                    Tally: {fmtQty(vl01nStatus.tally.punchedQty)} / {fmtQty(vl01nStatus.tally.demandQty)} CS
                  </span>
                  <span>
                    {vl01nStatus.tally.shortQty > 0
                      ? `Bal: ${fmtQty(vl01nStatus.tally.shortQty)}`
                      : '100% OK'}
                  </span>
                </div>
              )}

              {/* Prev / Run / Stop / Next */}
              <div className="grid grid-cols-4 gap-1 pt-0.5">
                <button
                  type="button"
                  onClick={() => sendVlCmd('REMOTE_STEP_ORDER', { delta: -1 }, 'Cursor moved Prev SO')}
                  className="inline-flex items-center justify-center gap-0.5 py-1.5 rounded border border-slate-300 bg-white hover:bg-slate-100 font-bold text-[10px]"
                  title="Previous Sales Order"
                >
                  <ChevronLeft className="w-3 h-3" />
                  Prev
                </button>
                {vlRunning ? (
                  <button
                    type="button"
                    onClick={onStopVl01nBot}
                    className="col-span-2 inline-flex items-center justify-center gap-1 py-1.5 rounded bg-rose-600 hover:bg-rose-700 text-white font-extrabold text-[10.5px]"
                  >
                    <Square className="w-3 h-3 fill-current" />
                    STOP AUTO
                  </button>
                ) : (
                  <button
                    type="button"
                    onClick={() => onRunVl01nBot(focusSapOnCmd)}
                    className="col-span-2 inline-flex items-center justify-center gap-1 py-1.5 rounded bg-emerald-700 hover:bg-emerald-800 text-white font-extrabold text-[10.5px]"
                  >
                    <Play className="w-3 h-3 fill-current" />
                    RUN AUTO
                  </button>
                )}
                <button
                  type="button"
                  onClick={() => sendVlCmd('REMOTE_STEP_ORDER', { delta: 1 }, 'Cursor moved Next SO')}
                  className="inline-flex items-center justify-center gap-0.5 py-1.5 rounded border border-slate-300 bg-white hover:bg-slate-100 font-bold text-[10px]"
                  title="Next Sales Order"
                >
                  Next
                  <ChevronRight className="w-3 h-3" />
                </button>
              </div>
            </div>

            {/* 4-Step Manual/Remote SAP Buttons + Skip */}
            <div className="grid grid-cols-5 gap-1">
              {(
                [
                  ['RUN_STEP_1', '1. SO'],
                  ['RUN_STEP_2', '2. Verify'],
                  ['RUN_STEP_3', '3. Veh'],
                  ['RUN_FILL_VEH_AND_PGI', saveObdOnlyLocal ? '4. Save' : '4. PGI'],
                  ['SKIP_CURRENT', 'Skip'],
                ] as const
              ).map(([sa, lbl]) => (
                <button
                  key={sa}
                  type="button"
                  onClick={() => sendVlCmd('REMOTE_STEP_ACTION', { stepAction: sa }, `SAP tab par ${lbl} trigger kiya`)}
                  className={`py-1 px-1 rounded font-bold text-[9.5px] border ${
                    sa === 'SKIP_CURRENT'
                      ? 'bg-rose-50 hover:bg-rose-100 text-rose-800 border-rose-200'
                      : sa === 'RUN_FILL_VEH_AND_PGI'
                      ? 'bg-amber-50 hover:bg-amber-100 text-amber-900 border-amber-300'
                      : 'bg-white hover:bg-indigo-50 text-slate-800 border-slate-300'
                  }`}
                >
                  {lbl}
                </button>
              ))}
            </div>

            {/* Speed Profile & Toggles */}
            <div className="rounded-lg border border-slate-200 bg-white p-2 space-y-1.5">
              <div className="flex items-center justify-between gap-1">
                <span className="text-[9.5px] font-bold text-slate-500 uppercase tracking-wide">Speed</span>
                <div className="flex items-center gap-1">
                  {(['sync', 'turbo', 'slow'] as const).map((sp) => {
                    const active = (vl01nStatus?.speedProfile || 'sync') === sp;
                    return (
                      <button
                        key={sp}
                        type="button"
                        onClick={() => sendVlCmd('REMOTE_SET_SPEED', { profile: sp }, `Speed -> ${sp.toUpperCase()}`)}
                        className={`px-2 py-0.5 rounded text-[9.5px] font-bold border uppercase ${
                          active
                            ? 'bg-slate-900 text-white border-slate-900'
                            : 'bg-slate-50 text-slate-700 border-slate-200 hover:bg-slate-100'
                        }`}
                      >
                        {sp}
                      </button>
                    );
                  })}
                </div>
              </div>

              <div className="grid grid-cols-2 gap-1 text-[9.5px] font-bold">
                <button
                  type="button"
                  onClick={() => {
                    const next = savePauseBeforePgiSetting(!pauseBeforePgiLocal);
                    setPauseBeforePgiLocal(next);
                    setHudToast(`Pause @ PGI: ${next ? 'ON' : 'OFF'}`);
                  }}
                  className={`py-1 px-1.5 rounded border text-left ${
                    pauseBeforePgiLocal
                      ? 'bg-amber-100 text-amber-950 border-amber-300'
                      : 'bg-slate-50 text-slate-600 border-slate-200'
                  }`}
                >
                  ⏸ Pause @ PGI: {pauseBeforePgiLocal ? 'ON' : 'OFF'}
                </button>
                <button
                  type="button"
                  onClick={() => {
                    const next = saveSaveObdOnlySetting(!saveObdOnlyLocal);
                    setSaveObdOnlyLocal(next);
                    setHudToast(`Save OBD Only: ${next ? 'ON' : 'OFF'}`);
                  }}
                  className={`py-1 px-1.5 rounded border text-left ${
                    saveObdOnlyLocal
                      ? 'bg-sky-100 text-sky-950 border-sky-300'
                      : 'bg-slate-50 text-slate-600 border-slate-200'
                  }`}
                >
                  💾 Save Only: {saveObdOnlyLocal ? 'ON' : 'OFF'}
                </button>
                <button
                  type="button"
                  onClick={() => {
                    const next = !(vl01nStatus?.autoContinueTruck);
                    sendVlCmd('SET_AUTO_NEXT_TRUCK', { enabled: next }, `Auto Next Truck: ${next ? 'ON' : 'OFF'}`);
                  }}
                  className={`py-1 px-1.5 rounded border text-left ${
                    vl01nStatus?.autoContinueTruck
                      ? 'bg-emerald-100 text-emerald-950 border-emerald-300'
                      : 'bg-slate-50 text-slate-600 border-slate-200'
                  }`}
                >
                  🚛 Auto Next Trk: {vl01nStatus?.autoContinueTruck ? 'ON' : 'OFF'}
                </button>
                <button
                  type="button"
                  onClick={() => {
                    const next = batchModeLocal === 'button_only' ? 'with_picking_plus' : 'button_only';
                    saveBatchSplitModeSetting(next);
                    setBatchModeLocal(next);
                    setHudToast(`Batch Mode: ${next === 'button_only' ? 'Btn Only' : 'Split+Pick'}`);
                  }}
                  className={`py-1 px-1.5 rounded border text-left ${
                    batchModeLocal === 'with_picking_plus'
                      ? 'bg-indigo-100 text-indigo-950 border-indigo-300'
                      : 'bg-slate-50 text-slate-600 border-slate-200'
                  }`}
                >
                  ⚙ Batch: {batchModeLocal === 'button_only' ? 'Btn Only' : 'Split+Pick'}
                </button>
              </div>
            </div>

            {/* Live Captured OBDs & Skipped Feed */}
            {((vl01nStatus?.recentLogs && vl01nStatus.recentLogs.length > 0) ||
              (vl01nStatus?.skippedOrders && vl01nStatus.skippedOrders.length > 0)) && (
              <div className="rounded-lg border border-slate-200 bg-white p-2 space-y-1.5">
                {vl01nStatus?.recentLogs && vl01nStatus.recentLogs.length > 0 && (
                  <div>
                    <div className="text-[9.5px] font-bold text-slate-500 uppercase mb-1">
                      Recent Captured OBDs ({vl01nStatus.obdCount || 0})
                    </div>
                    <div className="space-y-1 max-h-24 overflow-y-auto">
                      {vl01nStatus.recentLogs.map((l, i) => (
                        <div
                          key={`${l.obdNo}-${i}`}
                          className="flex items-center justify-between px-1.5 py-0.5 rounded bg-emerald-50/70 border border-emerald-200 font-mono-num text-[9.5px]"
                        >
                          <span className="font-bold text-emerald-900">{l.obdNo || '-'}</span>
                          <span className="text-slate-600 truncate max-w-[170px]">
                            SO {l.salesOrder} {l.vehicleNo ? `· ${l.vehicleNo}` : ''}
                          </span>
                        </div>
                      ))}
                    </div>
                  </div>
                )}

                {vl01nStatus?.skippedOrders && vl01nStatus.skippedOrders.length > 0 && (
                  <div className="pt-1 border-t border-slate-100">
                    <div className="flex items-center justify-between mb-1">
                      <span className="text-[9.5px] font-bold text-rose-700">
                        Skipped ({vl01nStatus.skippedCount || vl01nStatus.skippedOrders.length})
                      </span>
                      <button
                        type="button"
                        onClick={() => sendVlCmd('REMOTE_CLEAR_SKIPPED_LOG', {}, 'Skipped list cleared')}
                        className="text-[9px] font-bold text-rose-700 underline"
                      >
                        Clear
                      </button>
                    </div>
                    <div className="space-y-1 max-h-20 overflow-y-auto">
                      {vl01nStatus.skippedOrders.map((s, i) => (
                        <div
                          key={`${s.salesOrder}-${i}`}
                          className="px-1.5 py-0.5 rounded bg-rose-50 border border-rose-200 text-[9.5px] text-rose-900 truncate"
                          title={s.reason}
                        >
                          <strong>SO {s.salesOrder}</strong>: {s.reason}
                        </div>
                      ))}
                    </div>
                  </div>
                )}
              </div>
            )}
          </>
        )}

        {activeTab === 'billing' && (
          <>
            {/* 3-Card Header mirroring the Add-In UI */}
            <div className="grid grid-cols-3 gap-1.5">
              <div className="rounded-lg border border-amber-200 bg-amber-50/70 p-1.5">
                <div className="text-[8.5px] font-extrabold text-amber-800 uppercase">Last Printed</div>
                <div className="font-mono-num font-extrabold text-[11px] text-slate-900 truncate">
                  {billStatus?.lastPrintedBillNo || 'None'}
                </div>
              </div>
              <div className="rounded-lg border border-emerald-200 bg-emerald-50/70 p-1.5">
                <div className="text-[8.5px] font-extrabold text-emerald-800 uppercase">Next Print</div>
                <div className="font-mono-num font-extrabold text-[11px] text-emerald-950 truncate">
                  {billStatus?.activeBillNo || billStatus?.nextBillNo || 'Ready'}
                </div>
              </div>
              <div className="rounded-lg border border-slate-200 bg-white p-1.5">
                <div className="text-[8.5px] font-extrabold text-slate-600 uppercase">Queue / Fail</div>
                <div className="font-mono-num font-extrabold text-[11px] text-slate-900">
                  {billStatus?.cursor || 0}/{billStatus?.totalBills || 0}
                  {' · '}
                  <span className={(billStatus?.failedCount || 0) > 0 ? 'text-rose-700' : 'text-emerald-700'}>
                    {billStatus?.failedCount || 0} Fail
                  </span>
                </div>
              </div>
            </div>

            {/* Active Pre-Verify Badge */}
            <div className="rounded-md border border-teal-200 bg-teal-50/60 px-2 py-1 text-[9.5px] font-semibold text-teal-900 flex items-center gap-1.5">
              <ShieldCheck className="w-3 h-3 text-teal-700 shrink-0" />
              <span>PDF Guard Active: %PDF- Verify + Bill Match + Blank Page Block</span>
            </div>

            {/* 4 Spooler Presets */}
            <div className="rounded-lg border border-slate-200 bg-white p-2 space-y-1.5">
              <div className="text-[9.5px] font-bold text-slate-500 uppercase">Spooler Speed Presets</div>
              <div className="grid grid-cols-4 gap-1">
                {(
                  [
                    { label: '⚡ 2.5s', sec: 2.5, copies: 1 },
                    { label: '✅ 4.5s', sec: 4.5, copies: 1 },
                    { label: '🛡 7.0s', sec: 7, copies: 1 },
                    { label: '📄 2× Copy', sec: 4.5, copies: 2 },
                  ] as const
                ).map((p) => {
                  const active =
                    Math.abs(billSec - p.sec) < 0.2 &&
                    billCopies === p.copies &&
                    billEngine === 'iframe' &&
                    billLoop === 'single';
                  return (
                    <button
                      key={p.label}
                      type="button"
                      onClick={() =>
                        sendBillCmd(
                          'REMOTE_BILL_SETTINGS',
                          {
                            settings: {
                              autoReturnSec: p.sec,
                              printEngine: 'iframe',
                              loopMode: 'single',
                              copies: p.copies,
                            },
                          },
                          `Preset applied: ${p.label}`
                        )
                      }
                      className={`py-1 px-1 rounded border text-[9.5px] font-extrabold ${
                        active
                          ? 'bg-teal-700 text-white border-teal-700'
                          : 'bg-slate-50 text-slate-800 border-slate-200 hover:bg-teal-50'
                      }`}
                    >
                      {p.label}
                    </button>
                  );
                })}
              </div>
            </div>

            {/* Primary Print Action Buttons */}
            <div className="grid grid-cols-2 gap-1.5">
              <button
                type="button"
                onClick={() => sendBillCmd('REMOTE_BILL_ACTION', { cmd: 'go_scan' }, 'Manage Billing par Go + Scan start hua!')}
                className="inline-flex items-center justify-center gap-1 py-2 px-2 rounded-lg border border-slate-300 bg-white hover:bg-slate-100 font-extrabold text-[10.5px] text-slate-900"
              >
                🔍 Go + Scan
              </button>
              {billRunning ? (
                <button
                  type="button"
                  onClick={onStopBillBot}
                  className="inline-flex items-center justify-center gap-1 py-2 px-2 rounded-lg bg-rose-600 hover:bg-rose-700 text-white font-extrabold text-[10.5px]"
                >
                  <Square className="w-3 h-3 fill-current" />
                  STOP Print Loop
                </button>
              ) : (
                <button
                  type="button"
                  onClick={() => sendBillCmd('REMOTE_BILL_ACTION', { cmd: 'auto_print' }, 'Bill Auto-Print loop start hua!')}
                  className="inline-flex items-center justify-center gap-1 py-2 px-2 rounded-lg bg-teal-700 hover:bg-teal-800 text-white font-extrabold text-[10.5px]"
                >
                  <Play className="w-3 h-3 fill-current" />
                  Auto-Print
                </button>
              )}
              <button
                type="button"
                onClick={() => sendBillCmd('REMOTE_BILL_ACTION', { cmd: 'retry_failed' }, 'Unprinted / Failed bills retry shuru!')}
                disabled={(billStatus?.failedCount || 0) === 0}
                className={`inline-flex items-center justify-center gap-1 py-1.5 px-2 rounded-lg font-extrabold text-[10px] ${
                  (billStatus?.failedCount || 0) > 0
                    ? 'bg-rose-700 hover:bg-rose-800 text-white'
                    : 'bg-slate-100 text-slate-400 border border-slate-200 cursor-not-allowed'
                }`}
              >
                <RotateCcw className="w-3 h-3" />
                Retry Unprinted ({billStatus?.failedCount || 0})
              </button>
              <button
                type="button"
                onClick={() => sendBillCmd('REMOTE_BILL_ACTION', { cmd: 'mark_next' }, 'Next bill step trigger kiya!')}
                className="inline-flex items-center justify-center gap-1 py-1.5 px-2 rounded-lg border border-slate-300 bg-white hover:bg-slate-100 font-bold text-[10px] text-slate-800"
              >
                <SkipForward className="w-3 h-3" />
                Mark Done / Next
              </button>
            </div>

            {/* Guard & Sync Toggles */}
            <div className="grid grid-cols-2 gap-1 text-[9.5px] font-bold">
              <button
                type="button"
                onClick={() => {
                  const next = !(billStatus?.pauseOnPrintError !== false);
                  sendBillCmd('REMOTE_BILL_SETTINGS', { settings: { pauseOnPrintError: next } }, `Seq Lock: ${next ? 'ON' : 'OFF'}`);
                }}
                className={`py-1 px-1.5 rounded border text-left ${
                  billStatus?.pauseOnPrintError !== false
                    ? 'bg-teal-100 text-teal-950 border-teal-300'
                    : 'bg-slate-50 text-slate-600 border-slate-200'
                }`}
              >
                🛡 Seq Lock: {billStatus?.pauseOnPrintError !== false ? 'ON' : 'OFF'}
              </button>
              <button
                type="button"
                onClick={() => {
                  const next = !(billStatus?.requireCreatedByFilter !== false);
                  sendBillCmd(
                    'REMOTE_BILL_SETTINGS',
                    { settings: { requireCreatedByFilter: next, lockedCreatedBy: '' } },
                    `CB Guard: ${next ? 'ON' : 'OFF'}`
                  );
                }}
                className={`py-1 px-1.5 rounded border text-left truncate ${
                  billStatus?.requireCreatedByFilter !== false
                    ? 'bg-blue-100 text-blue-950 border-blue-300'
                    : 'bg-slate-50 text-slate-600 border-slate-200'
                }`}
              >
                🔒 {billStatus?.lockedCreatedBy ? `CB: ${billStatus.lockedCreatedBy}` : `CB Guard: ${billStatus?.requireCreatedByFilter !== false ? 'ON' : 'OFF'}`}
              </button>
              <button
                type="button"
                onClick={() => {
                  const next = !(billStatus?.autoPrintOnGo === true);
                  sendBillCmd('REMOTE_BILL_SETTINGS', { settings: { autoPrintOnGo: next } }, `Auto-Go: ${next ? 'ON' : 'OFF'}`);
                }}
                className={`py-1 px-1.5 rounded border text-left ${
                  billStatus?.autoPrintOnGo === true
                    ? 'bg-emerald-100 text-emerald-950 border-emerald-300'
                    : 'bg-slate-50 text-slate-600 border-slate-200'
                }`}
              >
                ⚡ Auto-Go: {billStatus?.autoPrintOnGo === true ? 'ON' : 'OFF'}
              </button>
              <button
                type="button"
                onClick={() => sendBillCmd('REMOTE_BILL_ACTION', { cmd: 'sync_app' }, 'Printed Bills App me sync kiye!')}
                className="py-1 px-1.5 rounded border border-teal-300 bg-white hover:bg-teal-50 text-teal-900 text-left"
              >
                🔄 Sync Bills → App
              </button>
            </div>

            {billStatus?.statusMsg && (
              <div className="px-2 py-1 rounded bg-amber-50 border border-amber-200 text-amber-950 font-semibold text-[10px]">
                {billStatus.statusMsg}
              </div>
            )}

            {/* Failed Bills Recovery List */}
            {billStatus?.failedBills && billStatus.failedBills.length > 0 && (
              <div className="rounded-lg border border-rose-300 bg-rose-50/80 p-2 space-y-1">
                <div className="flex items-center justify-between">
                  <span className="font-extrabold text-[10px] text-rose-900">
                    Pending / Failed ({billStatus.failedBills.length})
                  </span>
                  <button
                    type="button"
                    onClick={() => sendBillCmd('REMOTE_BILL_ACTION', { cmd: 'clear_failed' }, 'Failed list cleared')}
                    className="text-[9.5px] font-bold text-rose-800 underline"
                  >
                    Clear
                  </button>
                </div>
                <div className="space-y-1 max-h-24 overflow-y-auto">
                  {billStatus.failedBills.map((f, idx) => (
                    <div
                      key={`${f.billNo}-${idx}`}
                      className="flex items-center justify-between gap-1 bg-white border border-rose-200 rounded px-1.5 py-0.5 text-[9.5px]"
                    >
                      <span className="font-mono-num text-rose-900 truncate" title={f.reason}>
                        <strong>{f.billNo}</strong> · {f.reason || 'Error'}
                      </span>
                      <button
                        type="button"
                        onClick={() =>
                          sendBillCmd(
                            'REMOTE_BILL_ACTION',
                            { cmd: 'mark_failed_printed', billNo: f.billNo },
                            `${f.billNo} Printed mark kiya`
                          )
                        }
                        className="shrink-0 px-1.5 py-0.5 rounded bg-emerald-700 hover:bg-emerald-800 text-white font-bold text-[8.5px]"
                      >
                        ✓ Printed
                      </button>
                    </div>
                  ))}
                </div>
              </div>
            )}

            {/* Recent Printed History */}
            {billStatus?.recentPrinted && billStatus.recentPrinted.length > 0 && (
              <div className="rounded-lg border border-slate-200 bg-white p-2 space-y-1">
                <div className="text-[9.5px] font-bold text-slate-500 uppercase">
                  Recent Printed ({billStatus.totalPrintedHistory || billStatus.recentPrinted.length})
                </div>
                <div className="space-y-1 max-h-20 overflow-y-auto">
                  {billStatus.recentPrinted.map((p, i) => (
                    <div
                      key={`${p.billNo}-${i}`}
                      className="flex items-center justify-between px-1.5 py-0.5 rounded bg-teal-50/70 border border-teal-200 font-mono-num text-[9.5px]"
                    >
                      <span className="font-bold text-teal-900">{p.billNo}</span>
                      <span className="text-slate-600 truncate max-w-[175px]">
                        {p.obdNo ? `OBD ${p.obdNo}` : p.partyName || p.at || 'Printed'}
                      </span>
                    </div>
                  ))}
                </div>
              </div>
            )}
          </>
        )}

        {activeTab === 'audit' && (
          <>
            {/* Shift-End 1-Page Reconciliation Header */}
            <div className="rounded-lg border border-emerald-200 bg-white p-2 space-y-1.5">
              <div className="flex items-center justify-between gap-2">
                <span className="font-extrabold text-[10.5px] text-slate-900">
                  Shift Reconciliation
                </span>
                <input
                  type="date"
                  value={selectedDateIso}
                  onChange={(e) => setSelectedDateIso(e.target.value)}
                  className="px-1.5 py-0.5 rounded border border-slate-300 text-[9.5px] font-mono-num"
                />
              </div>

              <div className="grid grid-cols-4 gap-1 text-center font-mono-num">
                <div className="rounded bg-slate-100 px-1 py-1">
                  <div className="text-[8.5px] text-slate-500 font-sans font-bold">Trucks</div>
                  <div className="font-extrabold text-slate-900">{shiftAuditRows.length}</div>
                </div>
                <div className="rounded bg-emerald-50 border border-emerald-200 px-1 py-1">
                  <div className="text-[8.5px] text-emerald-700 font-sans font-bold">Matched</div>
                  <div className="font-extrabold text-emerald-900">
                    {shiftAuditRows.filter((r) => r.isFullyMatched).length}
                  </div>
                </div>
                <div className="rounded bg-amber-50 border border-amber-200 px-1 py-1">
                  <div className="text-[8.5px] text-amber-800 font-sans font-bold">OBD Pend</div>
                  <div className="font-extrabold text-amber-900">
                    {shiftAuditRows.filter((r) => !r.obdDone).length}
                  </div>
                </div>
                <div className="rounded bg-rose-50 border border-rose-200 px-1 py-1">
                  <div className="text-[8.5px] text-rose-700 font-sans font-bold">Bill Pend</div>
                  <div className="font-extrabold text-rose-900">
                    {shiftAuditRows.filter((r) => r.obdDone && !r.billDone).length}
                  </div>
                </div>
              </div>

              <div className="flex items-center justify-between gap-1 pt-0.5">
                <button
                  type="button"
                  onClick={() => setAuditOnlyIssues((v) => !v)}
                  className={`px-2 py-0.5 rounded text-[9.5px] font-bold border ${
                    auditOnlyIssues
                      ? 'bg-rose-700 text-white border-rose-700'
                      : 'bg-slate-100 text-slate-700 border-slate-300'
                  }`}
                >
                  {auditOnlyIssues ? `Only Issues (${auditIssuesCount})` : `Show All (${shiftAuditRows.length})`}
                </button>
                <div className="flex items-center gap-1">
                  {onOpenBulkObdModal && (
                    <button
                      type="button"
                      onClick={onOpenBulkObdModal}
                      className="px-2 py-0.5 rounded border border-indigo-300 bg-indigo-50 hover:bg-indigo-100 text-indigo-900 font-bold text-[9.5px]"
                    >
                      Sync OBDs
                    </button>
                  )}
                  {onOpenVl06oReco && (
                    <button
                      type="button"
                      onClick={onOpenVl06oReco}
                      className="px-2 py-0.5 rounded border border-emerald-300 bg-emerald-50 hover:bg-emerald-100 text-emerald-900 font-bold text-[9.5px]"
                    >
                      VL06O Reco
                    </button>
                  )}
                </div>
              </div>
            </div>

            {/* Row-wise Truck Audit List */}
            <div className="space-y-1 max-h-60 overflow-y-auto">
              {visibleAuditRows.length === 0 ? (
                <div className="rounded-lg border border-slate-200 bg-white p-3 text-center text-[10px] text-slate-500">
                  {auditOnlyIssues
                    ? 'Sabhi trucks 100% Demand → OBD → Bill matched hain!'
                    : 'Selected date me koi archived truck nahi mila.'}
                </div>
              ) : (
                visibleAuditRows.map((row) => (
                  <div
                    key={row.demandId}
                    className={`rounded-lg border p-1.5 text-[9.5px] bg-white ${
                      row.isFullyMatched
                        ? 'border-emerald-200'
                        : !row.obdDone
                        ? 'border-amber-300 bg-amber-50/40'
                        : 'border-rose-300 bg-rose-50/40'
                    }`}
                  >
                    <div className="flex items-center justify-between gap-1 font-mono-num">
                      <span className="font-extrabold text-slate-900 truncate">
                        {row.vehicleNo} · {row.demandId}
                      </span>
                      <span
                        className={`px-1.5 py-0.5 rounded text-[8.5px] font-extrabold shrink-0 ${
                          row.isFullyMatched
                            ? 'bg-emerald-100 text-emerald-900'
                            : !row.obdDone
                            ? 'bg-amber-100 text-amber-950'
                            : 'bg-rose-100 text-rose-900'
                        }`}
                      >
                        {row.isFullyMatched ? 'OK ✓' : !row.obdDone ? 'OBD PEND' : 'BILL PEND'}
                      </span>
                    </div>
                    <div className="flex items-center justify-between gap-2 text-slate-600 font-mono-num mt-0.5">
                      <span>
                        Qty: <strong className="text-slate-900">{fmtQty(row.punched)}/{fmtQty(row.ordered)}</strong> CS
                      </span>
                      <span className="truncate max-w-[175px]">
                        OBD: {row.obdNos.size > 0 ? Array.from(row.obdNos).slice(0, 2).join(',') : '—'}
                        {' · '}
                        Bill: {row.billNos.size > 0 ? Array.from(row.billNos).slice(0, 2).join(',') : '—'}
                      </span>
                    </div>
                  </div>
                ))
              )}
            </div>
          </>
        )}

        {activeTab === 'sync_notes' && (
          <>
            {/* SAP Auto-Sync Bot v1.4 Card */}
            <div className="rounded-lg border border-sky-200 bg-white p-2.5 space-y-2">
              <div className="flex items-center justify-between gap-2">
                <div className="flex items-center gap-1.5">
                  <RefreshCw className={`w-3.5 h-3.5 text-sky-700 ${syncScanning ? 'animate-spin' : ''}`} />
                  <span className="font-extrabold text-[11px] text-slate-900">SAP Auto-Sync Bot v1.4</span>
                </div>
                <span
                  className={`px-1.5 py-0.5 rounded text-[9.5px] font-bold border ${
                    syncScanning
                      ? 'bg-sky-100 text-sky-900 border-sky-300'
                      : 'bg-slate-100 text-slate-700 border-slate-300'
                  }`}
                >
                  {syncScanning ? sapSyncStatus?.phase || 'SCANNING' : 'READY'}
                </span>
              </div>

              <div className="text-[10px] text-slate-600 space-y-0.5 font-mono-num">
                <div>
                  Schedule:{' '}
                  <strong className="text-slate-900">
                    {sapSyncStatus?.scheduleMinutes ? `Every ${sapSyncStatus.scheduleMinutes}m` : 'Manual'}
                  </strong>
                  {(sapSyncStatus?.lastRowCount || 0) > 0 && (
                    <>
                      {' · '}Last:{' '}
                      <strong className="text-sky-800">
                        {sapSyncStatus?.lastReportType === 'fg_stock' ? 'MB52' : 'VA05'} ({sapSyncStatus?.lastRowCount}r)
                      </strong>
                    </>
                  )}
                </div>
                {sapSyncStatus?.lastCycleMsg && (
                  <div className="text-[9.5px] text-slate-700 bg-sky-50 border border-sky-200 rounded px-1.5 py-1 font-sans">
                    {sapSyncStatus.lastCycleMsg}
                  </div>
                )}
              </div>

              <div className="grid grid-cols-2 gap-1.5">
                <button
                  type="button"
                  onClick={() => sendSyncCmd('REMOTE_RUN_SYNC_CYCLE', 'SAP Sync Cycle start trigger bheja!')}
                  className="inline-flex items-center justify-center gap-1 py-1.5 px-2 rounded bg-sky-700 hover:bg-sky-800 text-white font-extrabold text-[10px]"
                >
                  <FastForward className="w-3 h-3" />
                  Run Sync Now
                </button>
                <button
                  type="button"
                  onClick={() => onOpenSetupModal('sap_sync')}
                  className="inline-flex items-center justify-center gap-1 py-1.5 px-2 rounded border border-sky-300 bg-white hover:bg-sky-50 text-sky-900 font-bold text-[10px]"
                >
                  <Settings2 className="w-3 h-3" />
                  Sync Setup
                </button>
              </div>
            </div>

            {/* Delivery Note Print Bot v1.7 Card */}
            <div className="rounded-lg border border-orange-200 bg-white p-2.5 space-y-2">
              <div className="flex items-center justify-between gap-2">
                <div className="flex items-center gap-1.5">
                  <FileText className="w-3.5 h-3.5 text-orange-700" />
                  <span className="font-extrabold text-[11px] text-slate-900">Delivery Note Print Bot v1.7</span>
                </div>
                <span className="px-1.5 py-0.5 rounded bg-orange-100 text-orange-900 font-bold text-[9.5px]">
                  Fast Auto · 1.5s
                </span>
              </div>
              <p className="text-[10px] text-slate-600 leading-snug">
                SAP Manage Output Items tab par <strong className="text-slate-900">Alt+Shift+D</strong> dabayein ·{' '}
                <strong className="text-slate-900">Alt+P</strong> Print ·{' '}
                <strong className="text-slate-900">Alt+N</strong> Next ·{' '}
                <strong className="text-slate-900">Esc</strong> Stop.
              </p>
              <button
                type="button"
                onClick={() => onOpenSetupModal('delivery_print')}
                className="w-full inline-flex items-center justify-center gap-1 py-1.5 px-2 rounded bg-orange-700 hover:bg-orange-800 text-white font-extrabold text-[10px]"
              >
                <Settings2 className="w-3 h-3" />
                Open Delivery Note Setup / Download
              </button>
            </div>
          </>
        )}
      </div>
    </aside>
  );
};
