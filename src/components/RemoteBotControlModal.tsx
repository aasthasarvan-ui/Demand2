import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  ArrowLeft,
  Bot,
  CheckCircle2,
  ChevronDown,
  ChevronLeft,
  ChevronRight,
  ChevronUp,
  Cloud,
  ExternalLink,
  Laptop,
  Play,
  Radio,
  RefreshCw,
  RotateCcw,
  Send,
  SkipForward,
  Smartphone,
  Sparkles,
  Square,
  Truck,
  Wifi,
  WifiOff,
  X,
  Zap,
} from 'lucide-react';
import type {
  ArchiveRecord,
  CleanedOrderRow,
  CloudWorkspaceInfo,
  DemandLogisticsMeta,
  DemandMatrixData,
} from '../types/demand';
import type { Vl01nBotLiveStatus } from './LiveBotStatusStrip';
import type { BotRemoteAction, WorkspaceBotRelayState } from '../utils/botRemoteRelay';
import {
  buildForceObdBalanceGroups,
  buildUnifiedVl01nQueueState,
  DEFAULT_DC10_SEPARATE_OBD_SKUS,
  DemandBotSignalEntry,
  findSkuLedgerEntry,
  FioriVl01nSalesOrderJob,
  FioriVl01nTruckQueue,
  getLocalDateIso,
  getTodayDemandSummaries,
  SkuLedgerEntry,
  Vl01nQueueScope,
} from '../utils/fioriVl01nExtension';

interface RemoteBotControlModalProps {
  open: boolean;
  onClose: () => void;
  isMobileRuntime: boolean;
  isCloudConnected: boolean;
  cloudWorkspace: CloudWorkspaceInfo | null;
  onOpenCloudSetup: () => void;
  relayState: WorkspaceBotRelayState | null;
  relayError?: string | null;
  authEmail?: string | null;
  authEmailVerified?: boolean;
  onRefreshRelay?: () => Promise<void>;
  onPullCloudNow?: (opts?: { silent?: boolean }) => Promise<void>;
  syncBusy?: boolean;
  pcReceiverEnabled: boolean;
  onTogglePcReceiver: (next: boolean) => void;
  localVl01nStatus: Vl01nBotLiveStatus | null;
  currentMatrix: DemandMatrixData | null;
  archive: ArchiveRecord[];
  cleanedData: CleanedOrderRow[];
  materialSlocs: Record<string, string>;
  demandMeta?: Record<string, DemandLogisticsMeta>;
  skuLedger: Record<string, SkuLedgerEntry>;
  reObdDemands?: Record<string, DemandBotSignalEntry>;
  newOrderAlerts?: Record<string, DemandBotSignalEntry>;
  dc10SeparateSkus?: string[];
  initialFocusDemandId?: string | null;
  onSetOrderSkip?: (demandId: string, salesOrder: string, skip: boolean, reason?: string) => void;
  onResetDemandMemory?: (demandId: string) => void;
  onMarkTrucksDone?: (trucks: FioriVl01nTruckQueue[]) => void;
  onMarkOrderDone?: (truck: FioriVl01nTruckQueue, order: FioriVl01nSalesOrderJob) => void;
  onRequestExtSync?: () => void;
  sendingCmd: boolean;
  onSendRemoteCommand: (action: Exclude<BotRemoteAction, ''>, arg?: string) => Promise<void>;
  onLocalRunVl01n: (arg?: string) => void;
  onLocalStopVl01n: () => void;
  onLocalSyncQueue: (arg?: string) => void;
  onOpenFullVl01nModal: () => void;
}

const fmtAgo = (tsMs: number | undefined, nowMs: number): string => {
  if (!tsMs || tsMs <= 0) return 'Never';
  const diffSec = Math.max(0, Math.floor((nowMs - tsMs) / 1000));
  if (diffSec < 10) return 'Just now';
  if (diffSec < 60) return `${diffSec}s ago`;
  const mins = Math.floor(diffSec / 60);
  if (mins < 60) return `${mins}m ago`;
  return `${Math.floor(mins / 60)}h ago`;
};

const fmtBags = (val: number): string => {
  const n = Math.round((Number(val) || 0) * 100) / 100;
  return Number.isInteger(n) ? String(n) : n.toFixed(1);
};

export const buildTargetedBotArg = (
  demandId: string,
  salesOrder?: string,
  ignoreDoneSku = true
): string => {
  const cleanDid = String(demandId || '').trim();
  const cleanSo = String(salesOrder || '').trim();
  const igSuffix = ignoreDoneSku ? '' : '|IG:0';
  if (!cleanDid) return `today_and_pending${igSuffix}`.slice(0, 80);
  if (!cleanSo) return `DM:${cleanDid}${igSuffix}`.slice(0, 80);
  return `DM:${cleanDid}|SO:${cleanSo}${igSuffix}`.slice(0, 80);
};

export const buildScopeBotArg = (opts: {
  scope: Vl01nQueueScope;
  targetDateIso?: string;
  ignoreDoneSku?: boolean;
  selectedDemandIds?: string[];
}): string => {
  const ig = opts.ignoreDoneSku === false ? '0' : '1';
  if (Array.isArray(opts.selectedDemandIds) && opts.selectedDemandIds.length === 1) {
    return `DM:${opts.selectedDemandIds[0].trim()}${ig === '0' ? '|IG:0' : ''}`.slice(0, 80);
  }
  const dt = opts.scope === 'date' && opts.targetDateIso ? `|DT:${opts.targetDateIso}` : '';
  return `SC:${opts.scope}${dt}|IG:${ig}`.slice(0, 80);
};

export const RemoteBotControlModal: React.FC<RemoteBotControlModalProps> = ({
  open,
  onClose,
  isMobileRuntime,
  isCloudConnected,
  cloudWorkspace,
  onOpenCloudSetup,
  relayState,
  relayError,
  authEmail,
  authEmailVerified,
  onRefreshRelay,
  onPullCloudNow,
  syncBusy = false,
  pcReceiverEnabled,
  onTogglePcReceiver,
  localVl01nStatus,
  currentMatrix,
  archive,
  cleanedData,
  materialSlocs,
  demandMeta,
  skuLedger,
  reObdDemands = {},
  newOrderAlerts = {},
  dc10SeparateSkus = DEFAULT_DC10_SEPARATE_OBD_SKUS,
  initialFocusDemandId = null,
  onSetOrderSkip,
  onResetDemandMemory,
  onMarkTrucksDone,
  onMarkOrderDone,
  onRequestExtSync,
  sendingCmd,
  onSendRemoteCommand,
  onLocalRunVl01n,
  onLocalStopVl01n,
  onLocalSyncQueue,
  onOpenFullVl01nModal,
}) => {
  const [nowMs, setNowMs] = useState<number>(() => Date.now());
  const [showGuide, setShowGuide] = useState<boolean>(() => !isCloudConnected);
  const [showManualStepper, setShowManualStepper] = useState<boolean>(false);
  const [refreshingRelay, setRefreshingRelay] = useState(false);
  const [confirmMarkAllDone, setConfirmMarkAllDone] = useState(false);

  // Exact same Queue state controls as FioriVl01nBotModal (VL01N Bot)
  const [scope, setScope] = useState<Vl01nQueueScope>('today_and_pending');
  const [selectedDateIso, setSelectedDateIso] = useState<string>(() => getLocalDateIso());
  const [selectedDemandIds, setSelectedDemandIds] = useState<string[]>([]);
  const [ignoreDoneSku, setIgnoreDoneSku] = useState<boolean>(true);

  const todayIso = useMemo(
    () => getLocalDateIso(new Date(nowMs).toISOString()),
    [nowMs]
  );
  const yesterdayIso = useMemo(
    () => getLocalDateIso(new Date(nowMs - 24 * 60 * 60 * 1000).toISOString()),
    [nowMs]
  );

  const prevRelayProgressRef = useRef<{ obd: string; running: boolean; ack: number } | null>(null);
  const autoCloudPullTimerRef = useRef<number | null>(null);
  const onRefreshRelayRef = useRef(onRefreshRelay);
  const onPullCloudNowRef = useRef(onPullCloudNow);
  const onRequestExtSyncRef = useRef(onRequestExtSync);
  onRefreshRelayRef.current = onRefreshRelay;
  onPullCloudNowRef.current = onPullCloudNow;
  onRequestExtSyncRef.current = onRequestExtSync;

  useEffect(() => {
    if (!open) {
      prevRelayProgressRef.current = null;
      setConfirmMarkAllDone(false);
      return;
    }
    setNowMs(Date.now());
    if (!isMobileRuntime && onRequestExtSyncRef.current) {
      onRequestExtSyncRef.current();
    }
    if (isCloudConnected) {
      if (onRefreshRelayRef.current) void onRefreshRelayRef.current();
      if (onPullCloudNowRef.current) void onPullCloudNowRef.current({ silent: true });
    }
    const id = window.setInterval(() => setNowMs(Date.now()), 5000);
    return () => window.clearInterval(id);
  }, [open, isCloudConnected, isMobileRuntime]);

  // Auto-pull updated skuLedger/archive when PC bot finishes a run, saves a new OBD, or acks a command
  const relayLastObd = String(relayState?.lastObdNo || '').trim().toUpperCase();
  const relayRunning = Boolean(relayState?.botRunning);
  const relayAckSeq = Number(relayState?.ackCommandSeq || 0);
  useEffect(() => {
    if (!open || !isCloudConnected || !relayState) return;
    const prev = prevRelayProgressRef.current;
    prevRelayProgressRef.current = { obd: relayLastObd, running: relayRunning, ack: relayAckSeq };
    if (!prev) return;
    const obdChanged = Boolean(relayLastObd && relayLastObd !== prev.obd);
    const runFinished = prev.running && !relayRunning;
    const ackAdvanced = relayAckSeq > prev.ack;
    if (!obdChanged && !runFinished && !ackAdvanced) return;
    if (autoCloudPullTimerRef.current) window.clearTimeout(autoCloudPullTimerRef.current);
    autoCloudPullTimerRef.current = window.setTimeout(() => {
      autoCloudPullTimerRef.current = null;
      if (onPullCloudNowRef.current) void onPullCloudNowRef.current({ silent: true });
    }, 3200);
    return () => {
      if (autoCloudPullTimerRef.current) {
        window.clearTimeout(autoCloudPullTimerRef.current);
        autoCloudPullTimerRef.current = null;
      }
    };
  }, [open, isCloudConnected, relayState, relayLastObd, relayRunning, relayAckSeq]);

  // Honor initialFocusDemandId when opened from Demand View
  useEffect(() => {
    if (!open) return;
    if (initialFocusDemandId) {
      setSelectedDemandIds([initialFocusDemandId]);
    } else {
      setSelectedDemandIds([]);
    }
  }, [open, initialFocusDemandId]);

  const demandSummaries = useMemo(
    () => getTodayDemandSummaries(archive, currentMatrix, undefined, skuLedger, reObdDemands),
    [archive, currentMatrix, skuLedger, reObdDemands]
  );

  const visibleDemandSummaries = useMemo(() => {
    if (scope === 'date' && selectedDateIso) {
      return demandSummaries.filter((d) => d.dateIso === selectedDateIso);
    }
    if (scope === 'today') {
      return demandSummaries.filter((d) => d.isToday);
    }
    return demandSummaries;
  }, [demandSummaries, scope, selectedDateIso]);

  const extraSkippedOrders = useMemo(
    () =>
      !isMobileRuntime && localVl01nStatus?.skippedOrders
        ? localVl01nStatus.skippedOrders
        : [],
    [isMobileRuntime, localVl01nStatus?.skippedOrders]
  );

  // Use the EXACT same unified queue builder as VL01N Bot!
  const unifiedQueue = useMemo(
    () =>
      buildUnifiedVl01nQueueState({
        scope,
        targetDateIso: selectedDateIso,
        selectedDemandIds:
          (scope === 'today' || scope === 'date' || scope === 'today_and_pending') &&
          selectedDemandIds.length > 0
            ? selectedDemandIds
            : undefined,
        focusDemandId:
          currentMatrix && !currentMatrix.isMultiDemand ? currentMatrix.demandId : undefined,
        ignoreDoneSku,
        currentMatrix,
        archive,
        cleanedData,
        materialSlocs,
        demandMeta,
        skuLedger,
        extraSkippedOrders,
        dc10SeparateSkus,
      }),
    [
      scope,
      selectedDateIso,
      selectedDemandIds,
      ignoreDoneSku,
      currentMatrix,
      archive,
      cleanedData,
      materialSlocs,
      demandMeta,
      skuLedger,
      extraSkippedOrders,
      dc10SeparateSkus,
    ]
  );

  const {
    basePayload,
    ledgerFiltered,
    skippedInBase,
    skipFilteredPayload,
    effectivePayload,
    summary,
  } = unifiedQueue;

  const balanceGroups = useMemo(() => buildForceObdBalanceGroups(skuLedger), [skuLedger]);
  const totalBalanceBags = useMemo(
    () =>
      Math.round(
        balanceGroups.reduce((sum, g) => sum + (Number(g.totalRemainingBags) || 0), 0) * 100
      ) / 100,
    [balanceGroups]
  );

  if (!open) return null;

  const useLocalView =
    !isMobileRuntime && Boolean(localVl01nStatus?.sapTabOpen || localVl01nStatus?.running);
  const botRunning = useLocalView
    ? Boolean(localVl01nStatus?.running)
    : Boolean(relayState?.botRunning);
  const botPhase = (useLocalView ? localVl01nStatus?.phase : relayState?.botPhase) || 'IDLE';
  const sapTabOpen = useLocalView
    ? Boolean(localVl01nStatus?.sapTabOpen)
    : Boolean(relayState?.sapTabOpen);
  const activeVeh = (useLocalView ? localVl01nStatus?.vehicleNo : relayState?.vehicleNo) || '';
  const activeDid = (useLocalView ? localVl01nStatus?.demandId : relayState?.demandId) || '';
  const activeSo = (useLocalView ? localVl01nStatus?.salesOrder : relayState?.salesOrder) || '';
  const activeParty = (useLocalView ? localVl01nStatus?.partyName : relayState?.partyName) || '';
  const orderProgress = useLocalView
    ? localVl01nStatus?.truckOrders
      ? `${localVl01nStatus.orderIndex || 0}/${localVl01nStatus.truckOrders}`
      : ''
    : relayState?.orderProgress || '';
  const truckProgress = useLocalView
    ? localVl01nStatus?.totalTrucks
      ? `${localVl01nStatus.truckIndex || 0}/${localVl01nStatus.totalTrucks}`
      : ''
    : relayState?.truckProgress || '';
  const lastObdNo = (useLocalView ? localVl01nStatus?.lastObdNo : relayState?.lastObdNo) || '';
  const tallySummary = useLocalView
    ? localVl01nStatus?.tally && localVl01nStatus.tally.demandQty > 0
      ? `${localVl01nStatus.tally.punchedQty}/${localVl01nStatus.tally.demandQty} CS`
      : ''
    : relayState?.tallySummary || '';
  const statusMsg = (useLocalView ? localVl01nStatus?.statusMsg : relayState?.statusMsg) || '';

  const pcOnlineRecent = Boolean(
    relayState?.pcOnlineAtMs && nowMs - relayState.pcOnlineAtMs < 5 * 60 * 1000
  );
  const cmdPendingAck = Boolean(
    relayState &&
      relayState.commandSeq > 0 &&
      relayState.commandSeq > relayState.ackCommandSeq &&
      nowMs - relayState.commandAtMs < 120_000
  );

  const triggerAction = (action: Exclude<BotRemoteAction, ''>, arg?: string) => {
    if (isCloudConnected) {
      void onSendRemoteCommand(action, arg);
      return;
    }
    if (!isMobileRuntime) {
      if (action === 'RUN_AUTO') onLocalRunVl01n(arg);
      else if (action === 'STOP_AUTO') onLocalStopVl01n();
      else if (action === 'SYNC_QUEUE') onLocalSyncQueue(arg);
    }
  };

  const toggleDemandSelection = (demandId: string) => {
    const clean = demandId.trim();
    setSelectedDemandIds((prev) =>
      prev.some((id) => id.trim().toUpperCase() === clean.toUpperCase())
        ? prev.filter((id) => id.trim().toUpperCase() !== clean.toUpperCase())
        : [...prev, clean]
    );
  };

  const activeScopeArg = buildScopeBotArg({
    scope,
    targetDateIso: selectedDateIso,
    ignoreDoneSku,
    selectedDemandIds,
  });

  return (
    <div
      className="no-print fixed inset-0 z-50 bg-slate-950/60 backdrop-blur-[1px] flex items-end sm:items-center justify-center p-0 sm:p-4"
      role="dialog"
      aria-modal="true"
      aria-label="Remote PC SAP Bot Controller"
      onClick={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
    >
      <div className="bg-white border border-slate-200 w-full sm:max-w-2xl rounded-t-2xl sm:rounded-xl shadow-2xl flex flex-col max-h-[94dvh] overflow-hidden text-slate-900">
        {/* Top Bar */}
        <div className="px-4 py-3 bg-slate-900 text-white flex items-center justify-between gap-2 shrink-0">
          <div className="flex items-center gap-2.5 min-w-0">
            <button
              type="button"
              onClick={onClose}
              aria-label="Back"
              className="min-h-[40px] min-w-[40px] inline-flex items-center justify-center rounded-lg bg-white/10 hover:bg-white/20 text-white shrink-0"
            >
              <ArrowLeft className="w-4 h-4" />
            </button>
            <div className="min-w-0">
              <div className="font-bold text-sm truncate flex items-center gap-1.5">
                <Bot className="w-4 h-4 text-emerald-400 shrink-0" />
                <span>SAP VL01N Bot &amp; Phone Remote</span>
                <span className="px-1.5 py-0.5 rounded bg-emerald-500/20 border border-emerald-400/40 text-emerald-300 text-[10px] font-mono-num font-bold shrink-0">
                  v8.17
                </span>
              </div>
              <div className="text-[11px] text-slate-300 truncate">
                VL01N Bot aur Mobile/APK me 100% Same Queue, Filter &amp; Trigger
              </div>
            </div>
          </div>
          <div className="flex items-center gap-1.5 shrink-0">
            {!isMobileRuntime && (
              <button
                type="button"
                onClick={() => {
                  onClose();
                  onOpenFullVl01nModal();
                }}
                className="min-h-[36px] px-2.5 rounded-lg bg-indigo-500/25 hover:bg-indigo-500/40 border border-indigo-400/40 text-[11px] font-bold text-indigo-100 whitespace-nowrap"
              >
                Bot v8.17 Setup
              </button>
            )}
            <button
              type="button"
              onClick={onClose}
              aria-label="Close Remote Bot panel"
              className="min-h-[40px] min-w-[40px] inline-flex items-center justify-center rounded-lg bg-white/10 hover:bg-rose-600 text-white shrink-0"
            >
              <X className="w-4 h-4" />
            </button>
          </div>
        </div>

        {/* Scrollable Body */}
        <div className="flex-1 overflow-y-auto p-3.5 sm:p-4 space-y-3 bg-slate-50">
          {/* 1. Cloud & PC Connection Strip */}
          <div className="rounded-xl border border-slate-200 bg-white p-3 space-y-2">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="flex items-center gap-2 min-w-0">
                <Cloud
                  className={`w-4 h-4 shrink-0 ${
                    isCloudConnected ? 'text-emerald-600' : 'text-amber-600'
                  }`}
                />
                <div className="min-w-0">
                  <div className="text-xs font-bold text-slate-900 truncate">
                    {isCloudConnected && cloudWorkspace
                      ? `${cloudWorkspace.name} · Code ${cloudWorkspace.joinCode}`
                      : 'Cloud Workspace Connected Nahi Hai'}
                  </div>
                  <div className="text-[11px] text-slate-500">
                    {isCloudConnected
                      ? pcOnlineRecent
                        ? `${relayState?.pcDeviceLabel || 'Office PC'} active · ${fmtAgo(
                            relayState?.pcOnlineAtMs,
                            nowMs
                          )}`
                        : relayState?.pcOnlineAtMs
                        ? `Last PC ping ${fmtAgo(relayState.pcOnlineAtMs, nowMs)}`
                        : 'PC par same account + workspace login rakh kar Ping karein'
                      : 'Mobile se PC bot chalane ke liye Cloud Login + same Join Code connect karein'}
                  </div>
                </div>
              </div>

              <div className="flex items-center gap-1.5 shrink-0">
                {isCloudConnected && (onPullCloudNow || onRefreshRelay) && (
                  <button
                    type="button"
                    disabled={refreshingRelay || syncBusy || sendingCmd}
                    onClick={() => {
                      setRefreshingRelay(true);
                      if (!isMobileRuntime && onRequestExtSyncRef.current) {
                        onRequestExtSyncRef.current();
                      }
                      const jobs: Promise<unknown>[] = [];
                      if (onRefreshRelay) jobs.push(onRefreshRelay());
                      if (onPullCloudNow) jobs.push(onPullCloudNow());
                      void Promise.allSettled(jobs).finally(() => setRefreshingRelay(false));
                    }}
                    title="Cloud se latest Demands, OBD Ledger aur PC status pull karein"
                    className="min-h-[38px] inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg border border-slate-300 bg-white hover:bg-slate-100 text-xs font-semibold text-slate-700 disabled:opacity-50"
                  >
                    <RefreshCw
                      className={`w-3.5 h-3.5 ${
                        refreshingRelay || syncBusy ? 'animate-spin' : ''
                      }`}
                    />
                    <span className="hidden sm:inline">Sync</span>
                  </button>
                )}
                {isCloudConnected ? (
                  <button
                    type="button"
                    disabled={sendingCmd}
                    onClick={() => void onSendRemoteCommand('PING_PC')}
                    className="min-h-[38px] inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-slate-300 bg-white hover:bg-slate-100 text-xs font-semibold text-slate-800 shrink-0 disabled:opacity-50"
                  >
                    {pcOnlineRecent ? (
                      <Wifi className="w-3.5 h-3.5 text-emerald-600" />
                    ) : (
                      <WifiOff className="w-3.5 h-3.5 text-amber-600" />
                    )}
                    <span>{sendingCmd ? 'Pinging...' : 'Ping PC'}</span>
                  </button>
                ) : (
                  <button
                    type="button"
                    onClick={() => {
                      onClose();
                      onOpenCloudSetup();
                    }}
                    className="min-h-[40px] inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-indigo-700 hover:bg-indigo-800 text-white text-xs font-bold shrink-0"
                  >
                    <Cloud className="w-3.5 h-3.5" />
                    <span>Connect Cloud</span>
                  </button>
                )}
              </div>
            </div>

            {(relayError ||
              (!isCloudConnected && authEmail) ||
              (isCloudConnected && !pcOnlineRecent)) && (
              <div
                className={`rounded-lg px-2.5 py-1.5 text-[11px] border ${
                  relayError
                    ? 'bg-rose-50 border-rose-200 text-rose-800'
                    : 'bg-amber-50 border-amber-200 text-amber-950'
                }`}
              >
                {relayError ? (
                  <span>
                    <strong>Cloud Relay Notice:</strong> {relayError}
                  </span>
                ) : !isCloudConnected && authEmail ? (
                  <span>
                    Signed in as <strong>{authEmail}</strong>
                    {authEmailVerified === false
                      ? ' — Email verification pending hai! Inbox me verification link click karein.'
                      : ' — Workspace connect/join karne ke liye upar Connect Cloud dabayein.'}
                  </span>
                ) : (
                  <span>
                    <strong>Check:</strong> Office PC par{' '}
                    <strong>{authEmail || 'same account'}</strong> aur Join Code{' '}
                    <strong>{cloudWorkspace?.joinCode || '-'}</strong> open ho aur{' '}
                    <strong>PC Receiver ON</strong> ho, phir <strong>Ping PC</strong> dabayein.
                  </span>
                )}
              </div>
            )}

            {!isMobileRuntime && isCloudConnected && (
              <div className="pt-2 border-t border-slate-100 flex items-center justify-between gap-2">
                <div className="text-[11px] text-slate-700 flex items-center gap-1.5">
                  <Laptop className="w-3.5 h-3.5 text-indigo-700 shrink-0" />
                  <span>Is PC par Mobile Commands listen karein:</span>
                </div>
                <button
                  type="button"
                  onClick={() => onTogglePcReceiver(!pcReceiverEnabled)}
                  className={`min-h-[36px] px-3 py-1 rounded-lg text-xs font-bold border transition-colors ${
                    pcReceiverEnabled
                      ? 'bg-emerald-700 text-white border-emerald-700'
                      : 'bg-slate-100 text-slate-700 border-slate-300'
                  }`}
                >
                  {pcReceiverEnabled ? 'PC Receiver ON' : 'PC Receiver OFF'}
                </button>
              </div>
            )}
          </div>

          {/* 2. Live PC Running Status Banner */}
          <div className="rounded-xl border border-slate-200 bg-white p-3 space-y-2">
            <div className="flex items-center justify-between gap-2">
              <div className="min-w-0">
                <div className="text-[11px] font-semibold text-slate-500">
                  {botRunning ? 'Abhi PC SAP par chal raha hai' : 'Live PC SAP Status'}
                </div>
                <div className="text-sm font-extrabold font-mono-num text-slate-900 truncate">
                  {activeVeh || 'Ready / Idle'}{' '}
                  {activeDid ? <span className="text-indigo-700">· {activeDid}</span> : null}
                </div>
                <div className="text-xs text-slate-600 font-mono-num truncate">
                  SO: <strong className="text-slate-900">{activeSo || '-'}</strong>
                  {activeParty ? ` · ${activeParty}` : ''}
                  {orderProgress || truckProgress ? ` · ${orderProgress || truckProgress}` : ''}
                  {lastObdNo ? ` · Last OBD ${lastObdNo}` : ''}
                </div>
              </div>
              <div className="text-right shrink-0">
                <div
                  className={`text-xs font-bold font-mono-num ${
                    botPhase === 'PAUSED_PGI'
                      ? 'text-amber-700'
                      : botRunning
                      ? 'text-emerald-700'
                      : 'text-slate-600'
                  }`}
                >
                  {botPhase}
                </div>
                <div className="text-[11px] font-mono-num text-slate-500">
                  {sapTabOpen ? 'SAP Tab Linked' : 'SAP Tab Wait'}
                </div>
              </div>
            </div>

            {(tallySummary || statusMsg || relayState?.ackNote) && (
              <div className="text-[11px] space-y-1 pt-1.5 border-t border-slate-100">
                {tallySummary && (
                  <div className="font-mono-num font-bold text-indigo-900">
                    Tally: {tallySummary}
                  </div>
                )}
                {statusMsg && <div className="text-slate-700">{statusMsg}</div>}
                {relayState && relayState.commandSeq > 0 && (
                  <div
                    className={`flex items-center gap-1.5 font-semibold ${
                      cmdPendingAck ? 'text-amber-700' : 'text-emerald-700'
                    }`}
                  >
                    {cmdPendingAck ? (
                      <>
                        <Radio className="w-3.5 h-3.5 shrink-0" />
                        <span>
                          Command bheja ({relayState.commandAction}) — PC response ka wait...
                        </span>
                      </>
                    ) : (
                      <>
                        <CheckCircle2 className="w-3.5 h-3.5 shrink-0" />
                        <span>{relayState.ackNote || `Last: ${relayState.commandAction} OK`}</span>
                      </>
                    )}
                  </div>
                )}
              </div>
            )}
          </div>

          {/* 3. Exact Same VL01N Bot Queue Controls (Scope, Ignore Done, Demand Filter, Summary) */}
          <div className="rounded-xl border border-blue-200 bg-blue-50/40 p-3 space-y-2.5">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="text-xs font-bold text-blue-950 flex items-center gap-1.5">
                <Truck className="w-4 h-4 text-blue-700 shrink-0" />
                <span>VL01N Queue Filter (PC Bot jaisa exact)</span>
              </div>
              <div className="inline-flex rounded-lg border border-blue-300 bg-white overflow-hidden">
                {(
                  [
                    ['current', 'Active'],
                    ['today_and_pending', 'Today+Pending'],
                    ['today', 'Today'],
                    ['date', 'Date'],
                    ['pending_all', 'All Pending'],
                  ] as const
                ).map(([sKey, lbl]) => {
                  const isDis = sKey === 'current' && (!currentMatrix || currentMatrix.isMultiDemand);
                  return (
                    <button
                      key={sKey}
                      type="button"
                      disabled={isDis}
                      onClick={() => {
                        setScope(sKey);
                        setSelectedDemandIds([]);
                      }}
                      className={`min-h-[34px] px-2 text-[10.5px] font-bold transition-colors disabled:opacity-40 ${
                        scope === sKey
                          ? 'bg-blue-700 text-white'
                          : 'text-slate-700 hover:bg-slate-50'
                      }`}
                    >
                      {lbl}
                    </button>
                  );
                })}
              </div>
            </div>

            {/* Date Picker + Ignore Done & Balance Only Toggle */}
            <div className="flex flex-wrap items-center justify-between gap-2 px-2.5 py-2 bg-white border border-blue-200 rounded-lg">
              <label className="inline-flex items-center gap-2 text-xs font-bold text-slate-800 cursor-pointer select-none min-h-[32px]">
                <input
                  type="checkbox"
                  checked={ignoreDoneSku}
                  onChange={(e) => setIgnoreDoneSku(e.target.checked)}
                  className="w-4 h-4 rounded border-slate-400 text-blue-700 focus:ring-blue-600"
                />
                <span>Ignore Done &amp; Load Balance Only</span>
              </label>

              {scope === 'date' && (
                <label className="inline-flex items-center gap-1.5 text-xs font-bold text-slate-800">
                  <span>Date:</span>
                  <input
                    type="date"
                    value={selectedDateIso}
                    onChange={(e) => {
                      setSelectedDateIso(e.target.value || getLocalDateIso());
                      setSelectedDemandIds([]);
                    }}
                    className="px-2 py-1 text-xs font-mono-num font-bold border border-blue-300 rounded bg-blue-50/40 text-slate-900"
                  />
                </label>
              )}
            </div>

            {(ledgerFiltered.stats.doneLines > 0 || ledgerFiltered.stats.partialBalanceLines > 0) && (
              <div className="text-[11px] font-semibold text-emerald-900 bg-emerald-50 border border-emerald-300 rounded-lg px-2.5 py-1.5 flex flex-wrap items-center gap-x-2">
                <span>{ledgerFiltered.stats.doneLines} done ignored</span>
                <span>·</span>
                <span>{ledgerFiltered.stats.partialBalanceLines} partial balance</span>
                <span>·</span>
                <span>{ledgerFiltered.stats.remainingBags} baaki bags</span>
              </div>
            )}

            {/* 4-Tile Queue Summary — 100% same metrics as VL01N Bot */}
            <div className="grid grid-cols-4 gap-1.5 text-center font-mono-num">
              <div className="bg-white border border-blue-100 rounded-lg py-1.5">
                <div className="text-sm font-extrabold text-slate-900">{summary.truckCount}</div>
                <div className="text-[10px] text-slate-500 font-sans font-semibold">Trucks</div>
              </div>
              <div className="bg-white border border-blue-100 rounded-lg py-1.5">
                <div className="text-sm font-extrabold text-blue-800">{summary.totalOrders}</div>
                <div className="text-[10px] text-slate-500 font-sans font-semibold">OBD Jobs</div>
              </div>
              <div className="bg-white border border-blue-100 rounded-lg py-1.5">
                <div className="text-sm font-extrabold text-amber-700">{summary.partialOrders}</div>
                <div className="text-[10px] text-slate-500 font-sans font-semibold">Partial</div>
              </div>
              <div className="bg-white border border-blue-100 rounded-lg py-1.5">
                <div className="text-sm font-extrabold text-emerald-700">
                  {fmtBags(summary.totalBags)}
                </div>
                <div className="text-[10px] text-slate-500 font-sans font-semibold">Bags</div>
              </div>
            </div>

            {/* Demand-wise Selector Chips */}
            {(scope === 'today' || scope === 'date' || scope === 'today_and_pending') &&
              visibleDemandSummaries.length > 0 && (
                <div className="space-y-1.5 pt-1">
                  <div className="flex items-center justify-between gap-2">
                    <span className="text-[11px] font-bold text-blue-950">
                      Demand-wise Filter (
                      {selectedDemandIds.length === 0
                        ? `${visibleDemandSummaries.length} Gaadi`
                        : `${selectedDemandIds.length} Selected`}
                      )
                    </span>
                    {selectedDemandIds.length > 0 && (
                      <button
                        type="button"
                        onClick={() => setSelectedDemandIds([])}
                        className="text-[11px] font-bold text-blue-800 hover:underline"
                      >
                        Show All Demands
                      </button>
                    )}
                  </div>
                  <div className="flex flex-wrap gap-1.5 max-h-28 overflow-y-auto">
                    {visibleDemandSummaries.map((d) => {
                      const isSel = selectedDemandIds.some(
                        (id) => id.trim().toUpperCase() === d.demandId.trim().toUpperCase()
                      );
                      const dUp = d.demandId.trim().toUpperCase();
                      const isReObdActive = Boolean(reObdDemands[dUp]);
                      const hasNewOrder = Boolean(newOrderAlerts[dUp]);
                      return (
                        <button
                          key={d.demandId}
                          type="button"
                          onClick={() => toggleDemandSelection(d.demandId)}
                          className={`min-h-[32px] inline-flex items-center gap-1.5 px-2 py-1 rounded-md border text-[10.5px] font-semibold transition-colors ${
                            isSel
                              ? 'bg-blue-700 text-white border-blue-800'
                              : isReObdActive
                              ? 'bg-amber-50 text-amber-950 border-amber-400'
                              : hasNewOrder
                              ? 'bg-sky-50 text-sky-950 border-sky-400'
                              : d.isToday
                              ? 'bg-white text-slate-800 border-blue-300'
                              : d.obdState !== 'PUNCHED'
                              ? 'bg-amber-50 text-slate-800 border-amber-300'
                              : 'bg-slate-50 text-slate-600 border-slate-200'
                          }`}
                        >
                          <span className="font-mono-num font-bold">{d.demandId}</span>
                          <span>{d.vehicleNo || 'NO-VEH'}</span>
                          <span
                            className={`px-1 rounded text-[9px] font-bold ${
                              isSel
                                ? 'bg-white/20 text-white'
                                : d.obdState === 'PUNCHED'
                                ? 'bg-emerald-100 text-emerald-800'
                                : d.obdState === 'PARTIAL'
                                ? 'bg-amber-100 text-amber-800'
                                : 'bg-slate-200 text-slate-700'
                            }`}
                          >
                            {d.obdState === 'PUNCHED' ? '✓ ' : ''}
                            {d.isToday ? 'TODAY · ' : ''}
                            {d.obdState === 'PUNCHED' ? 'DONE' : d.obdState}
                          </span>
                          <span className="font-mono-num opacity-80">{fmtBags(d.totalQty)}</span>
                        </button>
                      );
                    })}
                  </div>
                </div>
              )}
          </div>

          {/* 4. Force-OBD (ATP) Balance List (Same as VL01N Bot when partial balance exists) */}
          {balanceGroups.length > 0 && (
            <div className="border border-amber-300 bg-amber-50/70 rounded-xl overflow-hidden">
              <div className="px-3 py-2 bg-amber-100/90 border-b border-amber-300 flex flex-wrap items-center justify-between gap-2">
                <div className="font-bold text-amber-950 flex items-center gap-1.5 text-xs">
                  <Zap className="w-3.5 h-3.5 text-amber-700" />
                  <span>
                    ATP Balance List · {balanceGroups.length} Gaadi ·{' '}
                    <span className="font-mono-num">{fmtBags(totalBalanceBags)}</span> Baaki
                  </span>
                </div>
              </div>
              <div className="max-h-40 overflow-y-auto divide-y divide-amber-200 bg-white/80">
                {balanceGroups.map((g) => (
                  <div
                    key={`bal_${g.demandId}`}
                    className="px-3 py-2 flex flex-wrap items-center justify-between gap-2 text-[11px]"
                  >
                    <div className="min-w-0">
                      <div className="font-mono-num font-bold text-slate-900">
                        {g.vehicleNo || 'NO-VEH'} · {g.demandId} ·{' '}
                        <span className="text-amber-800">{fmtBags(g.totalRemainingBags)} Bal</span>
                      </div>
                      <div className="text-[10.5px] text-slate-600 truncate">
                        {g.orders.map((bo) => `SO ${bo.salesOrder} (${fmtBags(bo.remainingBags)})`).join(' · ')}
                      </div>
                    </div>
                    <button
                      type="button"
                      disabled={sendingCmd || (!isCloudConnected && isMobileRuntime)}
                      onClick={() =>
                        triggerAction('RUN_AUTO', buildTargetedBotArg(g.demandId, undefined, true))
                      }
                      className="min-h-[34px] inline-flex items-center gap-1 px-2.5 py-1 rounded-lg bg-amber-600 hover:bg-amber-700 text-white text-[11px] font-bold disabled:opacity-45 shrink-0"
                    >
                      <Play className="w-3 h-3 fill-current" />
                      <span>Run Balance</span>
                    </button>
                  </div>
                ))}
              </div>
            </div>
          )}

          {/* 5. Exact Live Queue Preview (Identical to VL01N Bot's Queue Preview!) */}
          <div className="rounded-xl border border-slate-200 bg-white overflow-hidden">
            <div className="px-3.5 py-2.5 bg-slate-100 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2">
              <div className="font-bold text-xs text-slate-900 flex items-center gap-1.5">
                <Truck className="w-4 h-4 text-slate-700 shrink-0" />
                <span>
                  Queue Preview ({summary.totalLines} SKU lines · {summary.totalOrders} OBD jobs)
                </span>
              </div>
              <div className="flex flex-wrap items-center gap-1.5">
                {onMarkTrucksDone && skipFilteredPayload.trucks.length > 0 && (
                  confirmMarkAllDone ? (
                    <div className="inline-flex items-center gap-1">
                      <button
                        type="button"
                        onClick={() => {
                          onMarkTrucksDone(skipFilteredPayload.trucks);
                          setConfirmMarkAllDone(false);
                        }}
                        className="inline-flex items-center gap-1 px-2 py-1 rounded-md text-[10.5px] font-bold bg-emerald-700 hover:bg-emerald-800 text-white"
                      >
                        <CheckCircle2 className="w-3 h-3" />
                        <span>Confirm {skipFilteredPayload.trucks.length} Done</span>
                      </button>
                      <button
                        type="button"
                        onClick={() => setConfirmMarkAllDone(false)}
                        className="px-2 py-1 rounded-md text-[10.5px] font-bold bg-white border border-slate-300 text-slate-700 hover:bg-slate-50"
                      >
                        Cancel
                      </button>
                    </div>
                  ) : (
                    <button
                      type="button"
                      onClick={() => setConfirmMarkAllDone(true)}
                      className="inline-flex items-center gap-1 px-2 py-1 rounded-md text-[10.5px] font-bold bg-emerald-50 hover:bg-emerald-100 text-emerald-800 border border-emerald-300"
                      title="In sabhi gaadiyon ka OBD agar SAP me ban chuka hai to ek saath DONE mark karein"
                    >
                      <CheckCircle2 className="w-3 h-3" />
                      <span>Mark All Done ({skipFilteredPayload.trucks.length})</span>
                    </button>
                  )
                )}
                {summary.partialOrders > 0 && (
                  <span className="inline-flex items-center gap-1 text-[10.5px] font-semibold text-amber-800 bg-amber-100 border border-amber-300 px-2 py-0.5 rounded">
                    <AlertTriangle className="w-3 h-3" />
                    {summary.partialOrders} Partial / Split
                  </span>
                )}
              </div>
            </div>

            <div className="max-h-[340px] overflow-y-auto divide-y divide-slate-200">
              {skipFilteredPayload.trucks.length === 0 ? (
                <div className="p-6 text-center text-xs text-slate-500">
                  {basePayload.trucks.length > 0 && ignoreDoneSku
                    ? skippedInBase.length > 0
                      ? 'Is queue ke remaining orders abhi Skipped marked hain — neeche se Unskip ya Retry SO kar sakte hain.'
                      : 'Is selection ke sabhi SKU ka OBD complete ho chuka hai (Ignore Done ON hai).'
                    : 'Is scope me koi un-punched pending truck demand nahi hai.'}
                </div>
              ) : (
                skipFilteredPayload.trucks.map((t) => {
                  const effTruck = effectivePayload.trucks.find((x) => x.demandId === t.demandId);
                  const tUp = t.demandId.trim().toUpperCase();
                  const reSig = reObdDemands[tUp];
                  const newSig = newOrderAlerts[tUp];
                  const isTodayTruck = t.dateIso === todayIso;
                  const isYesterdayTruck = t.dateIso === yesterdayIso;
                  const dateLabel = isTodayTruck
                    ? 'Aaj (Today)'
                    : isYesterdayTruck
                    ? 'Kal (Pending)'
                    : t.dateIso || '-';
                  const displayOrders = effTruck ? effTruck.orders : t.orders;
                  const pendingNonSkippedSos = Array.from(
                    new Set(displayOrders.filter((o) => !o.orderPunched).map((o) => o.salesOrder))
                  );

                  return (
                    <div key={t.demandId} className="p-3 space-y-2">
                      {/* Truck Header */}
                      <div className="flex flex-wrap items-center justify-between gap-2">
                        <div className="min-w-0">
                          <div className="flex flex-wrap items-center gap-1.5 text-xs font-extrabold font-mono-num text-slate-900">
                            <span>{t.vehicleNo || 'NO-VEHICLE'}</span>
                            <span className="text-slate-400">·</span>
                            <span>{t.colorCode || '—'}</span>
                            <span className="text-slate-400">·</span>
                            <span className="text-indigo-700 font-bold">{t.demandId}</span>
                            {reSig && (
                              <span className="inline-flex items-center gap-1 px-1.5 py-0.5 rounded text-[10px] font-bold bg-amber-100 text-amber-950 border border-amber-400">
                                <RotateCcw className="w-2.5 h-2.5" />
                                Re-OBD Active
                              </span>
                            )}
                            {newSig && (
                              <span className="inline-flex items-center gap-1 px-1.5 py-0.5 rounded text-[10px] font-bold bg-sky-100 text-sky-950 border border-sky-400">
                                <Sparkles className="w-2.5 h-2.5" />
                                New Party
                              </span>
                            )}
                          </div>
                          <div className="text-[11px] font-mono-num text-slate-600 mt-0.5">
                            {dateLabel} · {displayOrders.length} OBD job(s) ·{' '}
                            {fmtBags(displayOrders.reduce((s, o) => s + (o.totalQty || 0), 0))} Bags
                          </div>
                        </div>

                        <div className="flex flex-wrap items-center gap-1.5 shrink-0">
                          {onMarkTrucksDone && (
                            <button
                              type="button"
                              onClick={() => onMarkTrucksDone([t])}
                              title="OBD ban chuka hai — is gaadi ko DONE mark karke Cloud/Mobile/Bot me sync karein"
                              className="min-h-[36px] inline-flex items-center gap-1 px-2 py-1 rounded-lg border border-emerald-300 bg-emerald-50 hover:bg-emerald-100 text-emerald-800 text-[11px] font-bold"
                            >
                              <CheckCircle2 className="w-3 h-3" />
                              <span>Done</span>
                            </button>
                          )}
                          {onSetOrderSkip && pendingNonSkippedSos.length > 0 && (
                            <button
                              type="button"
                              onClick={() => {
                                for (const so of pendingNonSkippedSos) {
                                  onSetOrderSkip(t.demandId, so, true, 'Skipped by User');
                                }
                              }}
                              className="min-h-[36px] inline-flex items-center gap-1 px-2 py-1 rounded-lg border border-rose-300 bg-rose-50 hover:bg-rose-100 text-rose-800 text-[11px] font-bold"
                            >
                              <SkipForward className="w-3 h-3" />
                              <span>Skip Gaadi</span>
                            </button>
                          )}
                          {onResetDemandMemory && !isMobileRuntime && (
                            <button
                              type="button"
                              onClick={() => onResetDemandMemory(t.demandId)}
                              className="min-h-[36px] inline-flex items-center gap-1 px-2 py-1 rounded-lg border border-amber-300 bg-amber-100 hover:bg-amber-200 text-amber-900 text-[11px] font-bold"
                            >
                              <RotateCcw className="w-3 h-3" />
                              <span>Re-OBD</span>
                            </button>
                          )}
                          <button
                            type="button"
                            disabled={sendingCmd || (!isCloudConnected && isMobileRuntime)}
                            onClick={() =>
                              triggerAction(
                                'RUN_AUTO',
                                buildTargetedBotArg(t.demandId, undefined, ignoreDoneSku)
                              )
                            }
                            className="min-h-[36px] inline-flex items-center gap-1 px-2.5 py-1 rounded-lg bg-emerald-700 hover:bg-emerald-800 text-white text-[11px] font-bold disabled:opacity-45"
                          >
                            <Play className="w-3 h-3 fill-current" />
                            <span>Run Gaadi</span>
                          </button>
                        </div>
                      </div>

                      {/* Exact OBD Jobs + SKU Lines */}
                      <div className="grid grid-cols-1 gap-1.5">
                        {displayOrders.map((o, ordIdx) => {
                          const isDc10 = o.distChl === '10';
                          const isDc03 = o.distChl === '03';
                          const isDoneOrder = Boolean(o.orderPunched);
                          return (
                            <div
                              key={`${t.demandId}_${o.jobId}_${ordIdx}`}
                              className={`px-2.5 py-2 rounded-lg border text-[11px] space-y-1.5 ${
                                isDoneOrder
                                  ? 'bg-emerald-50/40 border-emerald-200 opacity-85'
                                  : o.isPartialOrder
                                  ? 'bg-amber-50/60 border-amber-300'
                                  : 'bg-emerald-50/60 border-emerald-200'
                              }`}
                            >
                              <div className="flex flex-wrap items-center justify-between gap-2">
                                <div className="min-w-0 flex flex-wrap items-center gap-1.5">
                                  <span className="font-mono-num font-bold text-slate-900">
                                    SO {o.salesOrder}
                                  </span>
                                  {o.distChl && (
                                    <span
                                      className={`px-1.5 py-0.5 rounded text-[9.5px] font-bold border ${
                                        isDc10
                                          ? 'bg-blue-100 text-blue-800 border-blue-300'
                                          : isDc03
                                          ? 'bg-emerald-100 text-emerald-800 border-emerald-300'
                                          : 'bg-slate-100 text-slate-700 border-slate-300'
                                      }`}
                                    >
                                      DC {o.distChl}
                                    </span>
                                  )}
                                  {o.splitTotal && o.splitTotal > 1 && (
                                    <span className="px-1.5 py-0.5 rounded text-[9.5px] font-bold bg-indigo-700 text-white">
                                      OBD {o.splitIndex}/{o.splitTotal}
                                    </span>
                                  )}
                                  {o.minItemNo > 10 && (
                                    <span className="px-1.5 py-0.5 rounded text-[9.5px] font-mono-num font-bold bg-indigo-50 text-indigo-800 border border-indigo-200">
                                      From #{o.minItemNo}
                                    </span>
                                  )}
                                  <span className="text-slate-700 font-semibold">
                                    {o.partyName}
                                  </span>
                                  <span
                                    className={`px-1.5 py-0.5 rounded text-[9.5px] font-bold border ${
                                      isDoneOrder
                                        ? 'bg-emerald-200 text-emerald-950 border-emerald-400'
                                        : o.isPartialOrder
                                        ? 'bg-amber-200 text-amber-950 border-amber-400'
                                        : 'bg-emerald-100 text-emerald-900 border-emerald-300'
                                    }`}
                                  >
                                    {isDoneOrder
                                      ? `DONE${o.orderObdNo ? ` · ${o.orderObdNo}` : ''}`
                                      : o.isPartialOrder
                                      ? `PARTIAL · ${o.lines.length}/${o.sapTotalLinesOnOrder || o.lines.length}`
                                      : `FULL · ${o.lines.length} SKU`}
                                  </span>
                                </div>

                                <div className="flex items-center gap-1.5 shrink-0">
                                  {!isDoneOrder && onMarkOrderDone && (
                                    <button
                                      type="button"
                                      onClick={() => onMarkOrderDone(t, o)}
                                      title="Is order ka OBD ban chuka hai — DONE mark karein"
                                      className="min-h-[34px] inline-flex items-center gap-1 px-2 py-1 rounded-md text-[10.5px] font-bold bg-emerald-50 text-emerald-800 border border-emerald-300 hover:bg-emerald-100"
                                    >
                                      <CheckCircle2 className="w-3 h-3" />
                                      <span>Done</span>
                                    </button>
                                  )}
                                  {!isDoneOrder && onSetOrderSkip && (
                                    <button
                                      type="button"
                                      onClick={() =>
                                        onSetOrderSkip(
                                          t.demandId,
                                          o.salesOrder,
                                          true,
                                          'Skipped by User'
                                        )
                                      }
                                      className="min-h-[34px] inline-flex items-center gap-1 px-2 py-1 rounded-md text-[10.5px] font-bold bg-rose-50 text-rose-800 border border-rose-300 hover:bg-rose-100"
                                    >
                                      <SkipForward className="w-3 h-3" />
                                      <span>Skip</span>
                                    </button>
                                  )}
                                  {!isDoneOrder && (
                                    <button
                                      type="button"
                                      disabled={
                                        sendingCmd || (!isCloudConnected && isMobileRuntime)
                                      }
                                      onClick={() =>
                                        triggerAction(
                                          'RUN_AUTO',
                                          buildTargetedBotArg(
                                            t.demandId,
                                            o.salesOrder,
                                            ignoreDoneSku
                                          )
                                        )
                                      }
                                      className="min-h-[34px] inline-flex items-center gap-1 px-2.5 py-1 rounded-md text-[10.5px] font-bold bg-indigo-700 hover:bg-indigo-800 text-white disabled:opacity-45"
                                    >
                                      <Play className="w-3 h-3 fill-current" />
                                      <span>Run SO</span>
                                    </button>
                                  )}
                                </div>
                              </div>

                              {/* SKU Lines Row — Exact Parity with VL01N Bot */}
                              <div className="font-mono-num text-[10.5px] text-slate-700 flex flex-wrap gap-x-2.5 gap-y-0.5">
                                {o.lines.map((l, lIdx) => {
                                  const ledgerEntry = findSkuLedgerEntry(
                                    skuLedger,
                                    t.demandId,
                                    o.salesOrder,
                                    l.materialNorm || l.materialCode,
                                    l.itemNo,
                                    o.drCode
                                  );
                                  const isBalanceLine = Boolean(
                                    ledgerEntry &&
                                      ledgerEntry.punchedQty > 0 &&
                                      ledgerEntry.remainingQty > 0
                                  );
                                  return (
                                    <span
                                      key={`${o.jobId}_${l.materialNorm}_${l.itemNo || ''}_${lIdx}`}
                                      className={
                                        isBalanceLine
                                          ? 'text-indigo-900 font-bold bg-indigo-50 border border-indigo-200 px-1 rounded'
                                          : l.isPartial
                                          ? 'text-amber-900 font-bold'
                                          : ''
                                      }
                                    >
                                      {l.itemNo ? `#${l.itemNo} ` : ''}
                                      {l.materialCode}: {fmtBags(l.qty)}
                                      {isBalanceLine
                                        ? ` BAL (${ledgerEntry!.punchedQty}/${ledgerEntry!.demandQty} → ${ledgerEntry!.remainingQty} baaki)`
                                        : l.isPartial && l.openQty > 0
                                        ? `/${l.openQty} (PART)`
                                        : ''}
                                    </span>
                                  );
                                })}
                              </div>
                            </div>
                          );
                        })}
                      </div>
                    </div>
                  );
                })
              )}
            </div>
          </div>

          {/* 6. Skipped Sales Orders Bar — Exact Parity with VL01N Bot */}
          {skippedInBase.length > 0 && (
            <div className="border border-rose-200 bg-rose-50/70 rounded-xl overflow-hidden">
              <div className="px-3.5 py-2 bg-rose-100/80 border-b border-rose-200 flex items-center justify-between gap-2 text-xs font-bold text-rose-950">
                <span className="flex items-center gap-1.5">
                  <SkipForward className="w-3.5 h-3.5 text-rose-700" />
                  Skipped Sales Orders ({skippedInBase.length}) — Run All me nahi chalenge
                </span>
              </div>
              <div className="max-h-40 overflow-y-auto divide-y divide-rose-200/70 bg-white">
                {skippedInBase.map((sk, idx) => (
                  <div
                    key={`rem_sk_${sk.demandId}_${sk.salesOrder}_${idx}`}
                    className="px-3 py-2 flex flex-wrap items-center justify-between gap-2 text-[11px]"
                  >
                    <div className="min-w-0">
                      <span className="font-mono-num font-bold text-slate-900">
                        {sk.vehicleNo || sk.demandId} · SO {sk.salesOrder}
                      </span>
                      <span className="text-slate-600 ml-1.5">{sk.partyName}</span>
                      <span className="ml-1.5 px-1.5 py-0.5 rounded bg-rose-100 text-rose-800 text-[9.5px] font-semibold">
                        {sk.reason}
                      </span>
                    </div>
                    <div className="flex items-center gap-1.5 shrink-0">
                      {onSetOrderSkip && (
                        <button
                          type="button"
                          onClick={() => onSetOrderSkip(sk.demandId, sk.salesOrder, false)}
                          className="min-h-[34px] inline-flex items-center gap-1 px-2 py-1 rounded-lg border border-slate-300 bg-white hover:bg-slate-100 text-[10.5px] font-semibold text-slate-800"
                        >
                          <RotateCcw className="w-3 h-3" />
                          <span>Unskip</span>
                        </button>
                      )}
                      <button
                        type="button"
                        disabled={sendingCmd || (!isCloudConnected && isMobileRuntime)}
                        onClick={() => {
                          if (onSetOrderSkip) {
                            onSetOrderSkip(sk.demandId, sk.salesOrder, false);
                          }
                          triggerAction(
                            'RUN_AUTO',
                            buildTargetedBotArg(sk.demandId, sk.salesOrder, ignoreDoneSku)
                          );
                        }}
                        className="min-h-[34px] inline-flex items-center gap-1 px-2.5 py-1 rounded-lg bg-indigo-700 hover:bg-indigo-800 text-white text-[10.5px] font-bold disabled:opacity-45"
                      >
                        <Play className="w-3 h-3 fill-current" />
                        <span>Retry SO</span>
                      </button>
                    </div>
                  </div>
                ))}
              </div>
            </div>
          )}

          {/* 7. Primary Trigger Bar (Sends the EXACT Filtered Queue Scope to PC SAP Extension) */}
          <div className="rounded-xl border border-slate-200 bg-white p-3 space-y-2.5">
            {botRunning ? (
              <button
                type="button"
                disabled={sendingCmd || (!isCloudConnected && isMobileRuntime)}
                onClick={() => triggerAction('STOP_AUTO')}
                className="min-h-[48px] w-full inline-flex items-center justify-center gap-2 rounded-xl bg-rose-600 hover:bg-rose-700 text-white font-extrabold text-sm shadow-sm disabled:opacity-45"
              >
                <Square className="w-4 h-4 fill-current" />
                <span>STOP AUTO (PC BOT)</span>
              </button>
            ) : (
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-2">
                <button
                  type="button"
                  disabled={
                    sendingCmd ||
                    summary.truckCount === 0 ||
                    (!isCloudConnected && isMobileRuntime)
                  }
                  onClick={() => triggerAction('RUN_AUTO', activeScopeArg)}
                  className="min-h-[48px] w-full inline-flex items-center justify-center gap-1.5 px-3 rounded-xl bg-emerald-700 hover:bg-emerald-800 text-white font-extrabold text-xs shadow-sm disabled:opacity-45"
                >
                  <Play className="w-4 h-4 fill-current shrink-0" />
                  <span>
                    RUN QUEUE ({summary.truckCount} Gaadi · {summary.totalOrders} OBD)
                  </span>
                </button>

                <button
                  type="button"
                  disabled={
                    sendingCmd ||
                    summary.truckCount === 0 ||
                    (!isCloudConnected && isMobileRuntime)
                  }
                  onClick={() => triggerAction('SYNC_QUEUE', activeScopeArg)}
                  className="min-h-[48px] w-full inline-flex items-center justify-center gap-1.5 px-3 rounded-xl bg-indigo-700 hover:bg-indigo-800 text-white font-extrabold text-xs shadow-sm disabled:opacity-45"
                >
                  <Send className="w-4 h-4 shrink-0" />
                  <span>Sync Exact Queue → PC ({summary.totalOrders} Jobs)</span>
                </button>
              </div>
            )}

            {/* Collapsible Manual Stepper */}
            <div className="pt-1 border-t border-slate-100">
              <button
                type="button"
                onClick={() => setShowManualStepper((v) => !v)}
                className="w-full min-h-[38px] flex items-center justify-between text-xs font-bold text-slate-700 hover:text-slate-900"
              >
                <span className="flex items-center gap-1.5">
                  <SkipForward className="w-3.5 h-3.5 text-slate-500" />
                  <span>Manual SAP Step Controls (1–4, Skip, Prev/Next SO &amp; Speed)</span>
                </span>
                {showManualStepper ? (
                  <ChevronUp className="w-4 h-4 text-slate-500" />
                ) : (
                  <ChevronDown className="w-4 h-4 text-slate-500" />
                )}
              </button>

              {showManualStepper && (
                <div className="pt-2 space-y-2">
                  <div className="grid grid-cols-3 gap-2">
                    <button
                      type="button"
                      disabled={sendingCmd || (!isCloudConnected && isMobileRuntime)}
                      onClick={() => triggerAction('STEP_PREV')}
                      className="min-h-[44px] inline-flex items-center justify-center gap-1 rounded-lg border border-slate-300 bg-white hover:bg-slate-100 text-xs font-bold text-slate-800 disabled:opacity-45"
                    >
                      <ChevronLeft className="w-4 h-4" />
                      <span>Prev SO</span>
                    </button>
                    <button
                      type="button"
                      disabled={sendingCmd || (!isCloudConnected && isMobileRuntime)}
                      onClick={() => triggerAction('STOP_AUTO')}
                      className="min-h-[44px] inline-flex items-center justify-center gap-1 rounded-lg border border-rose-300 bg-rose-50 hover:bg-rose-100 text-xs font-bold text-rose-800 disabled:opacity-45"
                    >
                      <Square className="w-3.5 h-3.5 fill-current" />
                      <span>Stop</span>
                    </button>
                    <button
                      type="button"
                      disabled={sendingCmd || (!isCloudConnected && isMobileRuntime)}
                      onClick={() => triggerAction('STEP_NEXT')}
                      className="min-h-[44px] inline-flex items-center justify-center gap-1 rounded-lg border border-slate-300 bg-white hover:bg-slate-100 text-xs font-bold text-slate-800 disabled:opacity-45"
                    >
                      <span>Next SO</span>
                      <ChevronRight className="w-4 h-4" />
                    </button>
                  </div>

                  <div className="grid grid-cols-5 gap-1.5">
                    {(
                      [
                        ['RUN_STEP_1', '1. SO'],
                        ['RUN_STEP_2', '2. Verify'],
                        ['RUN_STEP_3', '3. Veh'],
                        ['RUN_FILL_VEH_AND_PGI', '4. PGI/Sv'],
                        ['SKIP_CURRENT', 'Skip'],
                      ] as const
                    ).map(([stepCode, lbl]) => (
                      <button
                        key={stepCode}
                        type="button"
                        disabled={sendingCmd || (!isCloudConnected && isMobileRuntime)}
                        onClick={() => triggerAction('STEP_ACTION', stepCode)}
                        className={`min-h-[42px] px-1 rounded-lg border text-[11px] font-bold disabled:opacity-45 ${
                          stepCode === 'SKIP_CURRENT'
                            ? 'bg-rose-50 border-rose-200 text-rose-800 hover:bg-rose-100'
                            : stepCode === 'RUN_FILL_VEH_AND_PGI'
                            ? 'bg-amber-50 border-amber-300 text-amber-950 hover:bg-amber-100'
                            : 'bg-slate-50 border-slate-300 text-slate-800 hover:bg-indigo-50'
                        }`}
                      >
                        {lbl}
                      </button>
                    ))}
                  </div>

                  <div className="flex flex-wrap items-center justify-between gap-2 pt-1.5 border-t border-slate-100">
                    <div className="flex items-center gap-1">
                      <span className="text-[11px] font-bold text-slate-500 mr-1">Speed:</span>
                      {(['sync', 'turbo', 'slow'] as const).map((sp) => (
                        <button
                          key={sp}
                          type="button"
                          disabled={sendingCmd || (!isCloudConnected && isMobileRuntime)}
                          onClick={() => triggerAction('SET_SPEED', sp)}
                          className="min-h-[36px] px-2.5 rounded-lg border border-slate-300 bg-white hover:bg-slate-900 hover:text-white text-[11px] font-bold uppercase disabled:opacity-45"
                        >
                          {sp}
                        </button>
                      ))}
                    </div>
                    <button
                      type="button"
                      disabled={sendingCmd || (!isCloudConnected && isMobileRuntime)}
                      onClick={() => triggerAction('OPEN_SAP_APP', 'vl01n')}
                      className="min-h-[36px] inline-flex items-center gap-1 px-2.5 rounded-lg border border-sky-300 bg-sky-50 hover:bg-sky-100 text-sky-900 text-[11px] font-bold disabled:opacity-45"
                    >
                      <ExternalLink className="w-3 h-3" />
                      <span>Open SAP VL01N</span>
                    </button>
                  </div>
                </div>
              )}
            </div>
          </div>

          {/* 8. Setup Guide */}
          <div className="rounded-xl border border-slate-200 bg-white overflow-hidden">
            <button
              type="button"
              onClick={() => setShowGuide((v) => !v)}
              className="w-full min-h-[42px] px-3 py-2 flex items-center justify-between text-left bg-slate-50 hover:bg-slate-100 border-b border-slate-200"
            >
              <span className="text-xs font-bold text-slate-900 flex items-center gap-1.5">
                <Smartphone className="w-3.5 h-3.5 text-indigo-700" />
                <span>Setup aur Sync Guide</span>
              </span>
              {showGuide ? (
                <ChevronUp className="w-4 h-4 text-slate-500" />
              ) : (
                <ChevronDown className="w-4 h-4 text-slate-500" />
              )}
            </button>

            {showGuide && (
              <div className="p-3 space-y-2 text-xs text-slate-700 leading-relaxed">
                <div>
                  <div className="font-bold text-slate-900">
                    1. Office PC par Same Login + PC Receiver ON:
                  </div>
                  <p className="mt-0.5">
                    PC Chrome/Edge me same Email + Join Code se login rakhein,{' '}
                    <strong>PC Receiver ON</strong> karein aur SAP Fiori VL01N tab khula rakhein.
                    PC Bot jo bhi OBD banayega ya partial balance chhodega, woh automatically Mobile
                    Web aur APK me sync hoga.
                  </p>
                </div>
                <div>
                  <div className="font-bold text-slate-900">
                    2. Same Queue, Filter aur Trigger (VL01N Bot Jaisa):
                  </div>
                  <p className="mt-0.5">
                    Upar <strong>Today+Pending / Today / Date / Active</strong> aur{' '}
                    <strong>Ignore Done &amp; Load Balance Only</strong> set karein — wahi exact
                    Trucks, OBD Jobs, SKU lines aur Partial quantities PC Bot ko sync aur run hongi.
                  </p>
                </div>
              </div>
            )}
          </div>
        </div>
      </div>
    </div>
  );
};
