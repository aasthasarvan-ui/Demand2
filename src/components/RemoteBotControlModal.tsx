import React, { useEffect, useState } from 'react';
import {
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
  Send,
  Smartphone,
  Square,
  Wifi,
  WifiOff,
  X,
} from 'lucide-react';
import type { CloudWorkspaceInfo } from '../types/demand';
import type { Vl01nBotLiveStatus } from './LiveBotStatusStrip';
import type { BotRemoteAction, WorkspaceBotRelayState } from '../utils/botRemoteRelay';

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
  pcReceiverEnabled: boolean;
  onTogglePcReceiver: (next: boolean) => void;
  localVl01nStatus: Vl01nBotLiveStatus | null;
  pendingObdTrucks: number;
  punchedObdToday: number;
  sendingCmd: boolean;
  onSendRemoteCommand: (action: Exclude<BotRemoteAction, ''>, arg?: string) => Promise<void>;
  onLocalRunVl01n: () => void;
  onLocalStopVl01n: () => void;
  onLocalSyncQueue: () => void;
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
  pcReceiverEnabled,
  onTogglePcReceiver,
  localVl01nStatus,
  pendingObdTrucks,
  punchedObdToday,
  sendingCmd,
  onSendRemoteCommand,
  onLocalRunVl01n,
  onLocalStopVl01n,
  onLocalSyncQueue,
  onOpenFullVl01nModal,
}) => {
  const [nowMs, setNowMs] = useState<number>(() => Date.now());
  const [showGuide, setShowGuide] = useState<boolean>(() => !isCloudConnected);
  const [refreshingRelay, setRefreshingRelay] = useState(false);

  useEffect(() => {
    if (!open) return;
    setNowMs(Date.now());
    if (isCloudConnected && onRefreshRelay) {
      void onRefreshRelay();
    }
    const id = window.setInterval(() => setNowMs(Date.now()), 5000);
    return () => window.clearInterval(id);
  }, [open, isCloudConnected, onRefreshRelay]);

  if (!open) return null;

  // Prefer live local PC telemetry if this is PC with active extension, otherwise show Cloud Relay telemetry
  const useLocalView = !isMobileRuntime && Boolean(localVl01nStatus?.sapTabOpen || localVl01nStatus?.running);
  const botRunning = useLocalView ? Boolean(localVl01nStatus?.running) : Boolean(relayState?.botRunning);
  const botPhase = (useLocalView ? localVl01nStatus?.phase : relayState?.botPhase) || 'IDLE';
  const sapTabOpen = useLocalView ? Boolean(localVl01nStatus?.sapTabOpen) : Boolean(relayState?.sapTabOpen);
  const vehicleNo = (useLocalView ? localVl01nStatus?.vehicleNo : relayState?.vehicleNo) || '';
  const demandId = (useLocalView ? localVl01nStatus?.demandId : relayState?.demandId) || '';
  const salesOrder = (useLocalView ? localVl01nStatus?.salesOrder : relayState?.salesOrder) || '';
  const partyName = (useLocalView ? localVl01nStatus?.partyName : relayState?.partyName) || '';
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
  const obdCount = useLocalView ? localVl01nStatus?.obdCount || 0 : relayState?.obdCount || 0;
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
      if (action === 'RUN_AUTO') onLocalRunVl01n();
      else if (action === 'STOP_AUTO') onLocalStopVl01n();
      else if (action === 'SYNC_QUEUE') onLocalSyncQueue();
    }
  };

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
      <div className="bg-white border border-slate-200 w-full sm:max-w-lg rounded-t-2xl sm:rounded-xl shadow-2xl flex flex-col max-h-[92dvh] overflow-hidden text-slate-900">
        {/* Top Bar with Explicit Back + Close */}
        <div className="px-4 py-3 bg-slate-900 text-white flex items-center justify-between gap-2 shrink-0">
          <div className="flex items-center gap-2 min-w-0">
            <button
              type="button"
              onClick={onClose}
              aria-label="Back"
              className="min-h-[38px] min-w-[38px] inline-flex items-center justify-center rounded-lg bg-white/10 hover:bg-white/20 text-white shrink-0"
            >
              <ArrowLeft className="w-4 h-4" />
            </button>
            <div className="min-w-0">
              <div className="font-bold text-sm truncate flex items-center gap-1.5">
                <Bot className="w-4 h-4 text-emerald-400 shrink-0" />
                <span>SAP Bot Remote Control</span>
              </div>
              <div className="text-[11px] text-slate-300 truncate">
                {isMobileRuntime
                  ? 'Phone se Office PC ka VL01N Bot control karein'
                  : 'Office PC Receiver & Mobile Remote Bridge'}
              </div>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Close Remote Bot panel"
            className="min-h-[38px] min-w-[38px] inline-flex items-center justify-center rounded-lg bg-white/10 hover:bg-rose-600 text-white shrink-0"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        {/* Scrollable Body */}
        <div className="flex-1 overflow-y-auto p-3.5 sm:p-4 space-y-3 bg-slate-50">
          {/* 1. Cloud & PC Connection Card */}
          <div className="rounded-xl border border-slate-200 bg-white p-3 space-y-2">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="flex items-center gap-2 min-w-0">
                <Cloud className={`w-4 h-4 shrink-0 ${isCloudConnected ? 'text-emerald-600' : 'text-amber-600'}`} />
                <div className="min-w-0">
                  <div className="text-xs font-bold text-slate-900 truncate">
                    {isCloudConnected && cloudWorkspace
                      ? `${cloudWorkspace.name} · Code ${cloudWorkspace.joinCode}`
                      : 'Cloud Workspace Connected Nahi Hai'}
                  </div>
                  <div className="text-[11px] text-slate-500">
                    {isCloudConnected
                      ? pcOnlineRecent
                        ? `${relayState?.pcDeviceLabel || 'Office PC'} active · ${fmtAgo(relayState?.pcOnlineAtMs, nowMs)}`
                        : relayState?.pcOnlineAtMs
                        ? `Last PC ping ${fmtAgo(relayState.pcOnlineAtMs, nowMs)}`
                        : 'PC par same account + workspace login rakh kar Ping karein'
                      : 'Mobile se PC bot chalane ke liye Cloud Login + same Join Code connect karein'}
                  </div>
                </div>
              </div>

              <div className="flex items-center gap-1.5 shrink-0">
                {isCloudConnected && onRefreshRelay && (
                  <button
                    type="button"
                    disabled={refreshingRelay || sendingCmd}
                    onClick={() => {
                      setRefreshingRelay(true);
                      void onRefreshRelay().finally(() => setRefreshingRelay(false));
                    }}
                    title="Server se latest PC status refresh karein"
                    aria-label="Refresh PC status"
                    className="min-h-[36px] min-w-[36px] inline-flex items-center justify-center rounded-lg border border-slate-300 bg-white hover:bg-slate-100 text-slate-700 disabled:opacity-50"
                  >
                    <RefreshCw className={`w-3.5 h-3.5 ${refreshingRelay ? 'animate-spin' : ''}`} />
                  </button>
                )}
                {isCloudConnected ? (
                  <button
                    type="button"
                    disabled={sendingCmd}
                    onClick={() => void onSendRemoteCommand('PING_PC')}
                    className="min-h-[36px] inline-flex items-center gap-1 px-2.5 py-1 rounded-lg border border-slate-300 bg-white hover:bg-slate-100 text-xs font-semibold text-slate-800 shrink-0 disabled:opacity-50"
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
                    className="min-h-[38px] inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-indigo-700 hover:bg-indigo-800 text-white text-xs font-bold shrink-0"
                  >
                    <Cloud className="w-3.5 h-3.5" />
                    <span>Connect Cloud</span>
                  </button>
                )}
              </div>
            </div>

            {(relayError || (!isCloudConnected && authEmail) || (isCloudConnected && !pcOnlineRecent)) && (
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
                    <strong>Check:</strong> Office PC par <strong>{authEmail || 'same account'}</strong> aur Join Code{' '}
                    <strong>{cloudWorkspace?.joinCode || '-'}</strong> ke saath GaadiDispatch open ho aur{' '}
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
                  className={`min-h-[34px] px-3 py-1 rounded-lg text-xs font-bold border transition-colors ${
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

          {/* 2. Live SAP Job Telemetry */}
          <div className="rounded-xl border border-slate-200 bg-white p-3 space-y-2">
            <div className="flex items-center justify-between gap-2">
              <div className="min-w-0">
                <div className="text-sm font-extrabold font-mono-num text-slate-900 truncate">
                  {vehicleNo || 'No Active Truck'}{' '}
                  {demandId ? <span className="text-indigo-700">· {demandId}</span> : null}
                </div>
                <div className="text-xs text-slate-600 font-mono-num truncate">
                  SO: <strong className="text-slate-900">{salesOrder || '-'}</strong>
                  {partyName ? ` · ${partyName}` : ''}
                </div>
              </div>
              <span
                className={`px-2 py-1 rounded-md text-[11px] font-bold font-mono-num border shrink-0 inline-flex items-center gap-1.5 ${
                  botPhase === 'PAUSED_PGI'
                    ? 'bg-amber-100 text-amber-950 border-amber-300'
                    : botRunning
                    ? 'bg-emerald-100 text-emerald-950 border-emerald-300'
                    : 'bg-slate-100 text-slate-700 border-slate-300'
                }`}
              >
                {botRunning && <span className="w-2 h-2 rounded-full bg-emerald-600" />}
                {botPhase}
              </span>
            </div>

            <div className="grid grid-cols-3 gap-2 pt-1.5 border-t border-slate-100 text-center font-mono-num">
              <div className="rounded-lg bg-slate-50 border border-slate-200 py-1.5 px-2">
                <div className="text-[10px] font-sans text-slate-500 font-semibold">Pending / Done</div>
                <div className="text-xs font-bold text-slate-900">
                  {pendingObdTrucks} / {punchedObdToday}
                </div>
              </div>
              <div className="rounded-lg bg-slate-50 border border-slate-200 py-1.5 px-2">
                <div className="text-[10px] font-sans text-slate-500 font-semibold">Progress</div>
                <div className="text-xs font-bold text-slate-900">
                  {orderProgress || truckProgress || 'Ready'}
                </div>
              </div>
              <div className="rounded-lg bg-emerald-50 border border-emerald-200 py-1.5 px-2">
                <div className="text-[10px] font-sans text-emerald-800 font-semibold">OBD Punched</div>
                <div className="text-xs font-bold text-emerald-900 truncate">
                  {obdCount} {lastObdNo ? `· ${lastObdNo}` : ''}
                </div>
              </div>
            </div>

            {(tallySummary || statusMsg || relayState?.ackNote) && (
              <div className="text-[11px] space-y-1 pt-1 border-t border-slate-100">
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
                        <span>Command bheja ({relayState.commandAction}) — PC response ka wait...</span>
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

            <div className="flex items-center justify-between text-[11px] text-slate-500 pt-1 border-t border-slate-100">
              <span>SAP Fiori Tab: {sapTabOpen ? 'Detected & Linked' : 'Wait / Open on PC'}</span>
              {!isMobileRuntime && (
                <button
                  type="button"
                  onClick={() => {
                    onClose();
                    onOpenFullVl01nModal();
                  }}
                  className="font-semibold text-indigo-700 hover:underline"
                >
                  Extension Setup / Zip
                </button>
              )}
            </div>
          </div>

          {/* 3. Big Thumb-Friendly Primary Controls */}
          <div className="rounded-xl border border-slate-200 bg-white p-3 space-y-2.5">
            <div className="grid grid-cols-1 sm:grid-cols-2 gap-2">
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
                <button
                  type="button"
                  disabled={sendingCmd || (!isCloudConnected && isMobileRuntime)}
                  onClick={() => triggerAction('RUN_AUTO', 'today_and_pending')}
                  className="min-h-[48px] w-full inline-flex items-center justify-center gap-2 rounded-xl bg-emerald-700 hover:bg-emerald-800 text-white font-extrabold text-sm shadow-sm disabled:opacity-45"
                >
                  <Play className="w-4 h-4 fill-current" />
                  <span>RUN AUTO (PC SAP)</span>
                </button>
              )}

              <button
                type="button"
                disabled={sendingCmd || (!isCloudConnected && isMobileRuntime)}
                onClick={() => triggerAction('SYNC_QUEUE', 'today_and_pending')}
                className="min-h-[48px] w-full inline-flex items-center justify-center gap-2 rounded-xl bg-indigo-700 hover:bg-indigo-800 text-white font-bold text-sm shadow-sm disabled:opacity-45"
              >
                <Send className="w-4 h-4" />
                <span>Sync Today Queue → PC</span>
              </button>
            </div>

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
                <span>Emergency Stop</span>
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

            {/* 4-Step + Skip */}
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

            {/* Speed & Open SAP */}
            <div className="flex flex-wrap items-center justify-between gap-2 pt-1.5 border-t border-slate-100">
              <div className="flex items-center gap-1">
                <span className="text-[11px] font-bold text-slate-500 mr-1">Speed:</span>
                {(['sync', 'turbo', 'slow'] as const).map((sp) => (
                  <button
                    key={sp}
                    type="button"
                    disabled={sendingCmd || (!isCloudConnected && isMobileRuntime)}
                    onClick={() => triggerAction('SET_SPEED', sp)}
                    className="min-h-[34px] px-2.5 rounded-lg border border-slate-300 bg-white hover:bg-slate-900 hover:text-white text-[11px] font-bold uppercase disabled:opacity-45"
                  >
                    {sp}
                  </button>
                ))}
              </div>
              <button
                type="button"
                disabled={sendingCmd || (!isCloudConnected && isMobileRuntime)}
                onClick={() => triggerAction('OPEN_SAP_APP', 'vl01n')}
                className="min-h-[34px] inline-flex items-center gap-1 px-2.5 rounded-lg border border-sky-300 bg-sky-50 hover:bg-sky-100 text-sky-900 text-[11px] font-bold disabled:opacity-45"
              >
                <ExternalLink className="w-3 h-3" />
                <span>Open SAP VL01N</span>
              </button>
            </div>
          </div>

          {/* 4. Step-by-Step Setup & Usage Guide (Always Accessible) */}
          <div className="rounded-xl border border-slate-200 bg-white overflow-hidden">
            <button
              type="button"
              onClick={() => setShowGuide((v) => !v)}
              className="w-full px-3 py-2.5 flex items-center justify-between text-left bg-slate-50 hover:bg-slate-100 border-b border-slate-200"
            >
              <span className="text-xs font-bold text-slate-900 flex items-center gap-1.5">
                <Smartphone className="w-3.5 h-3.5 text-indigo-700" />
                <span>Setup aur Use Karne ka Step-by-Step Tarika</span>
              </span>
              {showGuide ? (
                <ChevronUp className="w-4 h-4 text-slate-500" />
              ) : (
                <ChevronDown className="w-4 h-4 text-slate-500" />
              )}
            </button>

            {showGuide && (
              <div className="p-3 space-y-2.5 text-xs text-slate-700 leading-relaxed">
                <div>
                  <div className="font-bold text-slate-900">Step 1 — Office PC Ready Karein (Sirf 1 Baar):</div>
                  <p className="mt-0.5">
                    1) PC ke Chrome/Edge me <strong>GaadiDispatch</strong> open karein aur Cloud Login karke apna Workspace connect karein.
                    2) Upar <strong>PC Receiver ON</strong> rakhein (default ON rehta hai).
                    3) Doosre browser tab me <strong>SAP Fiori VL01N</strong> login karke khula rakhein (Ext v8.16 installed ho) aur PC ka Sleep/Lock time 1 Hour set rakhein.
                  </p>
                </div>
                <div>
                  <div className="font-bold text-slate-900">Step 2 — Mobile APK Connect Karein:</div>
                  <p className="mt-0.5">
                    1) Phone app me <strong>Cloud Sync</strong> par jaakar wahi account Login karein aur same <strong>Join Code</strong> join karein.
                    2) Phone me neeche <strong>Bot</strong> button dabakar <strong>Ping PC</strong> test karein — jab <em>Office PC active</em> dikhe toh bridge ready hai!
                  </p>
                </div>
                <div>
                  <div className="font-bold text-slate-900">Step 3 — Daily Phone se Bot Kaise Chalayein:</div>
                  <p className="mt-0.5">
                    1) Phone par Quick Input se Gaadi ki Demand banayein (woh turant Cloud me sync ho jaati hai).
                    2) Neeche <strong>Bot</strong> kholein → pehle <strong>Sync Today Queue → PC</strong> dabayein → phir <strong>RUN AUTO (PC SAP)</strong> dabayein.
                    3) PC par SAP tab me VL01N bot chal padega aur har OBD punch hote hi live number phone par dikhta rahega. Zaroorat padne par <strong>STOP AUTO</strong> dabakar turant rok sakte hain.
                  </p>
                </div>
                <div className="rounded-lg bg-amber-50 border border-amber-200 p-2 text-[11px] text-amber-950">
                  <strong>Zaroori Dhyan:</strong> Pehli 2-3 gaadi office PC ke samne test karein. Agar PC lock ho gaya ya SAP logout ho gaya toh bot ruk jaayega — hamesha ek nazar OBD counter par rakhein.
                </div>
              </div>
            )}
          </div>
        </div>
      </div>
    </div>
  );
};
