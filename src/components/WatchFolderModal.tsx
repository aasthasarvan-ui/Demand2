import React, { useRef, useState } from 'react';
import {
  AlertTriangle,
  CheckCircle2,
  Cloud,
  Download,
  FileSpreadsheet,
  FolderOpen,
  FolderSync,
  Pause,
  Play,
  RefreshCw,
  Smartphone,
  Trash2,
  X,
} from 'lucide-react';
import { PersistedSapBillingRecoSnapshot } from '../types/demand';
import { formatDisplayDateTime } from '../utils/demandEngine';
import {
  isAndroidMobileRuntime,
  WatchBackendKind,
  WatchFolderConfig,
  WatchMode,
  WatchSyncLogEntry,
} from '../utils/watchFolderSync';

interface WatchFolderModalProps {
  open: boolean;
  backend: WatchBackendKind;
  config: WatchFolderConfig;
  watching: boolean;
  scanningNow: boolean;
  needsPermissionResume: boolean;
  lastScanAtIso: string;
  scanHint?: string;
  logs: WatchSyncLogEntry[];
  lastSapRecoSnapshot?: PersistedSapBillingRecoSnapshot | null;
  cloudConnected?: boolean;
  cloudWorkspaceName?: string;
  syncBusy?: boolean;
  onPullCloudNow?: () => void;
  onOpenCloudSync?: () => void;
  onOpenMultiSapDrop?: () => void;
  onImportAndroidDirectoryFiles?: (files: FileList | File[]) => Promise<void>;
  onOpenLastSapReco?: (subTab?: 'matches' | 'mismatches' | 'unmatched' | 'date_summary') => void;
  onClose: () => void;
  onUpdateConfig: (patch: Partial<WatchFolderConfig>) => void;
  onPickFolder: () => void;
  onResumeBrowserPermission: () => void;
  onDisableWatch?: () => void;
  onToggleWatch: () => void;
  onCheckNow: () => void;
  onClearProcessedHistory: () => void;
  onClearLogs: () => void;
  onSaveBackupToWatchFolder?: () => void;
}

export const WatchFolderModal: React.FC<WatchFolderModalProps> = ({
  open,
  backend,
  config,
  watching,
  scanningNow,
  needsPermissionResume,
  lastScanAtIso,
  scanHint,
  logs,
  lastSapRecoSnapshot = null,
  cloudConnected = false,
  cloudWorkspaceName = '',
  syncBusy = false,
  onPullCloudNow,
  onOpenCloudSync,
  onOpenMultiSapDrop,
  onImportAndroidDirectoryFiles,
  onOpenLastSapReco,
  onClose,
  onUpdateConfig,
  onPickFolder,
  onResumeBrowserPermission,
  onDisableWatch,
  onToggleWatch,
  onCheckNow,
  onClearProcessedHistory,
  onClearLogs,
  onSaveBackupToWatchFolder,
}) => {
  const androidFolderInputRef = useRef<HTMLInputElement | null>(null);
  const [androidFolderBusy, setAndroidFolderBusy] = useState(false);

  if (!open) return null;

  const isAndroidRuntime = isAndroidMobileRuntime();
  const hasFolderSelected =
    backend === 'electron'
      ? Boolean(config.electronFolderPath)
      : backend === 'browser_fsa'
      ? Boolean(config.folderLabel)
      : false;

  const isUnsupported =
    backend === 'unsupported_file_protocol' || backend === 'unsupported_browser';
  const showAndroidSyncCenter = isAndroidRuntime || backend === 'unsupported_browser';

  const modeCards: Array<{
    id: WatchMode;
    title: string;
    badge: string;
    desc: string;
  }> = [
    {
      id: 'BOTH',
      title: 'Full Auto-Sync',
      badge: 'FG + Pending + OBD',
      desc: 'FG Stock, Raw/Cleaned Pending Orders aur SAP Billing/OBD teeno ko headers verify karke auto-clean aur auto-sync karta hai.',
    },
    {
      id: 'FG_ONLY',
      title: 'FG Stock Only',
      badge: 'Plant/SLoc Filter',
      desc: 'SAP Fiori MB52/MMBE stock export save hote hi Plant/SLoc filter ke saath Live FG Stock auto-update karta hai.',
    },
    {
      id: 'PENDING_ONLY',
      title: 'Pending Orders Only',
      badge: 'Auto-Clean Ready',
      desc: 'Raw SAP Pending file bina VBA ke auto-clean (Dist 03/10/16, EA/0/Rejected delete, Route extract) hokar import hoti hai.',
    },
    {
      id: 'BILLING_ONLY',
      title: 'Billing / Dispatch Reg.',
      badge: 'VL06O / Sales Reg.',
      desc: 'SAP VL06O / VF05 / Dispatch Register aate hi existing trucks par OBD punch + jiska demand nahi bana unka exact demand auto-create karta hai.',
    },
  ];

  const formatTime = (iso: string) => {
    if (!iso) return '—';
    try {
      return new Date(iso).toLocaleTimeString([], {
        hour: '2-digit',
        minute: '2-digit',
        second: '2-digit',
      });
    } catch {
      return iso;
    }
  };

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/60 backdrop-blur-[1px] flex items-center justify-center p-3 sm:p-4">
      <div className="bg-white border border-slate-200 rounded-xl shadow-2xl w-full max-w-3xl max-h-[92vh] flex flex-col overflow-hidden">
        {/* Header */}
        <div className="px-5 py-4 border-b border-slate-200 bg-slate-50 flex items-center justify-between gap-3">
          <div className="flex items-center gap-2.5 min-w-0">
            <div
              className={`w-9 h-9 rounded-lg flex items-center justify-center shrink-0 ${
                watching
                  ? 'bg-emerald-100 text-emerald-700 border border-emerald-300'
                  : 'bg-blue-100 text-blue-700 border border-blue-200'
              }`}
            >
              <FolderSync className={`w-5 h-5 ${watching ? 'animate-spin' : ''}`} />
            </div>
            <div className="min-w-0">
              <div className="flex items-center gap-2 flex-wrap">
                <h2 className="text-base font-bold text-slate-900">
                  {isAndroidRuntime ? 'Android SAP Sync Center' : 'SAP Fiori PC Watch Folder'}
                </h2>
                <span
                  className={`px-2 py-0.5 text-[11px] font-bold rounded border ${
                    watching
                      ? 'bg-emerald-50 text-emerald-800 border-emerald-300'
                      : isAndroidRuntime && cloudConnected
                      ? 'bg-blue-50 text-blue-800 border-blue-200'
                      : 'bg-slate-100 text-slate-700 border-slate-300'
                  }`}
                >
                  {watching
                    ? 'WATCHING LIVE'
                    : isAndroidRuntime
                    ? cloudConnected
                      ? 'ANDROID CLOUD READY'
                      : 'ANDROID MANUAL / CLOUD'
                    : 'PAUSED / OFF'}
                </span>
                {backend === 'electron' && (
                  <span className="px-2 py-0.5 text-[10px] font-semibold bg-indigo-50 text-indigo-800 border border-indigo-200 rounded">
                    Desktop .EXE Native
                  </span>
                )}
              </div>
              <p className="text-xs text-slate-500 mt-0.5 truncate">
                {isAndroidRuntime
                  ? 'Office PC ka live SAP data Cloud se pull karein ya Phone me rakhi VA05 / MB52 / VL06O Excel files sync karein'
                  : 'SAP Fiori / Excel VBA export save hote hi bina manual Upload dabaye auto-sync karein'}
              </p>
            </div>
          </div>

          <button
            type="button"
            onClick={onClose}
            aria-label="Close SAP Watch Folder dialog"
            className="p-1.5 text-slate-400 hover:text-slate-700 hover:bg-slate-200/70 rounded-lg transition-colors"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        {/* Body */}
        <div className="p-5 overflow-y-auto space-y-4 text-xs">
          {/* Android SAP Sync Center (Replaces blocked desktop showDirectoryPicker controls on Android) */}
          {showAndroidSyncCenter && (
            <div className="p-4 rounded-xl border border-sky-300 bg-sky-50/70 space-y-3">
              <input
                ref={androidFolderInputRef}
                type="file"
                multiple
                accept="*/*"
                {...({ webkitdirectory: '', directory: '' } as Record<string, string>)}
                className="hidden"
                onChange={(e) => {
                  const files = e.target.files;
                  if (files && files.length > 0 && onImportAndroidDirectoryFiles) {
                    setAndroidFolderBusy(true);
                    void onImportAndroidDirectoryFiles(files).finally(() => {
                      setAndroidFolderBusy(false);
                    });
                  }
                  e.target.value = '';
                }}
              />
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div className="flex items-center gap-2">
                  <Smartphone className="w-4 h-4 text-sky-700 shrink-0" />
                  <span className="font-bold text-slate-900 text-sm">
                    Android SAP Live Sync Options (Phone / APK Ready)
                  </span>
                </div>
                <span
                  className={`px-2 py-0.5 text-[10px] font-bold rounded border ${
                    cloudConnected
                      ? 'bg-emerald-100 text-emerald-900 border-emerald-300'
                      : 'bg-amber-100 text-amber-950 border-amber-300'
                  }`}
                >
                  {cloudConnected
                    ? `Cloud Connected: ${cloudWorkspaceName || 'Workspace'}`
                    : 'Cloud Not Connected'}
                </span>
              </div>

              <div className="text-[11.5px] text-slate-700 leading-relaxed">
                Android WebView/Chrome me PC wala <b>D:\SAP_Sync</b> live folder watch aur Chrome extension allow nahi hota — isliye phone par neeche diye <b>3 fast ways</b> se SAP data 1-tap me sync hota hai:
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-3 gap-2">
                {cloudConnected && onPullCloudNow ? (
                  <button
                    type="button"
                    disabled={syncBusy}
                    onClick={onPullCloudNow}
                    className="inline-flex items-center justify-center gap-1.5 px-3 py-2.5 text-xs font-bold bg-blue-700 hover:bg-blue-800 disabled:opacity-50 text-white rounded-lg shadow-sm"
                  >
                    <Download className={`w-3.5 h-3.5 ${syncBusy ? 'animate-bounce' : ''}`} />
                    {syncBusy ? 'Pulling PC Data...' : '1. Pull Latest from PC Cloud'}
                  </button>
                ) : (
                  onOpenCloudSync && (
                    <button
                      type="button"
                      onClick={onOpenCloudSync}
                      className="inline-flex items-center justify-center gap-1.5 px-3 py-2.5 text-xs font-bold bg-blue-700 hover:bg-blue-800 text-white rounded-lg shadow-sm"
                    >
                      <Cloud className="w-3.5 h-3.5" />
                      1. Connect PC Cloud Sync
                    </button>
                  )
                )}

                {onOpenMultiSapDrop && (
                  <button
                    type="button"
                    onClick={onOpenMultiSapDrop}
                    className="inline-flex items-center justify-center gap-1.5 px-3 py-2.5 text-xs font-bold bg-emerald-700 hover:bg-emerald-800 text-white rounded-lg shadow-sm"
                  >
                    <FileSpreadsheet className="w-3.5 h-3.5" />
                    2. Pick SAP Excel Files (VA05/MB52/VL06O)
                  </button>
                )}

                {onImportAndroidDirectoryFiles && (
                  <button
                    type="button"
                    disabled={androidFolderBusy}
                    onClick={() => androidFolderInputRef.current?.click()}
                    className="inline-flex items-center justify-center gap-1.5 px-3 py-2.5 text-xs font-bold bg-white hover:bg-slate-100 text-slate-900 border border-slate-300 rounded-lg disabled:opacity-50"
                  >
                    <FolderOpen className="w-3.5 h-3.5 text-sky-700" />
                    {androidFolderBusy ? 'Scanning Folder...' : '3. Pick Phone Folder (Download / SAP)'}
                  </button>
                )}
              </div>

              <div className="text-[11px] text-slate-600 bg-white/90 border border-sky-200 rounded-md px-2.5 py-2 leading-relaxed">
                <b>Best Zero-Effort Setup:</b> Office PC par <b>SAP Auto-Sync Bot</b> aur <b>Cloud Sync</b> ON rakhein → Phone par <b>Cloud Sync</b> me same <b>Email/Password + PC Join Code</b> lagayein. PC par jo bhi VA05/MB52/VL06O sync hoga wo phone par automatic (aur screen unlock/Pull tap par turant) aa jayega.
              </div>
            </div>
          )}

          {/* Runtime Capability Notice */}
          {backend === 'unsupported_file_protocol' && (
            <div className="p-3.5 rounded-lg bg-amber-50 border border-amber-300 text-amber-950 flex items-start gap-2.5">
              <AlertTriangle className="w-4 h-4 text-amber-700 shrink-0 mt-0.5" />
              <div className="space-y-1">
                <div className="font-bold">
                  Offline Single-File (.html) browser security me Folder Watch block hota hai
                </div>
                <div className="text-amber-900 leading-relaxed">
                  Direct <span className="font-mono-num">file://</span> HTML page par Chrome/Edge folder access allow nahi karta.
                  Auto Watch Folder use karne ke liye app ko <b>Installed Desktop PWA (Chrome/Edge)</b> ya{' '}
                  <b>Portable .EXE</b> ke roop me chalayein (Offline / Win Portable / .exe menu me builder kit ready hai).
                </div>
              </div>
            </div>
          )}

          {backend === 'unsupported_browser' && !isAndroidRuntime && (
            <div className="p-3.5 rounded-lg bg-amber-50 border border-amber-300 text-amber-950 flex items-start gap-2.5">
              <AlertTriangle className="w-4 h-4 text-amber-700 shrink-0 mt-0.5" />
              <div className="leading-relaxed">
                Is browser me File System Access API available nahi hai. Kripya Google Chrome, Microsoft Edge, ya Portable Desktop `.exe` use karein — ya upar <b>Pick SAP Excel Files</b> use karein.
              </div>
            </div>
          )}

          {backend === 'browser_fsa' && needsPermissionResume && hasFolderSelected && (
            <div className="p-3 rounded-lg bg-blue-50 border border-blue-300 text-blue-950 flex flex-wrap items-center justify-between gap-2">
              <div className="flex items-center gap-2">
                <FolderOpen className="w-4 h-4 text-blue-700 shrink-0" />
                <span>
                  Saved folder <b>{config.folderLabel}</b> browser reload ke baad 1-click read permission maang raha hai.
                </span>
              </div>
              <div className="flex items-center gap-2">
                {onDisableWatch && (
                  <button
                    type="button"
                    onClick={onDisableWatch}
                    className="px-2.5 py-1.5 font-semibold bg-white hover:bg-slate-100 text-slate-700 border border-slate-300 rounded-md transition-colors"
                  >
                    Keep OFF
                  </button>
                )}
                <button
                  type="button"
                  onClick={onResumeBrowserPermission}
                  className="px-3 py-1.5 font-semibold bg-blue-700 hover:bg-blue-800 text-white rounded-md transition-colors"
                >
                  Resume Folder Permission
                </button>
              </div>
            </div>
          )}

          {/* Selected Folder & Primary Action Bar (hidden on Android when unsupported) */}
          {!(isAndroidRuntime && backend === 'unsupported_browser') && (
          <div className="p-3.5 rounded-lg border border-slate-200 bg-slate-50 space-y-3">
            <div className="flex flex-wrap items-center justify-between gap-3">
              <div className="min-w-0 flex-1">
                <div className="text-[11px] font-semibold uppercase tracking-wide text-slate-500">
                  Selected Watch Folder
                </div>
                <div className="font-mono-num text-sm font-bold text-slate-900 truncate mt-0.5">
                  {backend === 'electron'
                    ? config.electronFolderPath || 'No folder selected yet'
                    : config.folderLabel || 'No folder selected yet'}
                </div>
              </div>

              <div className="flex flex-wrap items-center gap-2">
                <button
                  type="button"
                  disabled={isUnsupported}
                  onClick={onPickFolder}
                  className="inline-flex items-center gap-1.5 px-3 py-2 font-semibold bg-white border border-slate-300 hover:bg-slate-100 disabled:opacity-50 text-slate-800 rounded-md transition-colors"
                >
                  <FolderOpen className="w-3.5 h-3.5 text-blue-700" />
                  {hasFolderSelected ? 'Change Folder' : 'Pick Folder'}
                </button>

                <button
                  type="button"
                  disabled={isUnsupported || !hasFolderSelected}
                  onClick={onToggleWatch}
                  className={`inline-flex items-center gap-1.5 px-3.5 py-2 font-semibold rounded-md transition-colors disabled:opacity-50 ${
                    watching
                      ? 'bg-amber-600 hover:bg-amber-700 text-white'
                      : 'bg-emerald-600 hover:bg-emerald-700 text-white'
                  }`}
                >
                  {watching ? (
                    <>
                      <Pause className="w-3.5 h-3.5" />
                      Pause Watch
                    </>
                  ) : (
                    <>
                      <Play className="w-3.5 h-3.5" />
                      Start Auto-Watch
                    </>
                  )}
                </button>

                <button
                  type="button"
                  disabled={isUnsupported || !hasFolderSelected || scanningNow}
                  onClick={onCheckNow}
                  className="inline-flex items-center gap-1.5 px-3 py-2 font-semibold bg-blue-700 hover:bg-blue-800 disabled:opacity-50 text-white rounded-md transition-colors"
                >
                  <RefreshCw className={`w-3.5 h-3.5 ${scanningNow ? 'animate-spin' : ''}`} />
                  Check Now
                </button>
              </div>
            </div>

            <div className="space-y-1 pt-1 border-t border-slate-200/80">
              <div className="flex flex-wrap items-center justify-between gap-2 text-[11px] text-slate-500">
                <span>
                  Last Scan: <b className="text-slate-700">{formatTime(lastScanAtIso)}</b> · Poll:{' '}
                  <b className="text-slate-700">{config.pollIntervalSec}s</b> · Excel temp (<span className="font-mono-num">~$</span>) files auto-ignored
                </span>
                <div className="flex flex-wrap items-center gap-3">
                  {backend === 'electron' && hasFolderSelected && onSaveBackupToWatchFolder && (
                    <button
                      type="button"
                      onClick={onSaveBackupToWatchFolder}
                      className="text-indigo-700 hover:text-indigo-900 font-semibold underline"
                    >
                      Save Backup in Folder
                    </button>
                  )}
                  <button
                    type="button"
                    onClick={onClearProcessedHistory}
                    className="text-slate-600 hover:text-red-700 font-semibold underline"
                  >
                    Force Re-Sync / Clear Cache
                  </button>
                </div>
              </div>
              {scanHint && (
                <div
                  className={`text-[11px] rounded px-2 py-1 border ${
                    config.skipExistingOnStart && scanHint.includes('Skip Existing Files')
                      ? 'text-amber-950 bg-amber-50 border-amber-300 font-medium'
                      : 'text-blue-800 bg-blue-50/70 border-blue-200/80'
                  }`}
                >
                  {scanHint}
                </div>
              )}
              {lastSapRecoSnapshot && onOpenLastSapReco && (
                <div className="mt-1.5 rounded-md border border-emerald-300 bg-emerald-50/85 px-2.5 py-2 flex flex-wrap items-center justify-between gap-2 text-[11px] text-emerald-950">
                  <div className="min-w-0">
                    <span className="font-bold">Last VL06O Match Result Ready:</span>{' '}
                    <span className="font-mono-num">{lastSapRecoSnapshot.parsedPayload.fileName}</span>{' '}
                    <span className="text-emerald-800">
                      ({lastSapRecoSnapshot.result.demandMatches.length} matched ·{' '}
                      {lastSapRecoSnapshot.result.mismatches.length} mismatch ·{' '}
                      {lastSapRecoSnapshot.result.unmatchedSapRows.length} unmatched ·{' '}
                      {formatDisplayDateTime(lastSapRecoSnapshot.savedAtIso)})
                    </span>
                  </div>
                  <div className="flex flex-wrap items-center gap-1.5 shrink-0">
                    {lastSapRecoSnapshot.result.mismatches.length > 0 && (
                      <button
                        type="button"
                        onClick={() => {
                          onClose();
                          onOpenLastSapReco('mismatches');
                        }}
                        className="px-2 py-1 text-[10.5px] font-semibold text-red-900 bg-red-100 hover:bg-red-200 border border-red-300 rounded"
                      >
                        Mismatches ({lastSapRecoSnapshot.result.mismatches.length})
                      </button>
                    )}
                    <button
                      type="button"
                      onClick={() => {
                        onClose();
                        onOpenLastSapReco('date_summary');
                      }}
                      className="px-2.5 py-1 text-[10.5px] font-semibold text-white bg-emerald-700 hover:bg-emerald-800 rounded"
                    >
                      Open Watch VL06O Match Result →
                    </button>
                  </div>
                </div>
              )}
            </div>
          </div>
          )}

          {/* Watch Mode Selector */}
          <div>
            <div className="text-[11px] font-semibold uppercase tracking-wide text-slate-500 mb-2">
              Watch Mode (FG Stock + Cleaned Pending Orders + SAP OBD / Billing)
            </div>
            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-2.5">
              {modeCards.map((m) => {
                const active = config.mode === m.id;
                return (
                  <button
                    key={m.id}
                    type="button"
                    onClick={() => onUpdateConfig({ mode: m.id })}
                    className={`text-left p-2.5 rounded-lg border transition-colors ${
                      active
                        ? 'bg-blue-50/90 border-blue-500 ring-1 ring-blue-500'
                        : 'bg-white border-slate-200 hover:border-slate-300 hover:bg-slate-50'
                    }`}
                  >
                    <div className="flex items-center justify-between gap-1">
                      <span className="font-bold text-slate-900 text-[11px]">{m.title}</span>
                      <span
                        className={`px-1.5 py-0.5 text-[9px] font-bold rounded ${
                          active
                            ? 'bg-blue-700 text-white'
                            : 'bg-slate-100 text-slate-600'
                        }`}
                      >
                        {m.badge}
                      </span>
                    </div>
                    <p className="text-[10.5px] text-slate-600 mt-1.5 leading-relaxed">
                      {m.desc}
                    </p>
                  </button>
                );
              })}
            </div>
          </div>

          {/* Keywords & Behavior Options */}
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
            <div className="p-3 rounded-lg border border-slate-200 bg-white space-y-2.5">
              <div className="font-bold text-slate-800">Filename Keywords &amp; Plant/SLoc Accuracy Filters</div>
              <div>
                <label className="block text-[11px] font-medium text-slate-600 mb-1">
                  FG Stock Keywords
                </label>
                <input
                  type="text"
                  value={config.fgKeywords}
                  onChange={(e) => onUpdateConfig({ fgKeywords: e.target.value })}
                  placeholder="fg,stock,mb52,mmbe,inventory"
                  className="w-full px-2.5 py-1.5 text-xs font-mono-num border border-slate-300 rounded focus:outline-none focus:ring-1 focus:ring-blue-500"
                />
              </div>
              <div>
                <label className="block text-[11px] font-medium text-slate-600 mb-1">
                  Pending Orders Keywords
                </label>
                <input
                  type="text"
                  value={config.pendingKeywords}
                  onChange={(e) => onUpdateConfig({ pendingKeywords: e.target.value })}
                  placeholder="pending,cleaned,va05,order"
                  className="w-full px-2.5 py-1.5 text-xs font-mono-num border border-slate-300 rounded focus:outline-none focus:ring-1 focus:ring-blue-500"
                />
              </div>
              <div>
                <label className="block text-[11px] font-medium text-slate-600 mb-1">
                  SAP Billing / Dispatch Register Keywords
                </label>
                <input
                  type="text"
                  value={config.billingKeywords}
                  onChange={(e) => onUpdateConfig({ billingKeywords: e.target.value })}
                  placeholder="vl06,vl06o,vf05,billing,obd,dispatch,register,sale_reg"
                  className="w-full px-2.5 py-1.5 text-xs font-mono-num border border-slate-300 rounded focus:outline-none focus:ring-1 focus:ring-blue-500"
                />
              </div>
              <div className="grid grid-cols-2 gap-2 pt-0.5">
                <div>
                  <label className="block text-[10.5px] font-medium text-slate-600 mb-1">
                    Allowed Plants (empty = All)
                  </label>
                  <input
                    type="text"
                    value={config.allowedPlantsCsv}
                    onChange={(e) => onUpdateConfig({ allowedPlantsCsv: e.target.value })}
                    placeholder="e.g. 1001"
                    className="w-full px-2 py-1.5 text-xs font-mono-num border border-slate-300 rounded focus:outline-none focus:ring-1 focus:ring-blue-500"
                  />
                </div>
                <div>
                  <label className="block text-[10.5px] font-medium text-slate-600 mb-1">
                    Allowed FG SLocs (empty = All)
                  </label>
                  <input
                    type="text"
                    value={config.allowedSlocsCsv}
                    onChange={(e) => onUpdateConfig({ allowedSlocsCsv: e.target.value })}
                    placeholder="e.g. FG01, FG02"
                    className="w-full px-2 py-1.5 text-xs font-mono-num border border-slate-300 rounded focus:outline-none focus:ring-1 focus:ring-blue-500"
                  />
                </div>
              </div>
              <div>
                <label className="block text-[11px] font-medium text-slate-600 mb-1">
                  Scan Interval
                </label>
                <select
                  value={config.pollIntervalSec}
                  onChange={(e) =>
                    onUpdateConfig({ pollIntervalSec: Number(e.target.value) || 4 })
                  }
                  className="w-full px-2.5 py-1.5 text-xs border border-slate-300 rounded bg-white focus:outline-none focus:ring-1 focus:ring-blue-500"
                >
                  <option value={3}>Every 3 seconds (Fastest)</option>
                  <option value={4}>Every 4 seconds (Recommended)</option>
                  <option value={8}>Every 8 seconds</option>
                  <option value={15}>Every 15 seconds</option>
                </select>
              </div>
            </div>

            <div className="p-3 rounded-lg border border-slate-200 bg-white space-y-2">
              <div className="font-bold text-slate-800">Accuracy &amp; Sync Safety Rules</div>

              <label className="flex items-start gap-2 cursor-pointer">
                <input
                  type="checkbox"
                  checked={config.autoAdjustUndeductedPendingSync}
                  onChange={(e) =>
                    onUpdateConfig({ autoAdjustUndeductedPendingSync: e.target.checked })
                  }
                  className="mt-0.5 rounded border-slate-300 text-blue-600 focus:ring-blue-500"
                />
                <span className="text-[11px] text-slate-700 leading-relaxed">
                  <b>Smart Auto-Reconcile (Zero Popup):</b> SAP ne kaunse order already close/bill kiye aur kaunse abhi open hain, khud milakar accurate adjust karega.
                </span>
              </label>

              <label className="flex items-start gap-2 cursor-pointer">
                <input
                  type="checkbox"
                  checked={config.autoSyncBillingObd}
                  onChange={(e) =>
                    onUpdateConfig({ autoSyncBillingObd: e.target.checked })
                  }
                  className="mt-0.5 rounded border-slate-300 text-blue-600 focus:ring-blue-500"
                />
                <span className="text-[11px] text-slate-700 leading-relaxed">
                  <b>Auto-Sync Dispatch / Sales Register (`VL06O`/`VF05`):</b> Folder me delivery, billing ya dispatch register Excel aate hi trucks par automatic OBD punch &amp; mismatch check karein.
                </span>
              </label>

              <label className="flex items-start gap-2 cursor-pointer">
                <input
                  type="checkbox"
                  checked={config.autoCreateDemandsFromWatchBilling}
                  onChange={(e) =>
                    onUpdateConfig({ autoCreateDemandsFromWatchBilling: e.target.checked })
                  }
                  className="mt-0.5 rounded border-slate-300 text-blue-600 focus:ring-blue-500"
                />
                <span className="text-[11px] text-slate-700 leading-relaxed">
                  <b>Auto-Create Missing Demands from Dispatch / Sales Register:</b> Direct SAP me dispatch/bill ho chuki gaadiyon ka naya SAP-Punched Demand apne aap banayein. <span className="text-slate-500">(Default OFF — taaki temporary/purani VL06O OBD se bina puche faltu demand na bane)</span>
                </span>
              </label>

              <label className="flex items-start gap-2 cursor-pointer">
                <input
                  type="checkbox"
                  checked={config.smartTimestampFgReceiptSync}
                  onChange={(e) =>
                    onUpdateConfig({ smartTimestampFgReceiptSync: e.target.checked })
                  }
                  className="mt-0.5 rounded border-slate-300 text-blue-600 focus:ring-blue-500"
                />
                <span className="text-[11px] text-slate-700 leading-relaxed">
                  <b>Smart FG Timestamp Sync:</b> FG file ke save time (<span className="font-mono-num">lastModified</span>) se pehle ke Mill Receipts clear karein aur uske baad wale safe rakhein.
                </span>
              </label>

              <label className="flex items-start gap-2 cursor-pointer">
                <input
                  type="checkbox"
                  checked={config.autoResetReceiptsOnMorningFirstFg}
                  onChange={(e) =>
                    onUpdateConfig({ autoResetReceiptsOnMorningFirstFg: e.target.checked })
                  }
                  className="mt-0.5 rounded border-slate-300 text-blue-600 focus:ring-blue-500"
                />
                <span className="text-[11px] text-slate-700 leading-relaxed">
                  <b>Morning First-Sync Reset:</b> Naye din ki pehli FG file aate hi kal ke purane Mill Production Receipts auto-clear karein.
                </span>
              </label>

              <label className="flex items-start gap-2 cursor-pointer">
                <input
                  type="checkbox"
                  checked={config.clearDaytimeReceiptsOnFgSync}
                  onChange={(e) =>
                    onUpdateConfig({ clearDaytimeReceiptsOnFgSync: e.target.checked })
                  }
                  className="mt-0.5 rounded border-slate-300 text-blue-600 focus:ring-blue-500"
                />
                <span className="text-[11px] text-slate-700 leading-relaxed">
                  Har FG sync par saare Daytime Receipts clear karein (Force Full Reset).
                </span>
              </label>

              <label className="flex items-start gap-2 cursor-pointer">
                <input
                  type="checkbox"
                  checked={config.autoConvertMtToBags}
                  onChange={(e) =>
                    onUpdateConfig({ autoConvertMtToBags: e.target.checked })
                  }
                  className="mt-0.5 rounded border-slate-300 text-blue-600 focus:ring-blue-500"
                />
                <span className="text-[11px] text-slate-700 leading-relaxed">
                  <b>MT / TO / QTL → Bags Auto-Convert:</b> Pack weight ke hisaab se MT/QTL qty ko Bags me badlein.
                </span>
              </label>

              <label className="flex items-start gap-2 cursor-pointer">
                <input
                  type="checkbox"
                  checked={config.excludeBlockedPendingOrders}
                  onChange={(e) =>
                    onUpdateConfig({ excludeBlockedPendingOrders: e.target.checked })
                  }
                  className="mt-0.5 rounded border-slate-300 text-blue-600 focus:ring-blue-500"
                />
                <span className="text-[11px] text-slate-700 leading-relaxed">
                  <b>Credit / Delivery Blocked Orders Exclude Karein</b> (Reason for Rejection rows hamesha auto-remove hoti hain).
                </span>
              </label>

              <div
                className={`p-2 rounded-md border space-y-1.5 ${
                  config.skipExistingOnStart
                    ? 'bg-amber-50 border-amber-300'
                    : 'bg-slate-50 border-slate-200'
                }`}
              >
                <div className="flex items-center justify-between gap-2">
                  <span className="text-[10px] font-bold uppercase tracking-wide text-slate-600">
                    Startup Skip Option
                  </span>
                  <span
                    className={`px-1.5 py-0.5 text-[10px] font-bold rounded ${
                      config.skipExistingOnStart
                        ? 'bg-amber-200 text-amber-950'
                        : 'bg-emerald-100 text-emerald-800'
                    }`}
                  >
                    {config.skipExistingOnStart ? 'ON · Existing Files Skipped' : 'OFF · Recommended'}
                  </span>
                </div>

                {config.skipExistingOnStart && (
                  <div className="flex flex-wrap items-center justify-between gap-2 text-[11px] text-amber-950">
                    <span>
                      Ye option ON hone se folder me pehle se rakhi files sync nahi hoti.
                    </span>
                    <button
                      type="button"
                      onClick={() => {
                        onUpdateConfig({ skipExistingOnStart: false });
                        if (!watching && hasFolderSelected) {
                          window.setTimeout(() => onCheckNow(), 80);
                        }
                      }}
                      className="px-2.5 py-1 text-[11px] font-bold bg-amber-600 hover:bg-amber-700 text-white rounded transition-colors"
                    >
                      Turn OFF &amp; Sync Existing File
                    </button>
                  </div>
                )}

                <label className="flex items-start gap-2 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={config.skipExistingOnStart}
                    onChange={(e) => {
                      const checked = e.target.checked;
                      onUpdateConfig({ skipExistingOnStart: checked });
                      if (!checked && !watching && hasFolderSelected) {
                        window.setTimeout(() => onCheckNow(), 80);
                      }
                    }}
                    className="mt-0.5 rounded border-slate-300 text-blue-600 focus:ring-blue-500"
                  />
                  <span className="text-[11px] text-slate-700 leading-relaxed">
                    <b>Skip existing files when starting watch</b> (OFF rakhein taki latest file turant auto-sync ho).
                  </span>
                </label>
              </div>
            </div>
          </div>

          {/* Pending Order Built-in Zero-VBA Cleaning & How Auto-Sync Works Guide */}
          <div className="p-3 rounded-lg bg-emerald-50 border border-emerald-200 text-[11px] text-emerald-950 space-y-1.5 leading-relaxed">
            <div>
              <b>Built-in Excel VBA Cleaning (Zero Macro Needed):</b> Raw SAP Fiori Pending file direct folder me save karne par bhi app apne aap{' '}
              <span className="font-mono-num font-semibold">Dist 03/10/16</span> filter,{' '}
              <span className="font-mono-num font-semibold">EA &amp; 0 Qty</span> delete,{' '}
              <span className="font-mono-num font-semibold">Zone/Party</span> se Nestle Route extraction, aur{' '}
              <span className="font-mono-num font-semibold">OpenMarket</span> route cleanup kar deta hai.
            </div>
            <div className="pt-1 border-t border-emerald-200/80 text-emerald-900">
              <b>Auto-Sync Kaise Kaam Karta Hai (Same File Name Replace):</b> (1) Har baar same filename se SAP file replace karne par naye orders automatically add aur purane closed orders remove ho jaate hain. (2) Jo truck SAP me already bill/minus ho chuka hai use app dobara minus nahi karta (Zero Double-Deduction), aur jo truck abhi SAP me pending hai use automatic adjust karke accuracy maintain rakhta hai.
            </div>
          </div>

          {/* Recent Sync Activity Log */}
          <div className="border border-slate-200 rounded-lg overflow-hidden">
            <div className="px-3 py-2 bg-slate-50 border-b border-slate-200 flex items-center justify-between">
              <span className="font-bold text-slate-800">
                Recent Auto-Sync Log ({logs.length})
              </span>
              {logs.length > 0 && (
                <button
                  type="button"
                  onClick={onClearLogs}
                  className="inline-flex items-center gap-1 text-[11px] text-slate-500 hover:text-red-700 font-medium"
                >
                  <Trash2 className="w-3 h-3" />
                  Clear Log
                </button>
              )}
            </div>

            {logs.length === 0 ? (
              <div className="p-4 text-center text-slate-500 text-[11px]">
                Abhi tak koi Watch Folder sync event record nahi hua hai. Folder select karke Start Auto-Watch ya Check Now dabayein.
              </div>
            ) : (
              <div className="max-h-48 overflow-y-auto divide-y divide-slate-100 bg-white">
                {logs.map((item) => (
                  <div
                    key={item.id}
                    className="px-3 py-2 flex items-start justify-between gap-3 text-[11px]"
                  >
                    <div className="flex items-start gap-2 min-w-0">
                      {item.status === 'imported' ? (
                        <CheckCircle2 className="w-3.5 h-3.5 text-emerald-600 shrink-0 mt-0.5" />
                      ) : item.status === 'error' ? (
                        <AlertTriangle className="w-3.5 h-3.5 text-red-600 shrink-0 mt-0.5" />
                      ) : (
                        <FolderOpen className="w-3.5 h-3.5 text-slate-400 shrink-0 mt-0.5" />
                      )}
                      <div className="min-w-0">
                        <div className="font-semibold text-slate-900 truncate">
                          {item.fileName}{' '}
                          <span className="font-normal text-slate-500">
                            ·{' '}
                            {item.detectedType === 'fg_stock'
                              ? 'FG Stock'
                              : item.detectedType === 'pending_orders'
                              ? 'Pending Orders'
                              : item.detectedType === 'billing_obd'
                              ? 'SAP Billing / OBD'
                              : 'Unrecognized'}
                          </span>
                        </div>
                        <div className="text-slate-600 leading-snug">{item.message}</div>
                      </div>
                    </div>
                    <span className="font-mono-num text-[10px] text-slate-400 shrink-0">
                      {formatTime(item.atIso)}
                    </span>
                  </div>
                ))}
              </div>
            )}
          </div>
        </div>
      </div>
    </div>
  );
};
