import React, { useEffect, useMemo, useState } from 'react';
import {
  AlertTriangle,
  Check,
  CheckCircle2,
  Cloud,
  Code2,
  Copy,
  DatabaseBackup,
  Download,
  Eye,
  FileCode2,
  FileSpreadsheet,
  Layers,
  LogIn,
  LogOut,
  RefreshCw,
  RotateCcw,
  Search,
  Sunrise,
  Trash2,
  Users,
  X,
} from 'lucide-react';
import { FIRESTORE_QUOTA_UPGRADE_URL } from '../firebase';
import { CloudSyncMode } from '../utils/cloudSync';
import {
  ArchiveBackupSnapshot,
  ArchiveRecord,
  CloudWorkspaceInfo,
  DemandSummaryItem,
} from '../types/demand';
import { copyTextToClipboard } from '../utils/clipboard';
import { getDemandColorTheme } from '../utils/colorEngine';
import {
  formatDispatchChannelLabel,
  formatDisplayDateTime,
  getDistinctDemandSummaries,
} from '../utils/demandEngine';
import {
  buildSplitV17VbaModules,
  DEMAND_VIEW_AUTOSAVE_EVENT_VBA,
  downloadAllSplitV17VbaBasFiles,
  downloadSingleSplitVbaBas,
  SplitVbaModule,
  SplitVbaModuleId,
} from '../utils/vbaExporter';

interface ModalShellProps {
  title: string;
  subtitle?: string;
  onClose: () => void;
  maxWidth?: string;
  children: React.ReactNode;
}

const ModalShell: React.FC<ModalShellProps> = ({
  title,
  subtitle,
  onClose,
  maxWidth = 'max-w-2xl',
  children,
}) => {
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [onClose]);

  return (
    <div
      className="fixed inset-0 z-50 bg-slate-900/50 backdrop-blur-[1px] flex items-center justify-center p-4"
      role="dialog"
      aria-modal="true"
    >
      <div
        className={`w-full ${maxWidth} bg-white border border-slate-200 rounded-lg shadow-xl overflow-hidden flex flex-col max-h-[88vh]`}
      >
        <div className="px-5 py-4 border-b border-slate-200 flex items-start justify-between gap-4 shrink-0">
          <div>
            <h2 className="text-base font-semibold text-slate-900">{title}</h2>
            {subtitle && <p className="text-xs text-slate-500 mt-0.5">{subtitle}</p>}
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Close modal"
            className="p-1 text-slate-400 hover:text-slate-700 rounded transition-colors"
          >
            <X className="w-4 h-4" />
          </button>
        </div>
        <div className="p-5 overflow-y-auto flex-1">{children}</div>
      </div>
    </div>
  );
};

/* =========================================================
   3. PREVIEW SAVED DEMAND MODAL
   ========================================================= */
interface PreviewSavedDemandModalProps {
  archive: ArchiveRecord[];
  onClose: () => void;
  onSelectSingleDemand: (demandId: string) => void;
  onSelectVehicleDemands: (vehicleNo: string) => void;
  onSelectAllMerged: () => void;
  onSelectAllIndividual: () => void;
}

export const PreviewSavedDemandModal: React.FC<PreviewSavedDemandModalProps> = ({
  archive,
  onClose,
  onSelectSingleDemand,
  onSelectVehicleDemands,
  onSelectAllMerged,
  onSelectAllIndividual,
}) => {
  const [search, setSearch] = useState('');
  const summaries = useMemo(() => getDistinctDemandSummaries(archive), [archive]);

  const filtered = useMemo(() => {
    const q = search.trim().toLowerCase();
    const list = [...summaries].reverse();
    if (!q) return list;
    return list.filter(
      (d) =>
        d.demandId.toLowerCase().includes(q) ||
        d.vehicleNo.toLowerCase().includes(q) ||
        d.colorCode.toLowerCase().includes(q) ||
        d.route.toLowerCase().includes(q) ||
        formatDisplayDateTime(d.dateTime).toLowerCase().includes(q)
    );
  }, [summaries, search]);

  const uniqueVehicles = useMemo(() => {
    const map = new Map<string, number>();
    filtered.forEach((d) => map.set(d.vehicleNo, (map.get(d.vehicleNo) || 0) + 1));
    return Array.from(map.entries());
  }, [filtered]);

  return (
    <ModalShell
      title="3. Preview Saved Demand"
      subtitle={`Search across ${summaries.length} saved demands by Colour Code (CLR-001), Gaadi No, Route, Demand ID, or Date`}
      onClose={onClose}
      maxWidth="max-w-3xl"
    >
      <div className="space-y-4">
        <div className="flex flex-wrap items-center gap-2">
          <div className="relative flex-1 min-w-[220px]">
            <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
            <input
              type="text"
              autoFocus
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder="Search CLR-001, Gaadi No, Route, Demand ID..."
              className="w-full pl-9 pr-3 py-2 text-sm border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
            />
          </div>

          <button
            type="button"
            onClick={() => {
              onSelectAllMerged();
              onClose();
            }}
            className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-slate-700 bg-slate-100 hover:bg-slate-200 rounded-md transition-colors whitespace-nowrap"
          >
            <Layers className="w-3.5 h-3.5" />
            ALL Merged
          </button>
          <button
            type="button"
            onClick={() => {
              onSelectAllIndividual();
              onClose();
            }}
            className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-slate-700 bg-slate-100 hover:bg-slate-200 rounded-md transition-colors whitespace-nowrap"
          >
            <Layers className="w-3.5 h-3.5" />
            ALL Individual
          </button>
        </div>

        {/* Multi-demand per vehicle quick selector */}
        {uniqueVehicles.some(([, count]) => count > 1) && (
          <div className="flex flex-wrap items-center gap-2 text-xs text-slate-600">
            <span className="font-medium">Preview all demands for vehicle:</span>
            {uniqueVehicles
              .filter(([, count]) => count > 1)
              .map(([veh, count]) => (
                <button
                  key={veh}
                  type="button"
                  onClick={() => {
                    onSelectVehicleDemands(veh);
                    onClose();
                  }}
                  className="px-2.5 py-1 font-mono-num font-medium bg-slate-100 hover:bg-blue-50 hover:text-blue-800 border border-slate-200 rounded transition-colors"
                >
                  {veh} ({count})
                </button>
              ))}
          </div>
        )}

        {filtered.length === 0 ? (
          <div className="py-10 text-center text-sm text-slate-500 border border-dashed border-slate-200 rounded-md">
            No saved demand matched &ldquo;{search}&rdquo;.
          </div>
        ) : (
          <div className="border border-slate-200 rounded-md divide-y divide-slate-200 max-h-80 overflow-y-auto">
            {filtered.map((d: DemandSummaryItem) => {
              const theme = getDemandColorTheme(d.colorCode);
              return (
                <button
                  key={d.demandId}
                  type="button"
                  onClick={() => {
                    onSelectSingleDemand(d.demandId);
                    onClose();
                  }}
                  className="w-full px-3.5 py-2.5 text-left hover:bg-slate-50 flex items-center justify-between gap-3 transition-colors"
                >
                  <div className="min-w-0 flex items-center gap-3">
                    <span
                      className="w-3.5 h-3.5 rounded-xs border border-black/20 shrink-0"
                      style={{ backgroundColor: theme.rowFill }}
                    />
                    <div className="min-w-0">
                      <div className="flex flex-wrap items-center gap-2 text-xs">
                        <span className="font-mono-num font-bold text-slate-900">
                          {d.colorCode}
                        </span>
                        <span className="text-slate-300">·</span>
                        <span className="font-mono-num font-semibold text-blue-800">
                          {d.vehicleNo}
                        </span>
                        <span className="text-slate-300">·</span>
                        <span className="font-mono-num text-slate-600">
                          Route {d.route || 'ALL'}
                        </span>
                        <span className="text-slate-300">·</span>
                        <span className="font-mono-num text-slate-500">
                          {formatDisplayDateTime(d.dateTime)}
                        </span>
                      </div>
                      <div className="text-xs font-mono-num text-slate-500 break-words mt-0.5">
                        {d.demandId} · {d.status}
                        {(d.planChannel && d.planChannel !== 'STANDARD') || d.posCode
                          ? ` · ${formatDispatchChannelLabel(d.planChannel, d.posCode)}`
                          : ''}
                        {d.sapObdNo ? ` · OBD ${d.sapObdNo}` : ''}
                      </div>
                    </div>
                  </div>
                  <div className="flex items-center gap-3 shrink-0">
                    <span className="text-xs font-mono-num font-bold text-slate-900">
                      Qty {d.totalQty}
                    </span>
                    <Eye className="w-4 h-4 text-slate-400" />
                  </div>
                </button>
              );
            })}
          </div>
        )}
      </div>
    </ModalShell>
  );
};

/* =========================================================
   9. MARK SAP OBD / PUNCHED MODAL
   ========================================================= */
interface MarkObdModalProps {
  archive: ArchiveRecord[];
  defaultDemandId: string;
  onClose: () => void;
  onConfirm: (demandId: string, obdNo: string) => void;
}

export const MarkObdModal: React.FC<MarkObdModalProps> = ({
  archive,
  defaultDemandId,
  onClose,
  onConfirm,
}) => {
  const summaries = useMemo(() => [...getDistinctDemandSummaries(archive)].reverse(), [archive]);
  const [selectedId, setSelectedId] = useState(
    defaultDemandId || (summaries[0]?.demandId ?? '')
  );
  const [obdNo, setObdNo] = useState(() => {
    const match = summaries.find((s) => s.demandId === (defaultDemandId || summaries[0]?.demandId));
    return match?.sapObdNo || '';
  });

  const handleSelectChange = (newId: string) => {
    setSelectedId(newId);
    const match = summaries.find((s) => s.demandId === newId);
    setObdNo(match?.sapObdNo || '');
  };

  return (
    <ModalShell
      title="9. Mark SAP OBD / Billing Punched"
      subtitle="Update archive status to SAP Punched and record the SAP OBD / Billing document number"
      onClose={onClose}
      maxWidth="max-w-lg"
    >
      <form
        className="space-y-4"
        onSubmit={(e) => {
          e.preventDefault();
          if (!selectedId) return;
          onConfirm(selectedId, obdNo.trim());
          onClose();
        }}
      >
        <div>
          <label className="block text-xs font-medium text-slate-700 mb-1.5">
            Select Demand ID
          </label>
          <select
            value={selectedId}
            onChange={(e) => handleSelectChange(e.target.value)}
            className="w-full px-3 py-2 text-sm font-mono-num border border-slate-300 rounded-md bg-white focus:outline-none focus:ring-2 focus:ring-blue-600"
          >
            {summaries.map((s) => (
              <option key={s.demandId} value={s.demandId}>
                [{s.colorCode}] {s.vehicleNo} — {s.demandId} (Qty {s.totalQty})
              </option>
            ))}
          </select>
        </div>

        <div>
          <label className="block text-xs font-medium text-slate-700 mb-1.5">
            SAP OBD / Billing Number (Optional)
          </label>
          <input
            type="text"
            autoFocus
            value={obdNo}
            onChange={(e) => setObdNo(e.target.value)}
            placeholder="e.g. 8004519204"
            className="w-full px-3 py-2 text-sm font-mono-num border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
          />
        </div>

        <div className="flex items-center justify-end gap-2 pt-2">
          <button
            type="button"
            onClick={onClose}
            className="px-4 py-2 text-xs font-medium text-slate-700 border border-slate-300 rounded-md hover:bg-slate-50"
          >
            Cancel
          </button>
          <button
            type="submit"
            disabled={!selectedId}
            className="inline-flex items-center gap-1.5 px-4 py-2 text-xs font-semibold text-white bg-emerald-700 hover:bg-emerald-800 rounded-md disabled:opacity-50"
          >
            <CheckCircle2 className="w-3.5 h-3.5" />
            Mark SAP Punched
          </button>
        </div>
      </form>
    </ModalShell>
  );
};

/* =========================================================
   7. DELETE DEMAND & SYNC MODAL
   ========================================================= */
interface DeleteDemandModalProps {
  archive: ArchiveRecord[];
  defaultDemandId: string;
  onClose: () => void;
  onConfirmDelete: (demandId: string) => void;
}

export const DeleteDemandModal: React.FC<DeleteDemandModalProps> = ({
  archive,
  defaultDemandId,
  onClose,
  onConfirmDelete,
}) => {
  const summaries = useMemo(() => [...getDistinctDemandSummaries(archive)].reverse(), [archive]);
  const [selectedId, setSelectedId] = useState(
    defaultDemandId || (summaries[0]?.demandId ?? '')
  );

  const selectedSummary = summaries.find((s) => s.demandId === selectedId);

  return (
    <ModalShell
      title="7. Delete Demand & Sync Sheets"
      subtitle="Permanently removes the selected Demand ID from Demand Archive and refreshes Merged and Individual sheets"
      onClose={onClose}
      maxWidth="max-w-lg"
    >
      <div className="space-y-4">
        <div>
          <label className="block text-xs font-medium text-slate-700 mb-1.5">
            Demand ID to Delete
          </label>
          <select
            value={selectedId}
            onChange={(e) => setSelectedId(e.target.value)}
            className="w-full px-3 py-2 text-sm font-mono-num border border-slate-300 rounded-md bg-white focus:outline-none focus:ring-2 focus:ring-red-600"
          >
            {summaries.map((s) => (
              <option key={s.demandId} value={s.demandId}>
                [{s.colorCode}] {s.vehicleNo} — {s.demandId} (Qty {s.totalQty})
              </option>
            ))}
          </select>
        </div>

        {selectedSummary && (
          <div className="p-3 bg-red-50 border border-red-200 rounded-md text-xs text-red-900 space-y-1">
            <div className="font-semibold">
              Confirm permanent deletion of {selectedSummary.demandId}
            </div>
            <div>
              Vehicle: <span className="font-mono-num">{selectedSummary.vehicleNo}</span> · Colour:{' '}
              <span className="font-mono-num">{selectedSummary.colorCode}</span> · Lines:{' '}
              <span className="font-mono-num">{selectedSummary.rowCount}</span> · Qty:{' '}
              <span className="font-mono-num">{selectedSummary.totalQty}</span>
            </div>
          </div>
        )}

        <div className="flex items-center justify-end gap-2 pt-2">
          <button
            type="button"
            onClick={onClose}
            className="px-4 py-2 text-xs font-medium text-slate-700 border border-slate-300 rounded-md hover:bg-slate-50"
          >
            Cancel
          </button>
          <button
            type="button"
            disabled={!selectedId}
            onClick={() => {
              onConfirmDelete(selectedId);
              onClose();
            }}
            className="inline-flex items-center gap-1.5 px-4 py-2 text-xs font-semibold text-white bg-red-700 hover:bg-red-800 rounded-md disabled:opacity-50"
          >
            <Trash2 className="w-3.5 h-3.5" />
            Delete Demand &amp; Sync
          </button>
        </div>
      </div>
    </ModalShell>
  );
};

/* =========================================================
   5. BACKUP ARCHIVE MANAGER MODAL
   ========================================================= */
interface BackupManagerModalProps {
  backups: ArchiveBackupSnapshot[];
  archiveCount: number;
  colorCounter: number;
  onClose: () => void;
  onCreateBackup: () => void;
  onImportBackupExcel: () => void;
  onExportFullJson?: () => void;
  onImportFullJson?: () => void;
  onDownloadOfflineHtml?: (includeData: boolean) => void;
  onDownloadWindowsPortableKit?: (includeData: boolean) => void;
  onDownloadExeBuilderKit?: (includeData: boolean) => void;
  onRestoreBackup: (snapshot: ArchiveBackupSnapshot) => void;
  onDownloadBackupExcel: (snapshot: ArchiveBackupSnapshot) => void;
  onStartNewDay: () => void;
  onHardResetAll: () => void;
}

export const BackupManagerModal: React.FC<BackupManagerModalProps> = ({
  backups,
  archiveCount,
  colorCounter,
  onClose,
  onCreateBackup,
  onImportBackupExcel,
  onExportFullJson,
  onImportFullJson,
  onDownloadOfflineHtml,
  onDownloadWindowsPortableKit,
  onDownloadExeBuilderKit,
  onRestoreBackup,
  onDownloadBackupExcel,
  onStartNewDay,
  onHardResetAll,
}) => {
  return (
    <ModalShell
      title="5. Archive Backups (In-App Snapshots + Excel)"
      subtitle="Create colour-formatted .xlsx backups, restore snapshots, or import a saved Demand_Archive .xlsx file"
      onClose={onClose}
      maxWidth="max-w-2xl"
    >
      <div className="space-y-4">
        <div className="flex flex-wrap items-center justify-between gap-3 p-3.5 bg-slate-50 border border-slate-200 rounded-md">
          <div className="text-xs text-slate-600">
            Current Archive contains <strong className="font-mono-num text-slate-900">{archiveCount}</strong>{' '}
            archived rows.
          </div>
          <div className="flex flex-wrap items-center gap-2">
            {onImportFullJson && (
              <button
                type="button"
                onClick={onImportFullJson}
                title="Restore complete offline workspace backup (.json)"
                className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-emerald-800 bg-emerald-50 border border-emerald-300 hover:bg-emerald-100 rounded-md whitespace-nowrap"
              >
                <RotateCcw className="w-3.5 h-3.5" />
                Restore .json
              </button>
            )}
            {onExportFullJson && (
              <button
                type="button"
                onClick={onExportFullJson}
                title="Download complete workspace JSON (Archive + Pending + FG Stock + Drivers + Rules)"
                className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-slate-800 bg-white border border-slate-300 hover:bg-slate-100 rounded-md whitespace-nowrap"
              >
                <Download className="w-3.5 h-3.5 text-emerald-700" />
                Full Workspace .json
              </button>
            )}
            <button
              type="button"
              onClick={onImportBackupExcel}
              className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md whitespace-nowrap"
            >
              <RotateCcw className="w-3.5 h-3.5" />
              Import Backup .xlsx
            </button>
            <button
              type="button"
              disabled={archiveCount === 0}
              onClick={onCreateBackup}
              className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md disabled:opacity-45 whitespace-nowrap"
            >
              <DatabaseBackup className="w-3.5 h-3.5" />
              Create Backup + .xlsx
            </button>
          </div>
        </div>

        {onDownloadOfflineHtml && (
          <div className="flex flex-wrap items-center justify-between gap-3 p-3.5 bg-sky-50/80 border border-sky-200 rounded-md">
            <div className="min-w-0 flex-1">
              <div className="text-xs font-semibold text-sky-950 flex items-center gap-1.5">
                <FileCode2 className="w-3.5 h-3.5 text-sky-700 shrink-0" />
                Exact Offline Single-File HTML App (.html) · Ctrl+Alt+O
              </div>
              <div className="text-[11px] text-sky-900/80 mt-0.5 leading-relaxed">
                App ki exact standalone <strong className="font-mono-num">.html</strong> copy
                download karein — bina server/internet ke kisi bhi PC par double-click karke
                chalega (saare 18 sheets, Demand Print, PDF, Excel &amp; QR Image Scan offline
                kaam karte hain).
              </div>
            </div>
            <div className="flex flex-wrap items-center gap-2 shrink-0">
              <button
                type="button"
                onClick={() => onDownloadOfflineHtml(false)}
                title="Download blank standalone GaadiDispatch_Offline_App.html"
                className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-sky-900 bg-white border border-sky-300 hover:bg-sky-100 rounded-md whitespace-nowrap"
              >
                <FileCode2 className="w-3.5 h-3.5 text-sky-700" />
                Blank HTML App
              </button>
              <button
                type="button"
                onClick={() => onDownloadOfflineHtml(true)}
                title="Download exact standalone .html with your current Pending, Archive, Masters & FG Stock embedded inside"
                className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold text-white bg-sky-700 hover:bg-sky-800 rounded-md whitespace-nowrap"
              >
                <Download className="w-3.5 h-3.5" />
                Offline HTML (+ Data)
              </button>
            </div>
          </div>
        )}

        {(onDownloadWindowsPortableKit || onDownloadExeBuilderKit) && (
          <div className="flex flex-wrap items-center justify-between gap-3 p-3.5 bg-indigo-50/75 border border-indigo-200 rounded-md">
            <div className="min-w-0 flex-1">
              <div className="text-xs font-semibold text-indigo-950">
                Option 3 &amp; 4: Windows Portable Launcher &amp; Asli Portable .exe Builder (.zip)
              </div>
              <div className="text-[11px] text-indigo-900/85 mt-0.5 leading-relaxed">
                Bina install PC par chalane aur local folder (<strong className="font-mono-num">GaadiDispatch_Data</strong>) me data rakhne ke liye Portable Launcher ya Electron .exe Builder Kit download karein.
              </div>
            </div>
            <div className="flex flex-wrap items-center gap-2 shrink-0">
              {onDownloadWindowsPortableKit && (
                <button
                  type="button"
                  onClick={() => onDownloadWindowsPortableKit(true)}
                  className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-semibold text-white bg-indigo-700 hover:bg-indigo-800 rounded-md whitespace-nowrap"
                >
                  <Download className="w-3.5 h-3.5" />
                  Win Portable (.zip)
                </button>
              )}
              {onDownloadExeBuilderKit && (
                <button
                  type="button"
                  onClick={() => onDownloadExeBuilderKit(true)}
                  className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-semibold text-white bg-amber-700 hover:bg-amber-800 rounded-md whitespace-nowrap"
                >
                  <Download className="w-3.5 h-3.5" />
                  .exe Builder (.zip)
                </button>
              )}
            </div>
          </div>
        )}

        {/* 18. Start New Day (Auto-Backup & Clear) */}
        <div className="flex flex-wrap items-center justify-between gap-3 p-3.5 bg-amber-50/70 border border-amber-200 rounded-md">
          <div className="min-w-0">
            <div className="text-xs font-semibold text-amber-950">
              18. Start New Dispatch Day (Auto-Backup &amp; Clear Archive)
            </div>
            <div className="text-[11px] text-amber-900/80 mt-0.5">
              Pehle aaj ke Archive ka snapshot + colour .xlsx backup download hoga, phir next day ke liye Archive clear hoga (unique colour sequence safe rahega).
            </div>
          </div>
          <button
            type="button"
            disabled={archiveCount === 0}
            onClick={() => {
              onClose();
              onStartNewDay();
            }}
            className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold text-white bg-amber-700 hover:bg-amber-800 rounded-md disabled:opacity-45 whitespace-nowrap shrink-0"
          >
            <Sunrise className="w-3.5 h-3.5" />
            Start New Day
          </button>
        </div>

        {/* Hard Reset Everything (All Data + Colour Code CLR-001) */}
        <div className="flex flex-wrap items-center justify-between gap-3 p-3.5 bg-red-50/80 border border-red-200 rounded-md">
          <div className="min-w-0">
            <div className="text-xs font-semibold text-red-950 flex items-center gap-1.5">
              <AlertTriangle className="w-3.5 h-3.5 text-red-700 shrink-0" />
              Hard Reset Everything (All Data + Colour Code CLR-001)
            </div>
            <div className="text-[11px] text-red-900/85 mt-0.5">
              Saare Pending Orders, Archive, FG Stock, Backups, Logistics Meta aur{' '}
              <strong className="font-mono-num">Colour Code Counter ({colorCounter})</strong> sab
              bilkul zero/fresh (CLR-001 se start) kar dega.
            </div>
          </div>
          <button
            type="button"
            onClick={() => {
              onClose();
              onHardResetAll();
            }}
            className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold text-white bg-red-700 hover:bg-red-800 rounded-md whitespace-nowrap shrink-0"
          >
            <Trash2 className="w-3.5 h-3.5" />
            Hard Reset All
          </button>
        </div>

        {backups.length === 0 ? (
          <div className="py-8 text-center text-xs text-slate-500 border border-dashed border-slate-200 rounded-md">
            No archive backups created yet.
          </div>
        ) : (
          <div className="border border-slate-200 rounded-md divide-y divide-slate-200 max-h-72 overflow-y-auto">
            {backups.map((bkp) => (
              <div
                key={bkp.id}
                className="px-3.5 py-2.5 flex items-center justify-between gap-3 text-xs"
              >
                <div>
                  <div className="font-mono-num font-semibold text-slate-900">{bkp.name}</div>
                  <div className="text-slate-500 mt-0.5">
                    {formatDisplayDateTime(bkp.createdAt)} · {bkp.demandCount} demands ·{' '}
                    {bkp.recordCount} rows
                  </div>
                </div>
                <div className="flex items-center gap-2 shrink-0">
                  <button
                    type="button"
                    onClick={() => onDownloadBackupExcel(bkp)}
                    className="inline-flex items-center gap-1 px-2.5 py-1.5 font-medium text-slate-700 border border-slate-300 rounded hover:bg-slate-50"
                  >
                    <Download className="w-3.5 h-3.5" />
                    .xlsx
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      onRestoreBackup(bkp);
                      onClose();
                    }}
                    className="inline-flex items-center gap-1 px-2.5 py-1.5 font-medium text-blue-700 border border-blue-200 bg-blue-50 rounded hover:bg-blue-100"
                  >
                    <RotateCcw className="w-3.5 h-3.5" />
                    Restore
                  </button>
                </div>
              </div>
            ))}
          </div>
        )}
      </div>
    </ModalShell>
  );
};

/* =========================================================
   GENERIC CONFIRMATION MODAL (replaces MsgBox Yes/No)
   ========================================================= */
interface ConfirmDialogModalProps {
  title: string;
  message: string;
  confirmLabel: string;
  cancelLabel?: string;
  tone?: 'primary' | 'danger';
  onConfirm: () => void;
  onCancel: () => void;
}

export const ConfirmDialogModal: React.FC<ConfirmDialogModalProps> = ({
  title,
  message,
  confirmLabel,
  cancelLabel = 'Cancel',
  tone = 'primary',
  onConfirm,
  onCancel,
}) => {
  return (
    <ModalShell title={title} onClose={onCancel} maxWidth="max-w-md">
      <div className="space-y-4">
        <p className="text-sm text-slate-700 leading-relaxed whitespace-pre-line">{message}</p>
        <div className="flex items-center justify-end gap-2 pt-2">
          <button
            type="button"
            onClick={onCancel}
            className="px-4 py-2 text-xs font-medium text-slate-700 border border-slate-300 rounded-md hover:bg-slate-50"
          >
            {cancelLabel}
          </button>
          <button
            type="button"
            onClick={onConfirm}
            className={`px-4 py-2 text-xs font-semibold text-white rounded-md ${
              tone === 'danger'
                ? 'bg-red-700 hover:bg-red-800'
                : 'bg-blue-700 hover:bg-blue-800'
            }`}
          >
            {confirmLabel}
          </button>
        </div>
      </div>
    </ModalShell>
  );
};

interface ResetDataOptionsModalProps {
  open: boolean;
  isDemoData: boolean;
  pendingRowsCount: number;
  pendingTotalBags: number;
  archiveDemandsCount: number;
  colorCounter: number;
  onResetPendingOnly: () => void;
  onResetPendingAndArchive: () => void;
  onHardResetAll: () => void;
  onClose: () => void;
}

export const ResetDataOptionsModal: React.FC<ResetDataOptionsModalProps> = ({
  open,
  isDemoData,
  pendingRowsCount,
  pendingTotalBags,
  archiveDemandsCount,
  colorCounter,
  onResetPendingOnly,
  onResetPendingAndArchive,
  onHardResetAll,
  onClose,
}) => {
  if (!open) return null;

  return (
    <ModalShell
      title={isDemoData ? 'Remove Demo / Reset Data' : 'Reset / Clear Data Options'}
      subtitle="Choose whether to reset only Pending Orders or clear full workspace records"
      onClose={onClose}
      maxWidth="max-w-lg"
    >
      <div className="space-y-3 text-xs">
        <div className="p-3.5 rounded-lg border border-amber-300 bg-amber-50/70 space-y-2">
          <div className="flex items-start justify-between gap-2">
            <div>
              <div className="font-semibold text-amber-950 text-sm">
                1. Reset All Pending Orders Only
              </div>
              <p className="text-amber-900 mt-0.5 leading-relaxed">
                Sirf <strong>Pending Orders ({pendingRowsCount} lines · {pendingTotalBags.toLocaleString()} bags)</strong> clear honge taaki aap fresh SAP file load kar sakein.
              </p>
              <p className="text-[11px] text-emerald-800 font-medium mt-1">
                Safe: Demand Archive ({archiveDemandsCount} demands), Colour Counter (#{colorCounter}), aur FG Stock bilkul safe rahenge.
              </p>
            </div>
          </div>
          <div className="flex justify-end">
            <button
              type="button"
              disabled={pendingRowsCount === 0}
              onClick={onResetPendingOnly}
              className="inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-semibold text-white bg-amber-700 hover:bg-amber-800 rounded-md disabled:opacity-45"
            >
              <Trash2 className="w-3.5 h-3.5" />
              Reset Pending Orders ({pendingRowsCount})
            </button>
          </div>
        </div>

        <div className="p-3.5 rounded-lg border border-red-300 bg-red-50/60 space-y-2">
          <div>
            <div className="font-semibold text-red-950 text-sm">
              2. Clear Pending Orders + Demand Archive
            </div>
            <p className="text-red-900 mt-0.5 leading-relaxed">
              Pending Orders ({pendingRowsCount} lines) aur Demand Archive ({archiveDemandsCount} demands) dono clear honge. FG Stock aur Colour Counter (#{colorCounter}) preserved rahenge.
            </p>
          </div>
          <div className="flex justify-end">
            <button
              type="button"
              disabled={pendingRowsCount === 0 && archiveDemandsCount === 0}
              onClick={onResetPendingAndArchive}
              className="inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-semibold text-white bg-red-700 hover:bg-red-800 rounded-md disabled:opacity-45"
            >
              <Trash2 className="w-3.5 h-3.5" />
              Clear Pending + Archive
            </button>
          </div>
        </div>

        <div className="p-3.5 rounded-lg border border-rose-300 bg-rose-50/70 space-y-2">
          <div>
            <div className="font-semibold text-rose-950 text-sm">
              3. Hard Reset Everything (All Data + CLR-001)
            </div>
            <p className="text-rose-900 mt-0.5 leading-relaxed">
              Pending Orders, Archive, FG Stock, Backups, aur Unique Colour Counter sab zero se start hoga.
            </p>
          </div>
          <div className="flex justify-end">
            <button
              type="button"
              onClick={onHardResetAll}
              className="inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-semibold text-rose-900 bg-white border border-rose-400 hover:bg-rose-100 rounded-md"
            >
              <RotateCcw className="w-3.5 h-3.5" />
              Hard Reset Everything
            </button>
          </div>
        </div>

        <div className="flex justify-end pt-1">
          <button
            type="button"
            onClick={onClose}
            className="px-4 py-1.5 text-xs font-medium text-slate-700 border border-slate-300 rounded-md hover:bg-slate-50"
          >
            Cancel
          </button>
        </div>
      </div>
    </ModalShell>
  );
};

/* =========================================================
   EXCEL + WORKING VBA MACRO KIT EXPORT MODAL
   ========================================================= */
interface ExcelMacroExportModalProps {
  onClose: () => void;
  onExportWorkbook: () => Promise<void>;
  onNotify: (type: 'success' | 'error' | 'info', title: string, message: string) => void;
}

export const ExcelMacroExportModal: React.FC<ExcelMacroExportModalProps> = ({
  onClose,
  onExportWorkbook,
  onNotify,
}) => {
  const [busy, setBusy] = useState(false);
  const [copiedId, setCopiedId] = useState<string | null>(null);
  const [copiedAutoSave, setCopiedAutoSave] = useState(false);
  const [pasteModules, setPasteModules] = useState<SplitVbaModule[]>([]);

  useEffect(() => {
    let active = true;
    buildSplitV17VbaModules({ includeAttributeHeader: false })
      .then((suite) => {
        if (active) setPasteModules(suite.modules);
      })
      .catch(() => {
        // Error surfaced on explicit action
      });
    return () => {
      active = false;
    };
  }, []);

  const handleDownloadFullKit = async () => {
    setBusy(true);
    try {
      await onExportWorkbook();
      await new Promise((r) => setTimeout(r, 300));
      const suite = await downloadAllSplitV17VbaBasFiles();
      onNotify(
        'success',
        'Excel + 4 VBA Modules Downloaded',
        `Downloaded .xlsx workbook + 4 clean .bas modules (${suite.modules
          .map((m) => `${m.fileName} ~${Math.ceil(m.byteSize / 1024)}KB`)
          .join(', ')}).`
      );
    } catch (err) {
      onNotify(
        'error',
        'Macro Kit Download Failed',
        err instanceof Error ? err.message : 'Unable to build VBA macro kit.'
      );
    } finally {
      setBusy(false);
    }
  };

  const handleDownloadAllBasOnly = async () => {
    setBusy(true);
    try {
      await downloadAllSplitV17VbaBasFiles();
      onNotify(
        'success',
        'All 4 VBA Modules (.bas) Downloaded',
        'Mod1, Mod2, Mod3 aur Mod4 chaaron .bas files download ho gayi hain (Excel VBA Import File ke liye 100% safe).'
      );
    } catch (err) {
      onNotify(
        'error',
        'VBA Download Failed',
        err instanceof Error ? err.message : 'Unable to generate .bas files.'
      );
    } finally {
      setBusy(false);
    }
  };

  const handleDownloadOneBas = async (modId: SplitVbaModuleId) => {
    setBusy(true);
    try {
      const mod = await downloadSingleSplitVbaBas(modId);
      onNotify(
        'success',
        `${mod.fileName} Downloaded`,
        `${mod.title} (~${Math.ceil(mod.byteSize / 1024)} KB) ready for File -> Import File in Excel.`
      );
    } catch (err) {
      onNotify(
        'error',
        'Download Failed',
        err instanceof Error ? err.message : 'Unable to download .bas file.'
      );
    } finally {
      setBusy(false);
    }
  };

  const handleCopyOneModule = async (modId: SplitVbaModuleId) => {
    setBusy(true);
    try {
      const suite = await buildSplitV17VbaModules({ includeAttributeHeader: false });
      const target = suite[modId];
      setPasteModules(suite.modules);
      const ok = await copyTextToClipboard(target.code, target.moduleName);
      if (!ok) throw new Error('Clipboard permission blocked.');
      setCopiedId(modId);
      setTimeout(() => setCopiedId((prev) => (prev === modId ? null : prev)), 2000);
      onNotify(
        'success',
        `${target.moduleName} Copied`,
        `Copied ${target.lineCount} lines (~${Math.ceil(target.byteSize / 1024)} KB). Excel Alt+F11 -> Insert -> Module mein Paste karein.`
      );
    } catch (err) {
      onNotify(
        'error',
        'Copy Failed',
        err instanceof Error ? err.message : 'Could not copy module code.'
      );
    } finally {
      setBusy(false);
    }
  };

  const handleCopyAutoSaveEvent = async () => {
    const ok = await copyTextToClipboard(DEMAND_VIEW_AUTOSAVE_EVENT_VBA);
    if (ok) {
      setCopiedAutoSave(true);
      setTimeout(() => setCopiedAutoSave(false), 2000);
      onNotify(
        'success',
        'Demand_View Auto-Save Code Copied',
        'Excel VBA mein Demand_View sheet par double-click karke paste karein for instant Auto-Save.'
      );
    } else {
      onNotify('error', 'Copy Failed', 'Could not access clipboard.');
    }
  };

  const moduleMetaList: Array<{
    id: SplitVbaModuleId;
    label: string;
    desc: string;
    fileName: string;
  }> = [
    {
      id: 'mod1',
      label: 'Module 1 — GaadiDispatch_Mod1_Core',
      desc: 'Setup_Demand_System (20 buttons) + Macros 1–4 & 11 (Col AA / POS1717 ready)',
      fileName: 'GaadiDispatch_Mod1_Core.bas',
    },
    {
      id: 'mod2',
      label: 'Module 2 — GaadiDispatch_Mod2_Ops_V17',
      desc: 'Macros 5–10, 12 + V17 Macros 13–19 (Row-Wise, Add Party, Gaadi Rename, Split, New Day, Manual/POS)',
      fileName: 'GaadiDispatch_Mod2_Ops_V17.bas',
    },
    {
      id: 'mod3',
      label: 'Module 3 — GaadiDispatch_Mod3_Render',
      desc: 'Matrix, Merged/Individual & Row-Wise Renderers, Highlighting & 287K Pastel Colour Engine',
      fileName: 'GaadiDispatch_Mod3_Render.bas',
    },
    {
      id: 'mod4',
      label: 'Module 4 — GaadiDispatch_Mod4_Engine',
      desc: 'Shared Helpers, Archive Sync, A4 Layout Setup, Col AA / POS1717 Matcher & Macro 20 (Route-Wise FG Plan)',
      fileName: 'GaadiDispatch_Mod4_Engine.bas',
    },
  ];

  return (
    <ModalShell
      title="Excel + Working VBA Macro Kit (4 Modular Files — Zero 64KB Overflow)"
      subtitle="Split into 4 compact modules (<52 KB each) so File -> Import File (.bas) and Insert -> Module Paste both work cleanly in every Excel version"
      onClose={onClose}
      maxWidth="max-w-3xl"
    >
      <div className="space-y-4">
        {/* Primary 1-Click Complete Kit CTA */}
        <div className="p-4 bg-slate-50 border border-slate-200 rounded-lg space-y-3">
          <div className="flex flex-wrap items-center justify-between gap-3">
            <div>
              <div className="text-sm font-semibold text-slate-900">
                Download Complete Workbook + 4 Split VBA Modules
              </div>
              <p className="text-xs text-slate-600 mt-0.5">
                Excel VBA mein ek module 64KB limit cross karta tha, isliye saare 20 macros ko{' '}
                <strong>4 clean modules (Mod1, Mod2, Mod3, Mod4)</strong> mein split kar diya gaya hai.
              </p>
            </div>
            <button
              type="button"
              disabled={busy}
              onClick={() => void handleDownloadFullKit()}
              className="inline-flex items-center gap-2 px-4 py-2.5 text-xs font-semibold text-white bg-teal-700 hover:bg-teal-800 rounded-md disabled:opacity-50 whitespace-nowrap shrink-0"
            >
              <Download className="w-4 h-4" />
              {busy ? 'Preparing Kit...' : 'Download Full Kit (.xlsx + 4 .bas)'}
            </button>
          </div>

          <div className="pt-3 border-t border-slate-200 flex flex-wrap items-center gap-2">
            <button
              type="button"
              disabled={busy}
              onClick={() => void onExportWorkbook()}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md"
            >
              <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-700" />
              Workbook .xlsx Only
            </button>
            <button
              type="button"
              disabled={busy}
              onClick={() => void handleDownloadAllBasOnly()}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md"
            >
              <FileCode2 className="w-3.5 h-3.5 text-blue-700" />
              All 4 .bas Files Only
            </button>
            <button
              type="button"
              onClick={() => void handleCopyAutoSaveEvent()}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md"
            >
              {copiedAutoSave ? (
                <Check className="w-3.5 h-3.5 text-emerald-600" />
              ) : (
                <Code2 className="w-3.5 h-3.5 text-indigo-600" />
              )}
              {copiedAutoSave ? 'Auto-Save Code Copied' : 'Copy Demand_View Auto-Save Code'}
            </button>
          </div>
        </div>

        {/* Per-Module Individual Copy & .bas Download Cards */}
        <div className="border border-slate-200 rounded-lg divide-y divide-slate-200 overflow-hidden">
          <div className="px-3.5 py-2 bg-slate-100 text-[11px] font-semibold uppercase tracking-wide text-slate-700 flex items-center justify-between">
            <span>4 Clean Modules (Har ek &lt;52 KB — Import .bas ya Copy-Paste karein)</span>
            <span className="font-mono-num text-slate-500">All 4 Modules Required</span>
          </div>
          {moduleMetaList.map((meta, idx) => {
            const liveMod = pasteModules.find((m) => m.id === meta.id);
            const kbLabel = liveMod ? `~${Math.ceil(liveMod.byteSize / 1024)} KB` : 'Loading...';
            const linesLabel = liveMod ? `${liveMod.lineCount.toLocaleString()} lines` : '';
            const isCopied = copiedId === meta.id;

            return (
              <div
                key={meta.id}
                className="px-3.5 py-3 bg-white flex flex-wrap items-center justify-between gap-3"
              >
                <div className="min-w-0 flex-1">
                  <div className="flex flex-wrap items-center gap-2">
                    <span className="text-xs font-semibold text-slate-900">
                      {idx + 1}. {meta.label}
                    </span>
                    <span className="px-1.5 py-0.5 text-[10px] font-mono-num font-semibold bg-emerald-50 text-emerald-800 border border-emerald-200 rounded">
                      {kbLabel}
                      {linesLabel ? ` · ${linesLabel}` : ''}
                    </span>
                  </div>
                  <p className="text-[11px] text-slate-500 mt-0.5">{meta.desc}</p>
                </div>

                <div className="flex items-center gap-2 shrink-0">
                  <button
                    type="button"
                    disabled={busy}
                    onClick={() => void handleDownloadOneBas(meta.id)}
                    className="inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md whitespace-nowrap"
                  >
                    <Download className="w-3.5 h-3.5 text-blue-700" />
                    .bas
                  </button>
                  <button
                    type="button"
                    disabled={busy}
                    onClick={() => void handleCopyOneModule(meta.id)}
                    className="inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-semibold text-blue-800 bg-blue-50 border border-blue-200 hover:bg-blue-100 rounded-md whitespace-nowrap"
                  >
                    {isCopied ? (
                      <Check className="w-3.5 h-3.5 text-emerald-600" />
                    ) : (
                      <Copy className="w-3.5 h-3.5" />
                    )}
                    {isCopied ? `Mod ${idx + 1} Copied` : `Copy Mod ${idx + 1}`}
                  </button>
                </div>
              </div>
            );
          })}
        </div>

        {/* 4-Step Activation Guide */}
        <div className="border border-slate-200 rounded-lg overflow-hidden">
          <div className="px-3.5 py-2 bg-slate-900 text-white text-xs font-semibold">
            30-Second Setup: Excel mein 4 Modules (.xlsm) kaise chalu karein
          </div>
          <ol className="divide-y divide-slate-100 text-xs text-slate-700">
            <li className="px-3.5 py-2 flex gap-3">
              <span className="font-mono-num font-bold text-blue-700 shrink-0">1.</span>
              <span>
                Downloaded <strong>Dispatch_Demand_Workbook_V17.xlsx</strong> ko Microsoft Excel
                mein kholein aur <strong>Alt + F11</strong> dabayein.
              </span>
            </li>
            <li className="px-3.5 py-2 flex gap-3">
              <span className="font-mono-num font-bold text-blue-700 shrink-0">2.</span>
              <span>
                <strong>File → Import File…</strong> se chaaron files import karein:{' '}
                <strong className="font-mono-num">Mod1</strong>,{' '}
                <strong className="font-mono-num">Mod2</strong>,{' '}
                <strong className="font-mono-num">Mod3</strong>,{' '}
                <strong className="font-mono-num">Mod4</strong> — ya{' '}
                <strong>Insert → Module</strong> 4 baar karke har module mein{' '}
                <strong>Copy Mod 1</strong>..<strong>Copy Mod 4</strong> paste karein.
              </span>
            </li>
            <li className="px-3.5 py-2 flex gap-3">
              <span className="font-mono-num font-bold text-blue-700 shrink-0">3.</span>
              <span>
                Excel mein <strong>Alt + F8</strong> dabayein →{' '}
                <strong className="font-mono-num">Setup_Demand_System</strong> par click karke{' '}
                <strong>Run</strong> dabayein — saare <strong>20 clickable buttons</strong> aur live
                KPIs ban jayenge!
              </span>
            </li>
            <li className="px-3.5 py-2 flex gap-3">
              <span className="font-mono-num font-bold text-blue-700 shrink-0">4.</span>
              <span>
                <strong>File → Save As → Excel Macro-Enabled Workbook (.xlsm)</strong> save kar lein.
              </span>
            </li>
          </ol>
        </div>
      </div>
    </ModalShell>
  );
};

/* =========================================================
   MULTI-PC LIVE CLOUD SYNC + GOOGLE LOGIN MODAL
   ========================================================= */
interface CloudSyncModalProps {
  userEmail: string | null;
  userName: string | null;
  workspace: CloudWorkspaceInfo | null;
  syncBusy: boolean;
  quotaPausedUntilMs?: number;
  syncMode?: CloudSyncMode;
  onChangeSyncMode?: (mode: CloudSyncMode) => void;
  onClose: () => void;
  onSignInGoogle: () => Promise<void>;
  onOpenAccountLogin?: () => void;
  onSignOut: () => Promise<void>;
  onPushNow: () => Promise<void>;
  onJoinWorkspaceCode: (code: string) => Promise<void>;
}

export const CloudSyncModal: React.FC<CloudSyncModalProps> = ({
  userEmail,
  userName,
  workspace,
  syncBusy,
  quotaPausedUntilMs = 0,
  syncMode = 'SMART',
  onChangeSyncMode,
  onClose,
  onSignInGoogle,
  onOpenAccountLogin,
  onSignOut,
  onPushNow,
  onJoinWorkspaceCode,
}) => {
  const [joinInput, setJoinInput] = useState('');
  const [copiedCode, setCopiedCode] = useState(false);
  const isQuotaPaused = quotaPausedUntilMs > Date.now();

  const handleCopyCode = async () => {
    if (!workspace?.joinCode) return;
    const ok = await copyTextToClipboard(workspace.joinCode, 'Workspace Join Code');
    if (ok) {
      setCopiedCode(true);
      setTimeout(() => setCopiedCode(false), 1800);
    }
  };

  return (
    <ModalShell
      title="Multi-PC Live Cloud Sync"
      subtitle="Sync Pending Orders, Demand Archive, Unique Colours & Driver/Gate Pass details live across Office PCs & Godown devices"
      onClose={onClose}
      maxWidth="max-w-lg"
    >
      {isQuotaPaused && (
        <div className="mb-4 p-3.5 bg-amber-50 border border-amber-300 rounded-lg space-y-1.5 text-xs text-amber-900">
          <div className="flex items-center gap-2 font-semibold text-amber-950">
            <AlertTriangle className="w-4 h-4 text-amber-700 shrink-0" />
            Cloud Daily Write Quota Reached (Auto-Sync Paused)
          </div>
          <p className="leading-relaxed text-amber-900">
            Firestore free tier daily write units limit ho chuke hain. Aapka sara kaam is browser
            me safely save ho raha hai. Auto-sync agle daily reset (midnight Pacific /{' '}
            <span className="font-semibold">
              {new Date(quotaPausedUntilMs).toLocaleTimeString([], {
                hour: '2-digit',
                minute: '2-digit',
              })}
            </span>{' '}
            local) par resume hoga, ya turant upgrade ke liye link khol kar &ldquo;Sync Now&rdquo;
            dabayein:
          </p>
          <div className="flex flex-wrap items-center gap-x-4 gap-y-1 pt-0.5">
            <a
              href={FIRESTORE_QUOTA_UPGRADE_URL}
              target="_blank"
              rel="noopener noreferrer"
              className="inline-block font-semibold text-blue-800 underline hover:text-blue-950 break-all"
            >
              Open Firebase Console Database Upgrade Dialog
            </a>
            <a
              href="https://firebase.google.com/pricing#cloud-firestore"
              target="_blank"
              rel="noopener noreferrer"
              className="inline-block font-medium text-amber-900 underline hover:text-amber-950"
            >
              Firestore Enterprise Spark Plan Limits
            </a>
          </div>
        </div>
      )}
      {!userEmail ? (
        <div className="space-y-4">
          <div className="p-4 bg-slate-50 border border-slate-200 rounded-lg space-y-2 text-xs text-slate-700 leading-relaxed">
            <div className="flex items-center gap-2 font-semibold text-slate-900 text-sm">
              <Cloud className="w-4 h-4 text-blue-700" />
              Connect Your Dispatch Desk to Cloud
            </div>
            <p>
              Sign in with Google or Email/Password to automatically back up your workspace in real time. Log in with
              the same account on another PC, or share your Workspace Join Code with a
              colleague so multiple operators can work together live.
            </p>
            <p className="text-slate-500">
              Without sign-in, your data stays safely stored locally in this browser.
            </p>
          </div>

          <div className="flex flex-wrap items-center justify-end gap-2">
            <button
              type="button"
              onClick={onClose}
              className="px-4 py-2 text-xs font-medium text-slate-700 border border-slate-300 rounded-md hover:bg-slate-50"
            >
              Stay Offline
            </button>
            {onOpenAccountLogin && (
              <button
                type="button"
                onClick={() => {
                  onClose();
                  onOpenAccountLogin();
                }}
                className="px-4 py-2 text-xs font-semibold text-slate-800 bg-white border border-slate-300 hover:bg-slate-100 rounded-md"
              >
                Email / New User / Forgot
              </button>
            )}
            <button
              type="button"
              disabled={syncBusy}
              onClick={() => void onSignInGoogle()}
              className="inline-flex items-center gap-2 px-4 py-2 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md disabled:opacity-50"
            >
              <LogIn className="w-3.5 h-3.5" />
              {syncBusy ? 'Connecting...' : 'Sign in with Google'}
            </button>
          </div>
        </div>
      ) : (
        <div className="space-y-4">
          {/* Account & Active Workspace Card */}
          <div className="p-4 bg-slate-50 border border-slate-200 rounded-lg space-y-3 text-xs">
            <div className="flex items-center justify-between gap-3">
              <div className="min-w-0">
                <div className="font-semibold text-slate-900 text-sm truncate">
                  {userName || userEmail}
                </div>
                <div className="text-slate-500 truncate">{userEmail}</div>
              </div>
              <button
                type="button"
                disabled={syncBusy}
                onClick={() => void onSignOut()}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-100 rounded-md shrink-0"
              >
                <LogOut className="w-3.5 h-3.5" />
                Sign Out
              </button>
            </div>

            {workspace && (
              <div className="pt-3 border-t border-slate-200 space-y-2.5">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <div>
                    <div className="text-[11px] text-slate-500">Active Cloud Workspace</div>
                    <div className="font-semibold text-slate-900">{workspace.name}</div>
                  </div>
                  <div className="inline-flex items-center gap-1.5 text-slate-600 font-mono-num">
                    <Users className="w-3.5 h-3.5 text-blue-700" />
                    {workspace.memberCount} linked account{workspace.memberCount === 1 ? '' : 's'}
                  </div>
                </div>

                {/* Team Share Join Code */}
                <div className="p-3 bg-white border border-slate-200 rounded-md flex flex-wrap items-center justify-between gap-2">
                  <div>
                    <div className="text-[11px] text-slate-500">
                      Team Join Code (enter on PC #2 to sync live)
                    </div>
                    <div className="font-mono-num text-sm font-bold text-blue-800 tracking-wide mt-0.5">
                      {workspace.joinCode}
                    </div>
                  </div>
                  <button
                    type="button"
                    onClick={() => void handleCopyCode()}
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-slate-50 border border-slate-300 hover:bg-slate-100 rounded-md"
                  >
                    {copiedCode ? (
                      <Check className="w-3.5 h-3.5 text-emerald-600" />
                    ) : (
                      <Copy className="w-3.5 h-3.5" />
                    )}
                    {copiedCode ? 'Copied' : 'Copy Code'}
                  </button>
                </div>

                <div className="flex flex-wrap items-center justify-between gap-2 text-[11px] text-slate-500">
                  <span>
                    Last synced by <strong>{workspace.lastSyncedBy || 'You'}</strong> ·{' '}
                    {formatDisplayDateTime(workspace.updatedAtIso)}
                  </span>
                  <button
                    type="button"
                    disabled={syncBusy}
                    onClick={() => void onPushNow()}
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-emerald-700 hover:bg-emerald-800 rounded-md disabled:opacity-50"
                  >
                    <RefreshCw className={`w-3.5 h-3.5 ${syncBusy ? 'animate-spin' : ''}`} />
                    {syncBusy ? 'Syncing...' : 'Sync Now'}
                  </button>
                </div>

                {onChangeSyncMode && (
                  <div className="pt-2.5 border-t border-slate-200 space-y-1.5">
                    <div className="flex items-center justify-between gap-2">
                      <span className="text-[11px] font-semibold text-slate-700">
                        Cloud Write Quota Mode
                      </span>
                      <span className="text-[10px] text-slate-500">
                        {syncMode === 'SMART'
                          ? 'Batched (25s · saves 85% writes)'
                          : syncMode === 'MANUAL'
                          ? 'Zero auto writes (Sync Now only)'
                          : 'Live 6s full mirror'}
                      </span>
                    </div>
                    <div className="grid grid-cols-3 gap-1.5">
                      {(
                        [
                          { id: 'SMART', label: 'Smart Saver', hint: 'Recommended' },
                          { id: 'FULL', label: 'Full Live', hint: 'Heavy writes' },
                          { id: 'MANUAL', label: 'Manual Only', hint: 'Zero auto' },
                        ] as const
                      ).map((opt) => {
                        const active = syncMode === opt.id;
                        return (
                          <button
                            key={opt.id}
                            type="button"
                            onClick={() => onChangeSyncMode(opt.id)}
                            className={`px-2 py-1.5 rounded-md border text-left transition ${
                              active
                                ? 'bg-blue-50 border-blue-600 text-blue-900'
                                : 'bg-white border-slate-300 text-slate-700 hover:bg-slate-50'
                            }`}
                          >
                            <div className="text-[11px] font-semibold leading-tight">
                              {opt.label}
                            </div>
                            <div className="text-[10px] opacity-75">{opt.hint}</div>
                          </button>
                        );
                      })}
                    </div>
                  </div>
                )}
              </div>
            )}
          </div>

          {/* Join Another PC's Team Workspace */}
          <form
            className="p-4 bg-white border border-slate-200 rounded-lg space-y-2.5"
            onSubmit={(e) => {
              e.preventDefault();
              if (!joinInput.trim()) return;
              void onJoinWorkspaceCode(joinInput.trim()).then(() => setJoinInput(''));
            }}
          >
            <div className="text-xs font-semibold text-slate-900">
              Join Another PC&apos;s Workspace
            </div>
            <p className="text-[11px] text-slate-500">
              Enter the Join Code shown on your Office / Dispatch PC to connect this computer to the
              same live dispatch sheet.
            </p>
            <div className="flex items-center gap-2">
              <input
                type="text"
                value={joinInput}
                onChange={(e) => setJoinInput(e.target.value.toUpperCase())}
                placeholder="e.g. GD-7K4M9P"
                className="flex-1 px-3 py-2 text-xs font-mono-num uppercase border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
              />
              <button
                type="submit"
                disabled={syncBusy || !joinInput.trim()}
                className="px-4 py-2 text-xs font-semibold text-white bg-slate-900 hover:bg-slate-800 rounded-md disabled:opacity-45 whitespace-nowrap"
              >
                Join Workspace
              </button>
            </div>
          </form>
        </div>
      )}
    </ModalShell>
  );
};
