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
  FileArchive,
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
import { inspectBrowserStorageHealth } from '../utils/localDbStorage';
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
  formatDisplayDate,
  formatDisplayDateTime,
  getDistinctDemandSummaries,
  localDateIso,
  normalizeDateIso,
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

  const selectedSummary = useMemo(
    () => summaries.find((s) => s.demandId === selectedId),
    [summaries, selectedId]
  );
  const hasExistingObd = Boolean(
    selectedSummary &&
      (selectedSummary.sapObdNo?.trim() ||
        /SAP\s*PUNCHED|BILLED/i.test(selectedSummary.status || ''))
  );

  const handleSelectChange = (newId: string) => {
    setSelectedId(newId);
    const match = summaries.find((s) => s.demandId === newId);
    setObdNo(match?.sapObdNo || '');
  };

  return (
    <ModalShell
      title="9. Mark SAP OBD / Billing Punched"
      subtitle="Update archive status to SAP Punched, or clear a cancelled OBD to auto-activate Re-OBD"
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
                [{s.colorCode}] {s.vehicleNo} — {s.demandId} (Qty {s.totalQty}
                {s.sapObdNo ? ` · OBD ${s.sapObdNo}` : ''})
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

        <div className="flex flex-wrap items-center justify-between gap-2 pt-2">
          <div>
            {hasExistingObd && (
              <button
                type="button"
                onClick={() => {
                  if (!selectedId) return;
                  onConfirm(selectedId, '__CLEAR_OBD__');
                  onClose();
                }}
                className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-semibold text-amber-800 bg-amber-50 border border-amber-300 hover:bg-amber-100 rounded-md"
                title="Clear punched OBD (if cancelled in SAP) and activate Re-OBD in bot"
              >
                <RotateCcw className="w-3.5 h-3.5" />
                Cancel / Clear OBD (Re-OBD)
              </button>
            )}
          </div>
          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={onClose}
              className="px-4 py-2 text-xs font-medium text-slate-700 border border-slate-300 rounded-md hover:bg-slate-50"
            >
              Close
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
  onLoadBackupSafe?: (snapshot: ArchiveBackupSnapshot) => void;
  onMergeBackup?: (snapshot: ArchiveBackupSnapshot, dateIso?: string) => void;
  onInspectBackup?: (snapshot: ArchiveBackupSnapshot) => void;
  onInspectBackupFileReadOnly?: () => void;
  onDownloadBackupExcel: (snapshot: ArchiveBackupSnapshot) => void;
  onStartNewDay: () => void;
  onClearPastDatesOnly?: () => void;
  onMonthEndPruneArchive?: (daysOld: number) => void;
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
  onLoadBackupSafe,
  onMergeBackup,
  onInspectBackup,
  onInspectBackupFileReadOnly,
  onDownloadBackupExcel,
  onStartNewDay,
  onClearPastDatesOnly,
  onMonthEndPruneArchive,
  onHardResetAll,
}) => {
  const todayIso = localDateIso();
  const storageHealth = useMemo(() => inspectBrowserStorageHealth(), [backups.length, archiveCount]);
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
            {onInspectBackupFileReadOnly && (
              <button
                type="button"
                onClick={onInspectBackupFileReadOnly}
                title="Aaj ka planning bina badle koi bhi purani .xlsx ya .json backup file sirf Read-Only mode mein dekhein"
                className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-semibold text-indigo-900 bg-indigo-50 border border-indigo-300 hover:bg-indigo-100 rounded-md whitespace-nowrap"
              >
                <Eye className="w-3.5 h-3.5" />
                Peek File Read-Only (.xlsx/.json)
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
          <div className="min-w-0 flex-1">
            <div className="text-xs font-semibold text-amber-950">
              18. Start New Dispatch Day / Flexible Date Cleanup
            </div>
            <div className="text-[11px] text-amber-900/80 mt-0.5">
              Pehle snapshot + colour .xlsx backup download hoga. &ldquo;Clear Past Dates Only&rdquo; se aaj aur kal (Next-Day) ki planned qty bilkul safe rahegi — sirf purani dates clear hongi.
            </div>
          </div>
          <div className="flex flex-wrap items-center gap-2 shrink-0">
            {onClearPastDatesOnly && (
              <button
                type="button"
                disabled={archiveCount === 0}
                onClick={() => {
                  onClose();
                  onClearPastDatesOnly();
                }}
                title="Backup banakar sirf purani (past) dates archive se hatayein — Today & Future planned qty safe rahegi"
                className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-semibold text-amber-950 bg-white border border-amber-400 hover:bg-amber-100 rounded-md disabled:opacity-45 whitespace-nowrap"
              >
                <RotateCcw className="w-3.5 h-3.5 text-amber-700" />
                Clear Past Dates Only
              </button>
            )}
            <button
              type="button"
              disabled={archiveCount === 0}
              onClick={() => {
                onClose();
                onStartNewDay();
              }}
              className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold text-white bg-amber-700 hover:bg-amber-800 rounded-md disabled:opacity-45 whitespace-nowrap"
            >
              <Sunrise className="w-3.5 h-3.5" />
              Start New Day (All)
            </button>
          </div>
        </div>

        {/* Browser Storage Health (IndexedDB + 5MB Quota Guard) & Month-End Cleanup */}
        <div className="p-3.5 bg-slate-50 border border-slate-200 rounded-md space-y-2.5">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div className="text-xs font-semibold text-slate-900">
              Storage Health &amp; Month-End Archive Cleanup
            </div>
            <div className="text-[11px] font-mono-num text-slate-600">
              localStorage: {(storageHealth.localStorageUsedBytes / 1024).toFixed(0)} KB / 5,120 KB ({storageHealth.localStoragePct}%)
              {storageHealth.indexedDbAvailable ? ' · IndexedDB Active' : ''}
            </div>
          </div>
          <div className="w-full h-2 bg-slate-200 rounded-full overflow-hidden">
            <div
              className={`h-full transition-all ${
                storageHealth.localStoragePct >= 80
                  ? 'bg-red-600'
                  : storageHealth.localStoragePct >= 55
                  ? 'bg-amber-500'
                  : 'bg-emerald-600'
              }`}
              style={{ width: `${storageHealth.localStoragePct}%` }}
            />
          </div>
          {onMonthEndPruneArchive && (
            <div className="flex flex-wrap items-center justify-between gap-2 pt-1">
              <span className="text-[11px] text-slate-600">
                Pehle Excel backup download karke purani archived demands archive se trim karein taaki app fast rahe.
              </span>
              <div className="flex flex-wrap items-center gap-1.5 shrink-0">
                <button
                  type="button"
                  disabled={archiveCount === 0}
                  onClick={() => onMonthEndPruneArchive(15)}
                  className="px-2.5 py-1.5 text-[11px] font-semibold text-slate-800 bg-white border border-slate-300 hover:bg-slate-100 rounded disabled:opacity-45 whitespace-nowrap"
                >
                  Export &amp; Trim &gt;15 Days
                </button>
                <button
                  type="button"
                  disabled={archiveCount === 0}
                  onClick={() => onMonthEndPruneArchive(30)}
                  className="px-2.5 py-1.5 text-[11px] font-semibold text-indigo-900 bg-indigo-50 border border-indigo-300 hover:bg-indigo-100 rounded disabled:opacity-45 whitespace-nowrap"
                >
                  Export &amp; Trim &gt;30 Days
                </button>
              </div>
            </div>
          )}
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
          <div className="border border-slate-200 rounded-md divide-y divide-slate-200 max-h-80 overflow-y-auto">
            {backups.map((bkp) => {
              const dateStats = new Map<string, { demands: Set<string>; bags: number }>();
              for (const rec of bkp.records) {
                const iso = normalizeDateIso(rec.dateTime) || todayIso;
                const entry = dateStats.get(iso) || { demands: new Set<string>(), bags: 0 };
                if (rec.demandId) entry.demands.add(rec.demandId);
                entry.bags += Number(rec.qty) || 0;
                dateStats.set(iso, entry);
              }
              const dateChips = Array.from(dateStats.entries()).sort((a, b) =>
                b[0].localeCompare(a[0])
              );
              return (
                <div
                  key={bkp.id}
                  className="px-3.5 py-2.5 space-y-2 text-xs"
                >
                  <div className="flex flex-wrap items-center justify-between gap-3">
                    <div>
                      <div className="font-mono-num font-semibold text-slate-900">{bkp.name}</div>
                      <div className="text-slate-500 mt-0.5">
                        {formatDisplayDateTime(bkp.createdAt)} · {bkp.demandCount} demands ·{' '}
                        {bkp.recordCount} rows
                      </div>
                    </div>
                    <div className="flex flex-wrap items-center gap-1.5 shrink-0">
                      {onLoadBackupSafe && (
                        <button
                          type="button"
                          onClick={() => {
                            onLoadBackupSafe(bkp);
                            onClose();
                          }}
                          title="Aaj ka planning pehle Auto-Safe backup mein save karke is date ko Edit & Plan mode mein kholein — upar 'Wapas Today' se kabhi bhi return kar sakte hain"
                          className="inline-flex items-center gap-1 px-2.5 py-1.5 font-semibold text-amber-950 border border-amber-300 bg-amber-50 rounded hover:bg-amber-100"
                        >
                          <RotateCcw className="w-3.5 h-3.5 text-amber-700" />
                          Load Date (Today Safe)
                        </button>
                      )}
                      {onInspectBackup && (
                        <button
                          type="button"
                          onClick={() => {
                            onInspectBackup(bkp);
                            onClose();
                          }}
                          title="Aaj ka planning bina touch kiye aur bina double backup banaye sirf read-only dekhein"
                          className="inline-flex items-center gap-1 px-2.5 py-1.5 font-semibold text-indigo-900 border border-indigo-300 bg-indigo-50 rounded hover:bg-indigo-100"
                        >
                          <Eye className="w-3.5 h-3.5" />
                          Inspect
                        </button>
                      )}
                      <button
                        type="button"
                        onClick={() => onDownloadBackupExcel(bkp)}
                        className="inline-flex items-center gap-1 px-2.5 py-1.5 font-medium text-slate-700 border border-slate-300 rounded hover:bg-slate-50"
                      >
                        <Download className="w-3.5 h-3.5" />
                        .xlsx
                      </button>
                      {onMergeBackup && (
                        <button
                          type="button"
                          onClick={() => {
                            onMergeBackup(bkp);
                            onClose();
                          }}
                          title="Chalu aaj / kal ke archive ko bina delete kiye is backup ke missing demands safe merge karein"
                          className="inline-flex items-center gap-1 px-2.5 py-1.5 font-semibold text-emerald-800 border border-emerald-300 bg-emerald-50 rounded hover:bg-emerald-100"
                        >
                          <Layers className="w-3.5 h-3.5" />
                          Merge Safely
                        </button>
                      )}
                      <button
                        type="button"
                        onClick={() => {
                          onRestoreBackup(bkp);
                          onClose();
                        }}
                        title="Aaj ka Archive auto-save rakh kar is backup ko active workspace mein load karein"
                        className="inline-flex items-center gap-1 px-2.5 py-1.5 font-medium text-blue-700 border border-blue-200 bg-blue-50 rounded hover:bg-blue-100"
                      >
                        <RotateCcw className="w-3.5 h-3.5" />
                        {onMergeBackup ? 'Load (Saves Today)' : 'Restore'}
                      </button>
                    </div>
                  </div>
                  {onMergeBackup && dateChips.length > 0 && (
                    <div className="flex flex-wrap items-center gap-1.5 pt-1 border-t border-slate-100 text-[10.5px]">
                      <span className="text-slate-500 font-medium">Date-wise safe merge:</span>
                      {dateChips.map(([iso, st]) => (
                        <button
                          key={iso}
                          type="button"
                          onClick={() => {
                            onMergeBackup(bkp, iso);
                            onClose();
                          }}
                          title={`Sirf ${formatDisplayDate(iso)} ke ${st.demands.size} demand(s) bina active data hataye merge karein`}
                          className="px-2 py-0.5 rounded bg-slate-100 hover:bg-emerald-100 text-slate-800 hover:text-emerald-950 border border-slate-300 hover:border-emerald-300 font-mono-num font-semibold transition-colors"
                        >
                          + Merge {formatDisplayDate(iso)} ({st.demands.size} · {st.bags}b)
                        </button>
                      ))}
                    </div>
                  )}
                </div>
              );
            })}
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
  onDownloadOfflineExcelSoftwareZip?: () => Promise<void>;
  onDownloadExactOfflineHtml?: () => Promise<void>;
  onNotify: (type: 'success' | 'error' | 'info', title: string, message: string) => void;
}

export const ExcelMacroExportModal: React.FC<ExcelMacroExportModalProps> = ({
  onClose,
  onExportWorkbook,
  onDownloadOfflineExcelSoftwareZip,
  onDownloadExactOfflineHtml,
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

  const handleDownloadOfflineSoftwareZip = async () => {
    if (!onDownloadOfflineExcelSoftwareZip) return;
    setBusy(true);
    try {
      await onDownloadOfflineExcelSoftwareZip();
    } catch (err) {
      onNotify(
        'error',
        'Offline Excel Kit Failed',
        err instanceof Error ? err.message : 'Unable to build Offline Excel Software ZIP.'
      );
    } finally {
      setBusy(false);
    }
  };

  const handleDownloadDittoHtml = async () => {
    if (!onDownloadExactOfflineHtml) return;
    setBusy(true);
    try {
      await onDownloadExactOfflineHtml();
    } catch (err) {
      onNotify(
        'error',
        'Offline App HTML Failed',
        err instanceof Error ? err.message : 'Unable to export standalone offline HTML app.'
      );
    } finally {
      setBusy(false);
    }
  };

  const handleDownloadFullKit = async () => {
    setBusy(true);
    try {
      await onExportWorkbook();
      await new Promise((r) => setTimeout(r, 300));
      const suite = await downloadAllSplitV17VbaBasFiles();
      onNotify(
        'success',
        'Excel + 5 VBA Modules Downloaded',
        `Downloaded 25+ sheet .xlsx workbook + 5 clean .bas modules (${suite.modules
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
        'All 8 VBA Modules (.bas) Downloaded',
        'Mod1 se Mod8 tak sabhi 8 .bas files download ho gayi hain (har ek <64 KB, Excel VBA Import File ke liye 100% safe).'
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
      desc: 'Setup_Demand_System (25 clickable buttons) + Macros 1–4 & 11 (Col AA / POS1717 ready)',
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
      desc: 'Renderers, 287K Pastel Colours, Excel 7-Tab Ribbon & Macros 21–25 (VL06O Reco, Freight & MIS, Grid Auto-Fit Flex)',
      fileName: 'GaadiDispatch_Mod3_Render.bas',
    },
    {
      id: 'mod4',
      label: 'Module 4 — GaadiDispatch_Mod4_Engine',
      desc: 'Shared Helpers, Archive Sync, A4 Layout Setup, Col AA / POS1717 Matcher & Macro 20 (Route-Wise FG Plan)',
      fileName: 'GaadiDispatch_Mod4_Engine.bas',
    },
    {
      id: 'mod5',
      label: 'Module 5 — GaadiDispatch_Mod5_Matrix',
      desc: '3-Mode Standalone App Shell (Hidden Excel Ribbon/Tabs + SAP Fiori Horizon + F8 Mode + F9 T-Code Search) + Live Agency × SKU Matrix',
      fileName: 'GaadiDispatch_Mod5_Matrix.bas',
    },
    {
      id: 'mod6',
      label: 'Module 6 — GaadiDispatch_Mod6_AppParity',
      desc: 'Fast VBA Speed Engine, Cancel-Safe InputBoxes, 1-Line Express [Ctrl+E], Agency-Wise Short Check, Smart Party Finder, Truck/HOLD Picker & Route FG Plan',
      fileName: 'GaadiDispatch_Mod6_AppParity.bas',
    },
    {
      id: 'mod7',
      label: 'Module 7 — GaadiDispatch_Mod7_DittoShell',
      desc: '100% Ditto Dark Sidebar (Desk Switcher + Role Preset + All 22 Sheets + 16 Utilities), Row-4 Date Workspace Bar, Draft 1/2/3 & 3-Tier Child Nav',
      fileName: 'GaadiDispatch_Mod7_DittoShell.bas',
    },
    {
      id: 'mod8',
      label: 'Module 8 — GaadiDispatch_Mod8_Tools',
      desc: 'Quick Search [Ctrl+K], Popup [F4], WhatsApp Parser [Alt+W], Bulk 50-Truck Pad, Skipped Finder, Daily Audit, Challan Print, EOD Wizard & Supervisor PIN Guard',
      fileName: 'GaadiDispatch_Mod8_Tools.bas',
    },
  ];

  return (
    <ModalShell
      title="Offline Excel Software + Exact Ditto Offline App (.xlsm & .html)"
      subtitle="22+ live-formula sheets + 45+ clickable VBA macros in 8 clean modules (<64 KB each) — Full 100% Web-App Ditto Sidebar, Date Workspace, Draft 1/2/3, Audit, Challan, EOD & SAP Fiori (F8/F9)"
      onClose={onClose}
      maxWidth="max-w-3xl"
    >
      <div className="space-y-4">
        {/* 1-Click Complete Offline Excel Software (.xlsm Builder ZIP) */}
        {onDownloadOfflineExcelSoftwareZip && (
          <div className="p-4 bg-emerald-50/90 border border-emerald-300 rounded-lg space-y-2.5">
            <div className="flex flex-wrap items-center justify-between gap-3">
              <div className="min-w-0 flex-1">
                <div className="flex flex-wrap items-center gap-2">
                  <span className="px-2 py-0.5 text-[10px] font-bold uppercase tracking-wide bg-emerald-700 text-white rounded">
                    1-Click 3-Mode Excel App (.xlsm)
                  </span>
                  <span className="text-sm font-semibold text-emerald-950">
                    Complete Offline Excel Software Kit (.zip)
                  </span>
                </div>
                <p className="text-xs text-emerald-900/90 mt-1 leading-relaxed">
                  Unzip karke <strong>LAUNCH_EXCEL_SOFTWARE.bat</strong> chalayein — Excel Ribbon,
                  Formula Bar, Status Bar, Headings &amp; Sheet Tabs chhup kar bilkul Standalone
                  Software jaisi khulegi (<strong>Standard App</strong> +{' '}
                  <strong>SAP Fiori Horizon [F8]</strong> + <strong>T-Code Search [F9]</strong> +{' '}
                  <strong>Excel View [Ctrl+Shift+E]</strong>), har sheet par floating Home/T-Code
                  buttons ke saath!
                </p>
              </div>
              <button
                type="button"
                disabled={busy}
                onClick={() => void handleDownloadOfflineSoftwareZip()}
                className="inline-flex items-center gap-2 px-4 py-2.5 text-xs font-semibold text-white bg-emerald-700 hover:bg-emerald-800 rounded-md shadow-xs disabled:opacity-50 whitespace-nowrap shrink-0"
              >
                <FileArchive className="w-4 h-4" />
                {busy ? 'Building ZIP...' : 'Download Offline Excel Software (.zip)'}
              </button>
            </div>
          </div>
        )}

        {/* Exact Ditto Standalone Web-App Copy (.html) */}
        {onDownloadExactOfflineHtml && (
          <div className="p-4 bg-indigo-50/85 border border-indigo-200 rounded-lg flex flex-wrap items-center justify-between gap-3">
            <div className="min-w-0 flex-1">
              <div className="flex flex-wrap items-center gap-2">
                <span className="px-2 py-0.5 text-[10px] font-bold uppercase tracking-wide bg-indigo-700 text-white rounded">
                  100% Same App Copy (Zero Internet)
                </span>
                <span className="text-sm font-semibold text-indigo-950">
                  Exact Ditto Offline Standalone App (.html)
                </span>
              </div>
              <p className="text-xs text-indigo-900/90 mt-1 leading-relaxed">
                Agar aap chahte hain ki offline file bilkul 100% isi web app jaisi (same UI,
                all 22 sheets, SAP Horizon Mode, Excel Mode, T-Code Search <code>/</code> &amp;{' '}
                <code>F9</code>, PDF/QR/Print, saved data sahit) chale bina Excel ki limitations ke
                — is ek <strong>.html</strong> file ko Chrome/Edge me double-click karke chalayein!
              </p>
            </div>
            <button
              type="button"
              disabled={busy}
              onClick={() => void handleDownloadDittoHtml()}
              className="inline-flex items-center gap-2 px-4 py-2.5 text-xs font-semibold text-white bg-indigo-700 hover:bg-indigo-800 rounded-md shadow-xs disabled:opacity-50 whitespace-nowrap shrink-0"
            >
              <Layers className="w-4 h-4" />
              Download Ditto App (.html)
            </button>
          </div>
        )}

        {/* Primary 1-Click Separate Files CTA */}
        <div className="p-4 bg-slate-50 border border-slate-200 rounded-lg space-y-3">
          <div className="flex flex-wrap items-center justify-between gap-3">
            <div>
              <div className="text-sm font-semibold text-slate-900">
                Download Full 22+ Sheet Workbook + 8 Split VBA Modules (Manual Import)
              </div>
              <p className="text-xs text-slate-600 mt-0.5">
                Excel VBA mein ek module 64KB limit cross karta tha, isliye saare{' '}
                <strong>45+ macros</strong> ko <strong>8 clean modules (Mod1–Mod8)</strong> mein
                split kiya gaya hai — 100% Ditto Sidebar, Desk Mode (Billing/Godown/Gate), Date
                Workspace &amp; Drafts 1–3, Audit/Challan/EOD, Cancel-Safe InputBoxes aur SAP
                Fiori Horizon shell ke saath.
              </p>
            </div>
            <button
              type="button"
              disabled={busy}
              onClick={() => void handleDownloadFullKit()}
              className="inline-flex items-center gap-2 px-4 py-2.5 text-xs font-semibold text-white bg-teal-700 hover:bg-teal-800 rounded-md disabled:opacity-50 whitespace-nowrap shrink-0"
            >
              <Download className="w-4 h-4" />
              {busy ? 'Preparing Kit...' : 'Download Separate (.xlsx + 8 .bas)'}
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
              22+ Sheet Workbook (.xlsx) Only
            </button>
            <button
              type="button"
              disabled={busy}
              onClick={() => void handleDownloadAllBasOnly()}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md"
            >
              <FileCode2 className="w-3.5 h-3.5 text-blue-700" />
              All 8 .bas Files Only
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
            <span>8 Clean Modules (Har ek &lt;64 KB — Import .bas ya Copy-Paste karein)</span>
            <span className="font-mono-num text-slate-500">45+ Macros Total</span>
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

        {/* Setup Activation Guide */}
        <div className="border border-slate-200 rounded-lg overflow-hidden">
          <div className="px-3.5 py-2 bg-slate-900 text-white text-xs font-semibold">
            1-Click Auto .xlsm Launcher OR Manual Alt+F11 Setup
          </div>
          <ol className="divide-y divide-slate-100 text-xs text-slate-700">
            <li className="px-3.5 py-2 flex gap-3">
              <span className="font-mono-num font-bold text-emerald-700 shrink-0">A.</span>
              <span>
                <strong>Auto .xlsm Method (Sabse Aasan):</strong>{' '}
                <strong>Offline Excel Software (.zip)</strong> download &amp; extract karke{' '}
                <strong className="font-mono-num">LAUNCH_EXCEL_SOFTWARE.bat</strong> par
                double-click karein. (First time Excel Trust Center mein{' '}
                <em>Trust access to the VBA project object model</em> tick kar dein.)
              </span>
            </li>
            <li className="px-3.5 py-2 flex gap-3">
              <span className="font-mono-num font-bold text-blue-700 shrink-0">1.</span>
              <span>
                <strong>Manual Method:</strong> Downloaded{' '}
                <strong>Dispatch_Demand_Workbook_V18.xlsx</strong> ko Excel mein kholein aur{' '}
                <strong>Alt + F11</strong> dabayein.
              </span>
            </li>
            <li className="px-3.5 py-2 flex gap-3">
              <span className="font-mono-num font-bold text-blue-700 shrink-0">2.</span>
              <span>
                <strong>File → Import File…</strong> se aathon files import karein:{' '}
                <strong className="font-mono-num">Mod1</strong> se{' '}
                <strong className="font-mono-num">Mod8</strong> — aur{' '}
                <strong>ThisWorkbook</strong> mein <em>ThisWorkbook_AppMode_Event.txt</em> paste
                karein taaki Excel chrome auto-hide &amp;{' '}
                <strong>Ctrl+Enter / F4 / Ctrl+K / Alt+W / F8 / F9</strong> shortcuts chalein.
              </span>
            </li>
            <li className="px-3.5 py-2 flex gap-3">
              <span className="font-mono-num font-bold text-blue-700 shrink-0">3.</span>
              <span>
                <strong>Alt + F8</strong> dabayein →{' '}
                <strong className="font-mono-num">Setup_Demand_System</strong> Run karein — saare{' '}
                <strong>45+ macros, 22-Sheet Sidebar, Date Workspace, Drafts &amp; SAP Fiori (F8/F9)</strong>{' '}
                live ho jayenge, phir <strong>Save As .xlsm</strong> karein!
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
  onPullNow?: () => Promise<void>;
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
  onPullNow,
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
              the same account on another PC/Phone, or share your Workspace Join Code with a
              colleague so multiple operators can work together live.
            </p>
            <p className="text-blue-900 bg-blue-50 border border-blue-200 rounded px-2.5 py-1.5">
              <b>Android Phone / APK User Tip:</b> Phone APK me Google Popup ki jagah{' '}
              <b>Email / New User / Forgot</b> button se wahi Email ID sign in karein, fir neeche PC ka{' '}
              <b>Join Code</b> daal kar 1-tap me live SAP data pull karein.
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
                  <div className="flex flex-wrap items-center gap-1.5">
                    {onPullNow && (
                      <button
                        type="button"
                        disabled={syncBusy}
                        onClick={() => void onPullNow()}
                        className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md disabled:opacity-50"
                        title="PC se Cloud par save latest Pending, FG Stock aur Demands seedha Phone par pull karein"
                      >
                        <Download className="w-3.5 h-3.5" />
                        {syncBusy ? 'Pulling...' : 'Pull from PC'}
                      </button>
                    )}
                    <button
                      type="button"
                      disabled={syncBusy}
                      onClick={() => void onPushNow()}
                      className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-emerald-700 hover:bg-emerald-800 rounded-md disabled:opacity-50"
                    >
                      <RefreshCw className={`w-3.5 h-3.5 ${syncBusy ? 'animate-spin' : ''}`} />
                      {syncBusy ? 'Syncing...' : 'Push / Sync Now'}
                    </button>
                  </div>
                </div>

                {onChangeSyncMode && (
                  <div className="pt-2.5 border-t border-slate-200 space-y-1.5">
                    <div className="flex items-center justify-between gap-2">
                      <span className="text-[11px] font-semibold text-slate-700">
                        Cloud Auto-Sync Mode
                      </span>
                      <span className="text-[10px] text-slate-500">
                        {syncMode === 'SMART'
                          ? 'Batched (25s · saves 85% writes)'
                          : syncMode === 'MANUAL'
                          ? 'Auto-Sync OFF (saved across refresh)'
                          : 'Live 6s full mirror'}
                      </span>
                    </div>
                    <div className="grid grid-cols-3 gap-1.5">
                      {(
                        [
                          { id: 'SMART', label: 'Smart Saver', hint: 'Recommended' },
                          { id: 'FULL', label: 'Full Live', hint: 'Heavy writes' },
                          { id: 'MANUAL', label: 'Sync OFF', hint: 'Manual only' },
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
                                ? opt.id === 'MANUAL'
                                  ? 'bg-amber-50 border-amber-600 text-amber-950'
                                  : 'bg-blue-50 border-blue-600 text-blue-900'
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
                    {syncMode === 'MANUAL' && (
                      <div className="px-2.5 py-1.5 rounded bg-amber-50 border border-amber-200 text-[11px] text-amber-950">
                        Auto Cloud Sync <b>OFF</b> hai (page / app refresh par bhi OFF rahega). Jab sync karna ho tab upar <b>Sync Now</b> dabayein.
                      </div>
                    )}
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
