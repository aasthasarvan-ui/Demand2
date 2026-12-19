import React, { useState } from 'react';
import {
  CheckCircle2,
  Download,
  FileArchive,
  FileCode2,
  FileSpreadsheet,
  FolderOpen,
  HardDrive,
  Laptop,
  PackageCheck,
  X,
} from 'lucide-react';

interface OfflinePortableModalProps {
  open: boolean;
  pendingCount: number;
  archiveCount: number;
  busyAction: string | null;
  onClose: () => void;
  onDownloadOfflineHtml: (includeData: boolean) => void;
  onDownloadWindowsPortableKit: (includeData: boolean) => void;
  onDownloadExeBuilderKit: (includeData: boolean) => void;
  onDownloadOfflineExcelSoftwareZip?: () => void;
}

export const OfflinePortableModal: React.FC<OfflinePortableModalProps> = ({
  open,
  pendingCount,
  archiveCount,
  busyAction,
  onClose,
  onDownloadOfflineHtml,
  onDownloadWindowsPortableKit,
  onDownloadExeBuilderKit,
  onDownloadOfflineExcelSoftwareZip,
}) => {
  const [includeCurrentData, setIncludeCurrentData] = useState(true);

  if (!open) return null;

  const isBusy = Boolean(busyAction);

  return (
    <div className="no-print fixed inset-0 z-50 bg-slate-900/60 backdrop-blur-[1px] flex items-center justify-center p-3 sm:p-5">
      <div className="bg-white border border-slate-200 rounded-xl shadow-2xl w-full max-w-3xl max-h-[92vh] flex flex-col overflow-hidden">
        {/* Header */}
        <div className="px-5 py-3.5 border-b border-slate-200 bg-slate-50 flex items-center justify-between gap-3 shrink-0">
          <div className="flex items-center gap-2.5 min-w-0">
            <div className="w-8 h-8 rounded-lg bg-sky-700 text-white flex items-center justify-center shrink-0">
              <Laptop className="w-4 h-4" />
            </div>
            <div className="min-w-0">
              <h2 className="text-sm sm:text-base font-semibold text-slate-900 truncate">
                Offline App, Windows Portable Launcher &amp; Portable .exe Builder
              </h2>
              <p className="text-[11px] text-slate-500">
                Bina internet &amp; bina installation ke local PC data storage ke saath chalayein
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Close Offline & Portable Kits"
            className="p-1.5 text-slate-500 hover:text-slate-900 rounded-md hover:bg-slate-100"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        {/* Body */}
        <div className="p-5 overflow-y-auto space-y-4 text-xs">
          {/* Embed Data Toggle */}
          <label className="flex items-start gap-3 p-3.5 rounded-lg bg-emerald-50/75 border border-emerald-200 cursor-pointer">
            <input
              type="checkbox"
              checked={includeCurrentData}
              onChange={(e) => setIncludeCurrentData(e.target.checked)}
              className="mt-0.5 w-4 h-4 rounded border-emerald-400 text-emerald-700 focus:ring-emerald-600"
            />
            <div className="min-w-0 flex-1">
              <div className="font-semibold text-emerald-950 flex flex-wrap items-center gap-2">
                <span>Current Workspace Data Saath Embed Karein (+ Data)</span>
                <span className="px-1.5 py-0.5 text-[10px] font-mono-num bg-white border border-emerald-300 text-emerald-900 rounded">
                  {pendingCount} Pending · {archiveCount} Archive + Masters &amp; FG Stock
                </span>
              </div>
              <p className="text-[11px] text-emerald-900/80 mt-0.5 leading-relaxed">
                ON rakhne par downloaded file me aapka aaj ka saara data pehle se loaded milega. OFF
                rakhne par fresh blank app export hoga.
              </p>
            </div>
          </label>

          {/* Option 3: Windows Portable Launcher Kit */}
          <div className="p-4 rounded-xl border border-indigo-200 bg-indigo-50/55 space-y-2.5">
            <div className="flex flex-wrap items-start justify-between gap-3">
              <div className="min-w-0 flex-1">
                <div className="flex flex-wrap items-center gap-2">
                  <span className="px-2 py-0.5 text-[10px] font-bold uppercase tracking-wide bg-indigo-700 text-white rounded">
                    Option 3 · Recommended Zero-Install
                  </span>
                  <h3 className="text-sm font-bold text-indigo-950 flex items-center gap-1.5">
                    <FolderOpen className="w-4 h-4 text-indigo-700 shrink-0" />
                    Windows Portable Launcher Kit (.zip)
                  </h3>
                </div>
                <p className="text-[11px] text-slate-700 mt-1.5 leading-relaxed">
                  Unzip karke <strong>Start_GaadiDispatch_Portable.cmd</strong> par double-click
                  karein — Windows 10/11 par bina browser tabs/URL bar ke{' '}
                  <strong>Dedicated Desktop Window</strong> me khulta hai aur saara data{' '}
                  <strong className="font-mono-num">GaadiDispatch_Data</strong> local folder me
                  save rakhta hai (Pendrive me bhi chalega!).
                </p>
                <div className="mt-2 flex flex-wrap gap-3 text-[11px] text-indigo-900/85">
                  <span className="inline-flex items-center gap-1">
                    <CheckCircle2 className="w-3.5 h-3.5 text-emerald-700" /> No Admin / No Install
                  </span>
                  <span className="inline-flex items-center gap-1">
                    <HardDrive className="w-3.5 h-3.5 text-indigo-700" /> Data stays in local PC folder
                  </span>
                  <span className="inline-flex items-center gap-1">
                    <PackageCheck className="w-3.5 h-3.5 text-indigo-700" /> Desktop Icon Helper included
                  </span>
                </div>
              </div>

              <button
                type="button"
                disabled={isBusy}
                onClick={() => onDownloadWindowsPortableKit(includeCurrentData)}
                className="inline-flex items-center gap-1.5 px-4 py-2.5 text-xs font-semibold text-white bg-indigo-700 hover:bg-indigo-800 rounded-lg shadow-xs disabled:opacity-50 whitespace-nowrap shrink-0"
              >
                <FileArchive className="w-4 h-4" />
                {busyAction === 'portable'
                  ? 'Building ZIP...'
                  : includeCurrentData
                  ? 'Download Portable Kit (+ Data)'
                  : 'Download Portable Kit (.zip)'}
              </button>
            </div>
          </div>

          {/* Option 4: Asli Portable .exe Builder Kit */}
          <div className="p-4 rounded-xl border border-amber-200 bg-amber-50/55 space-y-2.5">
            <div className="flex flex-wrap items-start justify-between gap-3">
              <div className="min-w-0 flex-1">
                <div className="flex flex-wrap items-center gap-2">
                  <span className="px-2 py-0.5 text-[10px] font-bold uppercase tracking-wide bg-amber-700 text-white rounded">
                    Option 4 · True .exe Packaging
                  </span>
                  <h3 className="text-sm font-bold text-amber-950 flex items-center gap-1.5">
                    <HardDrive className="w-4 h-4 text-amber-700 shrink-0" />
                    Asli Portable .exe Builder Kit (Electron .zip)
                  </h3>
                </div>
                <p className="text-[11px] text-slate-700 mt-1.5 leading-relaxed">
                  Asli bina-install{' '}
                  <strong className="font-mono-num">GaadiDispatch_Portable_1.0.0.exe</strong>{' '}
                  banane ke liye complete Electron pack (aapki app + icon + config +{' '}
                  <strong className="font-mono-num">BUILD_PORTABLE_EXE.cmd</strong>). PC par
                  extract karke <strong>BUILD_PORTABLE_EXE.cmd</strong> chalayein (Node.js LTS 1
                  baar chahiye) — banne ke baad <strong className="font-mono-num">.exe</strong>{' '}
                  kisi bhi PC par bina install chalegi aur data{' '}
                  <strong className="font-mono-num">GaadiDispatch_EXE_Data</strong> me store hoga!
                </p>
              </div>

              <button
                type="button"
                disabled={isBusy}
                onClick={() => onDownloadExeBuilderKit(includeCurrentData)}
                className="inline-flex items-center gap-1.5 px-4 py-2.5 text-xs font-semibold text-white bg-amber-700 hover:bg-amber-800 rounded-lg shadow-xs disabled:opacity-50 whitespace-nowrap shrink-0"
              >
                <Download className="w-4 h-4" />
                {busyAction === 'exe'
                  ? 'Building Kit...'
                  : includeCurrentData
                  ? 'Download .exe Builder (+ Data)'
                  : 'Download .exe Builder (.zip)'}
              </button>
            </div>
          </div>

          {/* Option 1: Single-File HTML (Already available) */}
          <div className="p-4 rounded-xl border border-sky-200 bg-sky-50/55">
            <div className="flex flex-wrap items-center justify-between gap-3">
              <div className="min-w-0 flex-1">
                <div className="flex flex-wrap items-center gap-2">
                  <span className="px-2 py-0.5 text-[10px] font-bold uppercase tracking-wide bg-sky-700 text-white rounded">
                    Option 1 · Single File
                  </span>
                  <h3 className="text-sm font-bold text-sky-950 flex items-center gap-1.5">
                    <FileCode2 className="w-4 h-4 text-sky-700 shrink-0" />
                    Exact Single-File Offline HTML (.html) · Ctrl+Alt+O
                  </h3>
                </div>
                <p className="text-[11px] text-slate-700 mt-1 leading-relaxed">
                  Ek single <strong className="font-mono-num">.html</strong> file jo sidhe kisi bhi
                  browser me double-click se bina internet chalti hai.
                </p>
              </div>
              <button
                type="button"
                disabled={isBusy}
                onClick={() => onDownloadOfflineHtml(includeCurrentData)}
                className="inline-flex items-center gap-1.5 px-4 py-2.5 text-xs font-semibold text-white bg-sky-700 hover:bg-sky-800 rounded-lg shadow-xs disabled:opacity-50 whitespace-nowrap shrink-0"
              >
                <FileCode2 className="w-4 h-4" />
                {busyAction === 'html'
                  ? 'Exporting...'
                  : includeCurrentData
                  ? 'Download Offline .html (+ Data)'
                  : 'Download Blank .html'}
              </button>
            </div>
          </div>

          {onDownloadOfflineExcelSoftwareZip && (
            <div className="p-4 rounded-xl border border-emerald-200 bg-emerald-50/70">
              <div className="flex flex-wrap items-center justify-between gap-3">
                <div className="min-w-0 flex-1">
                  <div className="flex flex-wrap items-center gap-2">
                    <span className="px-2 py-0.5 text-[10px] font-bold uppercase tracking-wide bg-emerald-700 text-white rounded">
                      Offline Excel Software (.xlsm)
                    </span>
                    <h3 className="text-sm font-bold text-emerald-950 flex items-center gap-1.5">
                      <FileSpreadsheet className="w-4 h-4 text-emerald-700 shrink-0" />
                      Full Excel Workbook + 25 VBA Macros + .xlsm Auto-Builder (.zip)
                    </h3>
                  </div>
                  <p className="text-[11px] text-slate-700 mt-1 leading-relaxed">
                    25+ live-formula sheets (Quick Input, Plant/Route/Production Plans, Freight,
                    MIS, 360° Reco, Masters) aur 25 clickable VBA macros — unzip karke{' '}
                    <strong className="font-mono-num">LAUNCH_EXCEL_SOFTWARE.bat</strong> chalayein!
                  </p>
                </div>
                <button
                  type="button"
                  disabled={isBusy}
                  onClick={onDownloadOfflineExcelSoftwareZip}
                  className="inline-flex items-center gap-1.5 px-4 py-2.5 text-xs font-semibold text-white bg-emerald-700 hover:bg-emerald-800 rounded-lg shadow-xs disabled:opacity-50 whitespace-nowrap shrink-0"
                >
                  <FileArchive className="w-4 h-4" />
                  Download Offline Excel (.zip)
                </button>
              </div>
            </div>
          )}
        </div>

        {/* Footer */}
        <div className="px-5 py-3 border-t border-slate-200 bg-slate-50 flex flex-wrap items-center justify-between gap-2 text-[11px] text-slate-600 shrink-0">
          <span>
            Note: Sabhi offline modes me 18 sheets, Demand Print/PDF, Excel export, Stage Tracking
            aur QR Image Scan 100% offline chalte hain.
          </span>
          <button
            type="button"
            onClick={onClose}
            className="px-4 py-1.5 text-xs font-semibold text-white bg-slate-900 hover:bg-slate-800 rounded-md"
          >
            Close (Esc)
          </button>
        </div>
      </div>
    </div>
  );
};
