import React, { useEffect, useState } from 'react';
import {
  Check,
  CheckCircle2,
  Copy,
  Download,
  FileSpreadsheet,
  Image as ImageIcon,
  Printer,
  QrCode,
  Table2,
  X,
} from 'lucide-react';
import { ArchiveRecord, DemandLogisticsMeta, DemandMatrixData } from '../types/demand';
import { copyTextToClipboard } from '../utils/clipboard';
import { computeMatrixWeightSummary, formatDisplayDate } from '../utils/demandEngine';
import {
  computeDemandQrFingerprint,
  DecodedQrDemand,
  downloadDemandQrPngCard,
  generateDemandDownloadQr,
  GeneratedDemandQr,
} from '../utils/demandQr';

interface DemandQrDownloadModalProps {
  open: boolean;
  onClose: () => void;
  matrix: DemandMatrixData | null;
  logisticsMeta?: DemandLogisticsMeta;
  archive: ArchiveRecord[];
  defaultBagWeightKg: number;
  showQrOnDemands?: boolean;
  onToggleShowQrOnDemands?: () => void;
  includeQrInExcel?: boolean;
  onToggleIncludeQrInExcel?: () => void;
  onDownloadExcelNow: () => void;
}

export const DemandQrDownloadModal: React.FC<DemandQrDownloadModalProps> = ({
  open,
  onClose,
  matrix,
  logisticsMeta,
  archive,
  defaultBagWeightKg,
  showQrOnDemands = true,
  onToggleShowQrOnDemands,
  includeQrInExcel = true,
  onToggleIncludeQrInExcel,
  onDownloadExcelNow,
}) => {
  const [qrState, setQrState] = useState<GeneratedDemandQr | null>(null);
  const [loading, setLoading] = useState(false);
  const [copiedLink, setCopiedLink] = useState(false);

  const obdNo = React.useMemo(() => {
    if (!matrix) return '';
    return (
      archive.find(
        (r) => r.demandId.trim().toUpperCase() === matrix.demandId.trim().toUpperCase() && r.sapObdNo?.trim()
      )?.sapObdNo || ''
    );
  }, [matrix, archive]);

  const weightSummary = React.useMemo(() => {
    if (!matrix) return null;
    return computeMatrixWeightSummary(matrix, defaultBagWeightKg, logisticsMeta?.truckCapacityMt || 0);
  }, [matrix, defaultBagWeightKg, logisticsMeta?.truckCapacityMt]);

  const qrFingerprint = React.useMemo(
    () => (matrix ? computeDemandQrFingerprint(matrix) : ''),
    [matrix]
  );

  useEffect(() => {
    if (!open || !matrix) {
      setQrState(null);
      return;
    }
    let cancelled = false;
    setLoading(true);
    void generateDemandDownloadQr({
      matrix,
      obdNo,
      logisticsMeta,
    }).then((res) => {
      if (!cancelled) {
        setQrState(res);
        setLoading(false);
      }
    });
    return () => {
      cancelled = true;
    };
  }, [open, matrix, obdNo, logisticsMeta]);

  if (!open || !matrix || !weightSummary) return null;

  const handleCopyUrl = async () => {
    if (!qrState?.url) return;
    const ok = await copyTextToClipboard(qrState.url, 'Demand QR Download Link');
    if (ok) {
      setCopiedLink(true);
      setTimeout(() => setCopiedLink(false), 1800);
    }
  };

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/50 backdrop-blur-[1px] flex items-center justify-center p-4">
      <div className="bg-white border border-slate-200 rounded-xl shadow-2xl w-full max-w-lg max-h-[92vh] flex flex-col overflow-hidden">
        <div className="no-print px-5 py-3 border-b border-slate-200 bg-slate-50 flex items-center justify-between gap-2">
          <div className="flex items-center gap-2">
            <QrCode className="w-4 h-4 text-blue-700" />
            <h2 className="text-sm font-semibold text-slate-900">
              Scan-to-Download Demand QR Code
            </h2>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-1.5 text-slate-500 hover:text-slate-900 rounded"
            aria-label="Close QR Modal"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="p-5 overflow-y-auto space-y-4 text-xs">
          {/* Header summary */}
          <div className="bg-blue-50/70 border border-blue-200 rounded-lg px-3.5 py-2.5 flex flex-wrap items-center justify-between gap-2">
            <div>
              <div className="text-sm font-bold font-mono-num text-slate-900">
                {matrix.vehicleNo}{' '}
                <span className="text-xs px-1.5 py-0.5 bg-white border border-blue-200 rounded ml-1">
                  {matrix.colorCode}
                </span>
              </div>
              <div className="text-[11px] text-slate-600 font-mono-num mt-0.5">
                {matrix.demandId} · Route {matrix.route || 'ALL'} · {formatDisplayDate(matrix.dateTime)}
              </div>
            </div>
            <div className="text-right font-mono-num">
              <div className="font-bold text-slate-900">
                {weightSummary.totalBags} bags · {weightSummary.totalMt.toFixed(2)} MT
              </div>
              <div className="text-[11px] text-slate-600">
                {matrix.rows.length} Parties · {matrix.products.length} SKUs
              </div>
            </div>
          </div>

          {/* QR Code Box */}
          <div className="border-2 border-slate-900 rounded-xl p-4 bg-white flex flex-col items-center text-center space-y-2.5">
            {loading ? (
              <div className="w-56 h-56 flex items-center justify-center text-slate-500">
                Generating scannable QR…
              </div>
            ) : qrState?.errorMessage ? (
              <div className="p-4 bg-amber-50 border border-amber-200 rounded-lg text-amber-900 space-y-1">
                <div className="font-semibold">Demand size exceeded single QR byte limit</div>
                <div className="text-[11px]">{qrState.errorMessage}</div>
              </div>
            ) : qrState?.dataUrl ? (
              <>
                <img
                  src={qrState.dataUrl}
                  alt={`QR code for ${matrix.demandId}`}
                  className="w-60 h-60 object-contain border border-slate-200 rounded-lg p-1 bg-white"
                />
                <div className="text-[11px] font-semibold text-slate-800">
                  Mobile camera ya QR scanner se scan karein — Demand Excel (.xlsx) turant download ho jayegi
                </div>
                <div className="text-[10px] font-mono-num text-slate-500">
                  Unique ID: <strong className="text-slate-900">#{qrFingerprint}</strong> · Grid{' '}
                  {qrState.qrSize}×{qrState.qrSize} · {qrState.byteLength} chars
                  {qrState.compressed ? ' · Compressed' : ''} · Works Offline/No-Login
                </div>
              </>
            ) : null}
          </div>

          {/* Optional Preference Toggles ("chahe to rakhe ya to nahi") */}
          {(onToggleShowQrOnDemands || onToggleIncludeQrInExcel) && (
            <div className="no-print bg-slate-50 border border-slate-200 rounded-lg p-3 space-y-2 text-[11px]">
              {onToggleShowQrOnDemands && (
                <label className="flex items-center justify-between gap-2 cursor-pointer">
                  <span className="font-medium text-slate-800">
                    Har Demand Sheet &amp; Print par Unique QR dikhayein
                  </span>
                  <button
                    type="button"
                    onClick={onToggleShowQrOnDemands}
                    className={`px-2.5 py-1 rounded font-semibold border transition-colors ${
                      showQrOnDemands
                        ? 'bg-emerald-600 text-white border-emerald-600'
                        : 'bg-white text-slate-600 border-slate-300'
                    }`}
                  >
                    {showQrOnDemands ? 'ON' : 'OFF'}
                  </button>
                </label>
              )}
              {onToggleIncludeQrInExcel && (
                <label className="flex items-center justify-between gap-2 cursor-pointer">
                  <span className="font-medium text-slate-800">
                    Excel (.xlsx) download me bhi Unique QR embed karein
                  </span>
                  <button
                    type="button"
                    onClick={onToggleIncludeQrInExcel}
                    className={`px-2.5 py-1 rounded font-semibold border transition-colors ${
                      includeQrInExcel
                        ? 'bg-blue-700 text-white border-blue-700'
                        : 'bg-white text-slate-600 border-slate-300'
                    }`}
                  >
                    {includeQrInExcel ? 'ON' : 'OFF'}
                  </button>
                </label>
              )}
            </div>
          )}

          {/* Action Buttons */}
          <div className="no-print grid grid-cols-2 gap-2">
            <button
              type="button"
              disabled={!qrState?.dataUrl}
              onClick={() => {
                if (!qrState?.dataUrl) return;
                void downloadDemandQrPngCard({
                  matrix,
                  qrDataUrl: qrState.dataUrl,
                  obdNo,
                  defaultBagWeightKg,
                });
              }}
              className="inline-flex items-center justify-center gap-1.5 px-3 py-2 font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md disabled:opacity-45"
            >
              <ImageIcon className="w-3.5 h-3.5" />
              Download QR Card (PNG)
            </button>
            <button
              type="button"
              disabled={!qrState?.url}
              onClick={handleCopyUrl}
              className="inline-flex items-center justify-center gap-1.5 px-3 py-2 font-semibold text-slate-800 bg-slate-100 border border-slate-300 hover:bg-slate-200 rounded-md disabled:opacity-45"
            >
              {copiedLink ? (
                <Check className="w-3.5 h-3.5 text-emerald-600" />
              ) : (
                <Copy className="w-3.5 h-3.5" />
              )}
              {copiedLink ? 'Scan Link Copied' : 'Copy Direct Link'}
            </button>
            <button
              type="button"
              onClick={onDownloadExcelNow}
              className="inline-flex items-center justify-center gap-1.5 px-3 py-2 font-semibold text-emerald-800 bg-emerald-50 border border-emerald-300 hover:bg-emerald-100 rounded-md"
            >
              <FileSpreadsheet className="w-3.5 h-3.5" />
              Download Demand (.xlsx)
            </button>
            <button
              type="button"
              onClick={() => window.print()}
              className="inline-flex items-center justify-center gap-1.5 px-3 py-2 font-semibold text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md"
            >
              <Printer className="w-3.5 h-3.5" />
              Print QR Card
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};

/* =========================================================
   QR SCANNED LANDING MODAL (AUTO-TRIGGERS DOWNLOAD + FALLBACK TAP)
   ========================================================= */
interface QrScannedLandingModalProps {
  decoded: DecodedQrDemand | null;
  autoTriggered: boolean;
  onDownloadAgain: () => void;
  onLoadIntoDemandView: () => void;
  onDismiss: () => void;
}

export const QrScannedLandingModal: React.FC<QrScannedLandingModalProps> = ({
  decoded,
  autoTriggered,
  onDownloadAgain,
  onLoadIntoDemandView,
  onDismiss,
}) => {
  if (!decoded) return null;
  const { matrix, obdNo, totalBags, totalMt } = decoded;

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/60 backdrop-blur-[2px] flex items-center justify-center p-4">
      <div className="bg-white border border-slate-200 rounded-xl shadow-2xl w-full max-w-md overflow-hidden">
        <div className="px-5 py-3.5 bg-emerald-700 text-white flex items-center justify-between gap-2">
          <div className="flex items-center gap-2">
            <CheckCircle2 className="w-5 h-5" />
            <div>
              <div className="text-sm font-bold">Demand QR Scanned</div>
              <div className="text-[11px] text-emerald-100">
                {autoTriggered
                  ? 'Excel download automatic start ho gayi hai'
                  : 'Demand download ke liye ready hai'}
              </div>
            </div>
          </div>
          <button
            type="button"
            onClick={onDismiss}
            className="p-1 text-emerald-100 hover:text-white rounded"
            aria-label="Close"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="p-5 space-y-4 text-xs">
          <div className="bg-slate-50 border border-slate-200 rounded-lg p-3.5 space-y-1.5">
            <div className="flex items-center justify-between">
              <span className="text-sm font-bold font-mono-num text-slate-900">
                {matrix.vehicleNo}
              </span>
              <span className="px-2 py-0.5 rounded bg-white border border-slate-300 font-mono-num font-semibold">
                {matrix.colorCode}
              </span>
            </div>
            <div className="font-mono-num text-slate-600">
              Demand ID: <strong>{matrix.demandId}</strong> · Route:{' '}
              <strong>{matrix.route || 'ALL'}</strong>
            </div>
            <div className="font-mono-num text-slate-700">
              {matrix.rows.length} Parties · <strong>{totalBags} Bags</strong> ·{' '}
              <strong>{totalMt.toFixed(2)} MT</strong>
              {obdNo ? ` · SAP OBD: ${obdNo}` : ''}
            </div>
          </div>

          <div className="space-y-2">
            <button
              type="button"
              onClick={onDownloadAgain}
              className="w-full inline-flex items-center justify-center gap-2 px-4 py-2.5 text-sm font-semibold text-white bg-emerald-700 hover:bg-emerald-800 rounded-lg"
            >
              <Download className="w-4 h-4" />
              Download Demand Excel (.xlsx)
            </button>
            <button
              type="button"
              onClick={onLoadIntoDemandView}
              className="w-full inline-flex items-center justify-center gap-2 px-4 py-2 text-xs font-semibold text-blue-800 bg-blue-50 border border-blue-200 hover:bg-blue-100 rounded-lg"
            >
              <Table2 className="w-4 h-4" />
              View / Edit inside App (Demand View)
            </button>
            <button
              type="button"
              onClick={onDismiss}
              className="w-full px-4 py-2 text-xs font-medium text-slate-600 hover:text-slate-900 hover:bg-slate-100 rounded-lg"
            >
              Dismiss
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};
