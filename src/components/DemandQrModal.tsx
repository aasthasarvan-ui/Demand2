import React, { useEffect, useState } from 'react';
import { createPortal } from 'react-dom';
import {
  AlertCircle,
  Camera,
  Check,
  CheckCircle2,
  Copy,
  Download,
  Eye,
  EyeOff,
  FileSpreadsheet,
  FileText,
  Image as ImageIcon,
  Link2,
  Printer,
  QrCode,
  ScanLine,
  Table2,
  X,
} from 'lucide-react';
import {
  ArchiveRecord,
  DemandLogisticsMeta,
  DemandMatrixData,
  DockStageId,
  WorkspaceBrandingConfig,
} from '../types/demand';
import { copyTextToClipboard } from '../utils/clipboard';
import { computeMatrixWeightSummary, enrichMatrixOrderMetadata, formatDisplayDate } from '../utils/demandEngine';
import { createDemandPdfBlobUrl, downloadDemandPdf } from '../utils/demandPdf';
import { DEMAND_PRINT_SETTINGS_EVENT, loadDemandPrintSettings } from '../utils/demandPrintSettings';
import {
  computeDemandQrFingerprint,
  DecodedQrDemand,
  decodeQrDemandToken,
  downloadDemandQrPngCard,
  generateDemandDownloadQr,
  GeneratedDemandQr,
  renderModulesToSvgDataUrl,
} from '../utils/demandQr';

interface DemandQrDownloadModalProps {
  open: boolean;
  onClose: () => void;
  matrix: DemandMatrixData | null;
  logisticsMeta?: DemandLogisticsMeta;
  archive: ArchiveRecord[];
  defaultBagWeightKg: number;
  brandName?: string;
  branding?: WorkspaceBrandingConfig;
  showQrOnDemands?: boolean;
  onToggleShowQrOnDemands?: () => void;
  includeQrInExcel?: boolean;
  onToggleIncludeQrInExcel?: () => void;
  onDownloadExcelNow: (targetMatrix?: DemandMatrixData) => void | Promise<void>;
  onOpenDecodedQrDemand?: (decoded: DecodedQrDemand) => void;
  onOpenCameraScanner?: () => void;
}

function triggerIsolatedModalPrint(): void {
  if (typeof document === 'undefined' || typeof window === 'undefined') return;
  document.body.classList.add('gd-printing-modal');
  let cleaned = false;
  let mql: MediaQueryList | null = null;
  let safetyTimer: number | null = null;
  const cleanup = () => {
    if (cleaned) return;
    cleaned = true;
    document.body.classList.remove('gd-printing-modal');
    window.removeEventListener('afterprint', cleanup);
    if (mql) {
      try {
        mql.removeEventListener('change', onMediaChange);
      } catch {
        // Ignore older browser API
      }
    }
    if (safetyTimer !== null) {
      window.clearTimeout(safetyTimer);
    }
  };
  const onMediaChange = (e: MediaQueryListEvent) => {
    if (!e.matches) cleanup();
  };
  window.addEventListener('afterprint', cleanup);
  if (typeof window.matchMedia === 'function') {
    mql = window.matchMedia('print');
    try {
      mql.addEventListener('change', onMediaChange);
    } catch {
      // Ignore older browser API
    }
  }
  safetyTimer = window.setTimeout(cleanup, 120000);
  requestAnimationFrame(() => {
    try {
      window.print();
    } catch {
      cleanup();
    }
  });
}

export const DemandQrDownloadModal: React.FC<DemandQrDownloadModalProps> = ({
  open,
  onClose,
  matrix,
  logisticsMeta,
  archive,
  defaultBagWeightKg,
  branding,
  showQrOnDemands = true,
  onToggleShowQrOnDemands,
  includeQrInExcel = true,
  onToggleIncludeQrInExcel,
  onDownloadExcelNow,
  onOpenDecodedQrDemand,
  onOpenCameraScanner,
}) => {
  const [qrState, setQrState] = useState<GeneratedDemandQr | null>(null);
  const [loading, setLoading] = useState(false);
  const [copiedLink, setCopiedLink] = useState(false);
  const [showRawLinkFallback, setShowRawLinkFallback] = useState(false);
  const [pngBusy, setPngBusy] = useState(false);
  const [pngDone, setPngDone] = useState(false);
  const [excelBusy, setExcelBusy] = useState(false);
  const [pdfBusy, setPdfBusy] = useState(false);
  const [actionError, setActionError] = useState<string | null>(null);

  // In-app QR link/token scanner & decoder
  const [showScannerBox, setShowScannerBox] = useState(false);
  const [scanInput, setScanInput] = useState('');
  const [scanBusy, setScanBusy] = useState(false);
  const [scanError, setScanError] = useState<string | null>(null);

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
      setActionError(null);
      setPngDone(false);
      setShowRawLinkFallback(false);
      return;
    }
    let cancelled = false;
    setLoading(true);
    setActionError(null);
    void generateDemandDownloadQr({
      matrix,
      obdNo,
      logisticsMeta,
    })
      .then((res) => {
        if (!cancelled) {
          setQrState(res);
          setLoading(false);
        }
      })
      .catch((err) => {
        if (!cancelled) {
          setQrState({
            url: '',
            token: '',
            compressed: false,
            trimmedForSize: false,
            byteLength: 0,
            qrSize: 0,
            modules: [],
            dataUrl: '',
            errorMessage: err instanceof Error ? err.message : 'Unable to generate QR code.',
          });
          setLoading(false);
        }
      });
    return () => {
      cancelled = true;
    };
  }, [open, matrix, obdNo, logisticsMeta]);

  if (!open || !matrix || !weightSummary) return null;

  const displayQrSrc =
    qrState?.dataUrl ||
    (qrState?.modules && qrState.modules.length > 0
      ? renderModulesToSvgDataUrl(qrState.modules, 2)
      : '');
  const hasQrReady = Boolean(displayQrSrc && !qrState?.errorMessage);

  const handleCopyUrl = async () => {
    if (!qrState?.url) return;
    setActionError(null);
    const ok = await copyTextToClipboard(qrState.url, 'Demand QR Download Link');
    if (ok) {
      setCopiedLink(true);
      setTimeout(() => setCopiedLink(false), 1800);
    } else {
      setShowRawLinkFallback(true);
      setActionError('Clipboard blocked by browser — please copy the link shown below manually.');
    }
  };

  const handleDownloadPng = async () => {
    if (!hasQrReady || !qrState) return;
    setActionError(null);
    setPngBusy(true);
    try {
      await downloadDemandQrPngCard({
        matrix,
        qrDataUrl: displayQrSrc,
        modules: qrState.modules,
        obdNo,
        defaultBagWeightKg,
      });
      setPngDone(true);
      setTimeout(() => setPngDone(false), 2200);
    } catch (err) {
      setActionError(err instanceof Error ? err.message : 'PNG QR card download failed.');
    } finally {
      setPngBusy(false);
    }
  };

  const handleDownloadExcel = async () => {
    setActionError(null);
    setExcelBusy(true);
    try {
      await onDownloadExcelNow(matrix);
    } catch (err) {
      setActionError(err instanceof Error ? err.message : 'Excel export failed.');
    } finally {
      setExcelBusy(false);
    }
  };

  const handleDownloadPdf = () => {
    setActionError(null);
    setPdfBusy(true);
    try {
      const ps = loadDemandPrintSettings();
      downloadDemandPdf(enrichMatrixOrderMetadata(matrix), {
        obdNo,
        meta: logisticsMeta,
        defaultBagWeightKg,
        qrDataUrl: showQrOnDemands && hasQrReady ? displayQrSrc : undefined,
        fitMode: ps.pageFitMode,
        customScalePct: ps.customScalePct,
        orientation: ps.orientation,
        marginPreset: ps.marginPreset,
        halfPage: ps.pageFitMode === 'half_page',
        showCutLine: ps.showHalfPageCutLine,
        fontFamily: ps.fontFamily,
        fontScale: Number((ps.fontSizePt / 9.8).toFixed(2)),
        showVehCol: ps.showVehCol,
        showRouteCol: ps.showRouteCol,
        showAgCol: ps.showAgCol,
        showDrCol: ps.showDrCol,
        showSoCol: ps.showSoCol,
        showDistChCol: ps.showDistChCol,
        showPlantCode: ps.showPlantCode,
        showLineItemNo: ps.showLineItemNo,
        showRemarkCol: ps.showRemarkCol,
        boldNumbers: ps.boldDataNumbers,
        branding,
      });
    } catch (err) {
      setActionError(err instanceof Error ? err.message : 'PDF download failed.');
    } finally {
      setPdfBusy(false);
    }
  };

  const handleDecodeScannedInput = async () => {
    const raw = scanInput.trim();
    if (!raw) {
      setScanError('Please scan or paste a Demand QR URL / token.');
      return;
    }
    setScanError(null);
    setScanBusy(true);
    try {
      const decoded = await decodeQrDemandToken(raw);
      if (!decoded) {
        setScanError('Invalid or corrupted Demand QR link/token.');
        return;
      }
      setScanInput('');
      setShowScannerBox(false);
      if (onOpenDecodedQrDemand) {
        onOpenDecodedQrDemand(decoded);
      }
    } catch {
      setScanError('Unable to decode Demand QR link.');
    } finally {
      setScanBusy(false);
    }
  };

  const modalContent = (
    <div className="gd-print-modal-root fixed inset-0 z-50 bg-slate-900/50 backdrop-blur-[1px] flex items-center justify-center p-4">
      <div className="gd-print-modal-dialog bg-white border border-slate-200 rounded-xl shadow-2xl w-full max-w-lg max-h-[92vh] flex flex-col overflow-hidden">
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

        <div className="gd-print-modal-scroll p-5 overflow-y-auto space-y-4 text-xs">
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
              <div className="p-4 bg-amber-50 border border-amber-200 rounded-lg text-amber-900 space-y-1.5">
                <div className="font-semibold">Demand size exceeded single QR byte limit</div>
                <div className="text-[11px]">{qrState.errorMessage}</div>
                <div className="text-[10px] text-amber-700">
                  Tip: Use &quot;Download Demand (.xlsx)&quot; or &quot;Copy Direct Link&quot; below.
                </div>
              </div>
            ) : displayQrSrc ? (
              <>
                <img
                  src={displayQrSrc}
                  alt={`QR code for ${matrix.demandId}`}
                  className="w-60 h-60 object-contain border border-slate-200 rounded-lg p-1 bg-white"
                />
                <div className="text-[11px] font-semibold text-slate-800">
                  Mobile camera ya QR scanner se scan karein — Demand PDF &amp; Excel (.xlsx) turant open/download ho jayegi
                </div>
                <div className="text-[10px] font-mono-num text-slate-500">
                  Unique ID: <strong className="text-slate-900">#{qrFingerprint}</strong> · Grid{' '}
                  {qrState?.qrSize}×{qrState?.qrSize} · {qrState?.byteLength} chars
                  {qrState?.compressed ? ' · Compressed' : ''}
                  {qrState?.trimmedForSize ? ' · Compacted' : ''} · Works Offline/No-Login
                </div>
                {obdNo && (
                  <div className="text-[10px] font-mono-num text-emerald-700 font-semibold">
                    SAP OBD: {obdNo}
                  </div>
                )}
              </>
            ) : null}
          </div>

          {actionError && (
            <div className="no-print flex items-start gap-2 px-3 py-2 bg-rose-50 border border-rose-200 rounded-md text-[11px] text-rose-800">
              <AlertCircle className="w-3.5 h-3.5 shrink-0 mt-0.5" />
              <span>{actionError}</span>
            </div>
          )}

          {(showRawLinkFallback || (qrState?.url && qrState?.errorMessage)) && (
            <div className="no-print bg-slate-50 border border-slate-200 rounded-lg p-2.5 space-y-1">
              <div className="text-[10px] font-semibold text-slate-600 flex items-center gap-1">
                <Link2 className="w-3 h-3" />
                Direct Demand Link (Select &amp; Copy)
              </div>
              <input
                type="text"
                readOnly
                value={qrState?.url || ''}
                onFocus={(e) => e.currentTarget.select()}
                className="w-full px-2 py-1 text-[10px] font-mono-num bg-white border border-slate-300 rounded text-slate-700"
              />
            </div>
          )}

          {/* Optional Preference Toggles ("chahe to rakhe ya to nahi") */}
          {(onToggleShowQrOnDemands || onToggleIncludeQrInExcel) && (
            <div className="no-print bg-slate-50 border border-slate-200 rounded-lg p-3 space-y-2 text-[11px]">
              {onToggleShowQrOnDemands && (
                <div className="flex items-center justify-between gap-2">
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
                </div>
              )}
              {onToggleIncludeQrInExcel && (
                <div className="flex items-center justify-between gap-2">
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
                </div>
              )}
            </div>
          )}

          {/* Action Buttons */}
          <div className="no-print grid grid-cols-2 gap-2">
            <button
              type="button"
              disabled={pdfBusy}
              onClick={handleDownloadPdf}
              className="inline-flex items-center justify-center gap-1.5 px-3 py-2 font-semibold text-white bg-rose-700 hover:bg-rose-800 rounded-md disabled:opacity-45"
            >
              <FileText className="w-3.5 h-3.5" />
              {pdfBusy ? 'Creating PDF…' : 'Download Demand PDF (.pdf)'}
            </button>
            <button
              type="button"
              disabled={excelBusy}
              onClick={() => void handleDownloadExcel()}
              className="inline-flex items-center justify-center gap-1.5 px-3 py-2 font-semibold text-emerald-800 bg-emerald-50 border border-emerald-300 hover:bg-emerald-100 rounded-md disabled:opacity-45"
            >
              <FileSpreadsheet className="w-3.5 h-3.5" />
              {excelBusy ? 'Exporting .xlsx…' : 'Download Demand (.xlsx)'}
            </button>
            <button
              type="button"
              disabled={!hasQrReady || pngBusy}
              onClick={() => void handleDownloadPng()}
              className="inline-flex items-center justify-center gap-1.5 px-3 py-2 font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md disabled:opacity-45"
            >
              {pngDone ? (
                <Check className="w-3.5 h-3.5" />
              ) : (
                <ImageIcon className="w-3.5 h-3.5" />
              )}
              {pngBusy ? 'Generating PNG…' : pngDone ? 'PNG Downloaded' : 'Download QR Card (PNG)'}
            </button>
            <button
              type="button"
              disabled={!qrState?.url}
              onClick={() => void handleCopyUrl()}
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
              disabled={!hasQrReady}
              onClick={triggerIsolatedModalPrint}
              className="col-span-2 inline-flex items-center justify-center gap-1.5 px-3 py-2 font-semibold text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md disabled:opacity-45"
            >
              <Printer className="w-3.5 h-3.5" />
              Print QR Card
            </button>
          </div>

          {/* Scan / Open Any QR Link Inside App */}
          {(onOpenDecodedQrDemand || onOpenCameraScanner) && (
            <div className="no-print border-t border-slate-200 pt-3 flex flex-wrap items-center justify-between gap-2">
              {onOpenCameraScanner && (
                <button
                  type="button"
                  onClick={onOpenCameraScanner}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 text-[11px] font-semibold text-white bg-slate-900 hover:bg-slate-800 rounded-md"
                >
                  <Camera className="w-3.5 h-3.5" />
                  Open Camera / Image QR Scanner
                </button>
              )}
              {onOpenDecodedQrDemand && (
                <button
                  type="button"
                  onClick={() => {
                    setShowScannerBox((v) => !v);
                    setScanError(null);
                  }}
                  className="inline-flex items-center gap-1.5 text-[11px] font-semibold text-blue-700 hover:text-blue-900"
                >
                  <ScanLine className="w-3.5 h-3.5" />
                  {showScannerBox
                    ? 'Hide Paste Link Box'
                    : 'Paste QR Link / Token'}
                </button>
              )}
            </div>
          )}

          {onOpenDecodedQrDemand && showScannerBox && (
                <div className="mt-2 bg-slate-50 border border-slate-200 rounded-lg p-3 space-y-2">
                  <div className="text-[11px] text-slate-600">
                    2D QR Scanner se scan karein ya copied Demand QR link / token (`?qrd=...` ya `z_...`) paste karein:
                  </div>
                  <div className="flex gap-2">
                    <input
                      type="text"
                      value={scanInput}
                      onChange={(e) => setScanInput(e.target.value)}
                      onKeyDown={(e) => {
                        if (e.key === 'Enter') void handleDecodeScannedInput();
                      }}
                      placeholder="https://...?qrd=z_... or z_..."
                      className="flex-1 px-2.5 py-1.5 text-xs font-mono-num bg-white border border-slate-300 rounded focus:outline-none focus:ring-2 focus:ring-blue-500"
                    />
                    <button
                      type="button"
                      disabled={scanBusy}
                      onClick={() => void handleDecodeScannedInput()}
                      className="px-3 py-1.5 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded disabled:opacity-50"
                    >
                      {scanBusy ? 'Decoding…' : 'Open QR'}
                    </button>
                  </div>
                  {scanError && (
                    <div className="text-[11px] text-rose-700 font-medium">{scanError}</div>
                  )}
                </div>
          )}
        </div>
      </div>
    </div>
  );

  return typeof document !== 'undefined' ? createPortal(modalContent, document.body) : modalContent;
};

/* =========================================================
   QR SCANNED LANDING MODAL (AUTO-TRIGGERS DOWNLOAD + FALLBACK TAP)
   ========================================================= */
const QR_DOCK_STAGES: Array<{ id: DockStageId; label: string }> = [
  { id: 'GATE_IN', label: 'Gate In' },
  { id: 'LOADING', label: 'Loading' },
  { id: 'KANTA', label: 'Kanta' },
  { id: 'OUT', label: 'Out' },
];

interface QrScannedLandingModalProps {
  decoded: DecodedQrDemand | null;
  autoTriggered: boolean;
  standalone?: boolean;
  defaultBagWeightKg?: number;
  brandName?: string;
  branding?: WorkspaceBrandingConfig;
  currentDockStage?: DockStageId;
  onUpdateDockStage?: (demandId: string, stage: DockStageId) => void;
  onDownloadAgain: () => void;
  onDownloadPdf?: () => void;
  onLoadIntoDemandView?: () => void;
  onDismiss: () => void;
}

export const QrScannedLandingModal: React.FC<QrScannedLandingModalProps> = ({
  decoded,
  autoTriggered,
  standalone = false,
  defaultBagWeightKg = 50,
  brandName = 'GaadiDispatch',
  branding,
  currentDockStage,
  onUpdateDockStage,
  onDownloadAgain,
  onDownloadPdf,
  onLoadIntoDemandView,
  onDismiss,
}) => {
  const [pdfBlobUrl, setPdfBlobUrl] = useState<string | null>(null);
  const [showPdfPreview, setShowPdfPreview] = useState<boolean>(standalone);
  const [settingsVersion, setSettingsVersion] = useState(0);

  useEffect(() => {
    const onSettingsChange = () => setSettingsVersion((v) => v + 1);
    window.addEventListener(DEMAND_PRINT_SETTINGS_EVENT, onSettingsChange);
    return () => window.removeEventListener(DEMAND_PRINT_SETTINGS_EVENT, onSettingsChange);
  }, []);

  useEffect(() => {
    if (!decoded) {
      setPdfBlobUrl(null);
      return;
    }
    let activeUrl: string | null = null;
    try {
      const ps = loadDemandPrintSettings();
      activeUrl = createDemandPdfBlobUrl(enrichMatrixOrderMetadata(decoded.matrix), {
        obdNo: decoded.obdNo,
        meta: decoded.logisticsMeta,
        defaultBagWeightKg,
        fitMode: ps.pageFitMode,
        customScalePct: ps.customScalePct,
        orientation: ps.orientation,
        marginPreset: ps.marginPreset,
        halfPage: ps.pageFitMode === 'half_page',
        showCutLine: ps.showHalfPageCutLine,
        fontFamily: ps.fontFamily,
        fontScale: Number((ps.fontSizePt / 9.8).toFixed(2)),
        showVehCol: ps.showVehCol,
        showRouteCol: ps.showRouteCol,
        showAgCol: ps.showAgCol,
        showDrCol: ps.showDrCol,
        showSoCol: ps.showSoCol,
        showDistChCol: ps.showDistChCol,
        showPlantCode: ps.showPlantCode,
        showLineItemNo: ps.showLineItemNo,
        showRemarkCol: ps.showRemarkCol,
        boldNumbers: ps.boldDataNumbers,
        branding,
      });
      setPdfBlobUrl(activeUrl);
    } catch {
      setPdfBlobUrl(null);
    }
    return () => {
      if (activeUrl) {
        try {
          URL.revokeObjectURL(activeUrl);
        } catch {
          // Ignore
        }
      }
    };
  }, [decoded, defaultBagWeightKg, settingsVersion, branding]);

  if (!decoded) return null;
  const { matrix, obdNo, totalBags, totalMt } = decoded;

  const handleDownloadPdfClick = () => {
    if (onDownloadPdf) {
      onDownloadPdf();
      return;
    }
    const ps = loadDemandPrintSettings();
    downloadDemandPdf(enrichMatrixOrderMetadata(matrix), {
      obdNo,
      meta: decoded.logisticsMeta,
      defaultBagWeightKg,
      fitMode: ps.pageFitMode,
      customScalePct: ps.customScalePct,
      orientation: ps.orientation,
      marginPreset: ps.marginPreset,
      halfPage: ps.pageFitMode === 'half_page',
      showCutLine: ps.showHalfPageCutLine,
      fontFamily: ps.fontFamily,
      fontScale: Number((ps.fontSizePt / 9.8).toFixed(2)),
      showVehCol: ps.showVehCol,
      showRouteCol: ps.showRouteCol,
      showAgCol: ps.showAgCol,
      showDrCol: ps.showDrCol,
      showSoCol: ps.showSoCol,
      showDistChCol: ps.showDistChCol,
      showPlantCode: ps.showPlantCode,
      showLineItemNo: ps.showLineItemNo,
      showRemarkCol: ps.showRemarkCol,
      boldNumbers: ps.boldDataNumbers,
      branding,
    });
  };

  return (
    <div
      className={
        standalone
          ? 'min-h-screen bg-gradient-to-b from-slate-100 via-slate-100 to-slate-200 flex flex-col items-center justify-center p-3 sm:p-5'
          : 'fixed inset-0 z-50 bg-slate-900/60 backdrop-blur-[2px] flex items-center justify-center p-4'
      }
    >
      {standalone && (
        <div className="mb-3 inline-flex items-center gap-2 px-3 py-1 rounded-full bg-white border border-slate-200 shadow-xs text-[11px] font-semibold text-slate-700">
          <QrCode className="w-3.5 h-3.5 text-emerald-700" />
          <span>{brandName || 'GaadiDispatch'} · Demand PDF &amp; Excel Card</span>
        </div>
      )}
      <div
        className={`bg-white border border-slate-200 rounded-xl shadow-2xl w-full max-h-[92vh] flex flex-col overflow-hidden ${
          showPdfPreview && pdfBlobUrl ? 'max-w-4xl' : 'max-w-md'
        }`}
      >
        <div className="px-5 py-3.5 bg-emerald-700 text-white flex items-center justify-between gap-2 shrink-0">
          <div className="flex items-center gap-2">
            <CheckCircle2 className="w-5 h-5" />
            <div>
              <div className="text-sm font-bold">Demand QR Verified</div>
              <div className="text-[11px] text-emerald-100">
                {autoTriggered
                  ? 'Demand PDF & Excel automatic tayyar / download ho gayi hai'
                  : 'Demand PDF view aur Excel download ke liye ready hai'}
              </div>
            </div>
          </div>
          {!standalone && (
            <button
              type="button"
              onClick={onDismiss}
              className="p-1 text-emerald-100 hover:text-white rounded"
              aria-label="Close"
            >
              <X className="w-4 h-4" />
            </button>
          )}
        </div>

        <div className="p-4 sm:p-5 space-y-4 text-xs overflow-y-auto flex-1">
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

          {onUpdateDockStage && (
            <div className="bg-blue-50/70 border border-blue-200 rounded-lg p-3 space-y-2">
              <div className="flex items-center justify-between text-[11px] font-semibold text-blue-950">
                <span>1-Tap Gate / Dock Stage Update</span>
                {currentDockStage && (
                  <span className="px-1.5 py-0.5 bg-white border border-blue-200 rounded font-mono-num text-[10px]">
                    Current: {currentDockStage}
                  </span>
                )}
              </div>
              <div className="grid grid-cols-4 gap-1.5">
                {QR_DOCK_STAGES.map((st) => {
                  const active = currentDockStage === st.id;
                  return (
                    <button
                      key={st.id}
                      type="button"
                      onClick={() => onUpdateDockStage(matrix.demandId, st.id)}
                      className={`px-2 py-1.5 rounded text-[11px] font-semibold border transition-colors ${
                        active
                          ? 'bg-emerald-700 text-white border-emerald-700'
                          : 'bg-white text-slate-700 border-slate-300 hover:bg-blue-100'
                      }`}
                    >
                      {st.label}
                    </button>
                  );
                })}
              </div>
            </div>
          )}

          {/* Action Buttons: PDF + Excel + Embedded PDF Viewer Toggle */}
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-2">
            <button
              type="button"
              onClick={handleDownloadPdfClick}
              className="w-full inline-flex items-center justify-center gap-2 px-4 py-2.5 text-sm font-semibold text-white bg-rose-700 hover:bg-rose-800 rounded-lg shadow-xs"
            >
              <FileText className="w-4 h-4" />
              Download Demand PDF (.pdf)
            </button>
            <button
              type="button"
              onClick={onDownloadAgain}
              className="w-full inline-flex items-center justify-center gap-2 px-4 py-2.5 text-sm font-semibold text-white bg-emerald-700 hover:bg-emerald-800 rounded-lg shadow-xs"
            >
              <Download className="w-4 h-4" />
              Download Demand Excel (.xlsx)
            </button>
          </div>

          {pdfBlobUrl && (
            <div className="space-y-2">
              <div className="flex items-center justify-between">
                <span className="text-[11px] font-semibold text-slate-700">
                  Live Demand Sheet PDF Preview (A4)
                </span>
                <button
                  type="button"
                  onClick={() => setShowPdfPreview((v) => !v)}
                  className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold text-blue-700 bg-blue-50 border border-blue-200 rounded hover:bg-blue-100"
                >
                  {showPdfPreview ? <EyeOff className="w-3.5 h-3.5" /> : <Eye className="w-3.5 h-3.5" />}
                  {showPdfPreview ? 'Hide PDF Preview' : 'Open PDF Preview'}
                </button>
              </div>
              {showPdfPreview && (
                <div className="border border-slate-300 rounded-lg overflow-hidden bg-slate-100">
                  <iframe
                    src={pdfBlobUrl}
                    title={`Demand PDF Preview - ${matrix.vehicleNo}`}
                    className="w-full h-[460px] sm:h-[520px] bg-white"
                  />
                </div>
              )}
            </div>
          )}

          {!standalone && onLoadIntoDemandView && (
            <div className="space-y-2 pt-1">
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
          )}
        </div>
      </div>
    </div>
  );
};
