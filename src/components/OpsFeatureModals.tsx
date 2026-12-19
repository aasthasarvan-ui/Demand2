import React, { useEffect, useMemo, useState } from 'react';
import { createPortal } from 'react-dom';
import {
  AlertTriangle,
  ArrowRightLeft,
  CheckCircle2,
  ClipboardCheck,
  Copy,
  DatabaseBackup,
  Download,
  GitFork,
  Layers,
  PackagePlus,
  Printer,
  QrCode,
  Scale,
  Scissors,
  Truck,
  X,
} from 'lucide-react';
import {
  ArchiveRecord,
  CleanedOrderRow,
  DemandLogisticsMeta,
  DemandMatrixData,
  FgProductionReceipt,
  FgStockItem,
  MillPipelineBatch,
  PendingDiffSummary,
  VariantShortageInfo,
  WorkspaceBrandingConfig,
} from '../types/demand';
import { getDisplayBrandName } from '../utils/documentBranding';
import { copyTextToClipboard } from '../utils/clipboard';
import {
  formatDisplayDate,
  formatDisplayDateTime,
  getDemandMetaEntry,
  localDateIso,
  normalizeDateIso,
  parseUnitWeightKg,
} from '../utils/demandEngine';
import {
  buildReverseLoadingPlan,
  buildReverseLoadingSlipText,
  computeEodFgVarianceSummary,
  encodeCode39Bars,
  findBorrowableDemandsForSku,
  parseBulkSapObdPaste,
  simulateTruckDowngrade,
  todayDateIso,
} from '../utils/opsEngine';
import { generateDemandDownloadQr, renderModulesToSvgDataUrl } from '../utils/demandQr';
import {
  buildPartyDeliverySlipItems,
  downloadDeliveryProofSlipsPdf,
} from '../utils/deliverySlipsPdf';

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
        // Ignore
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
      // Ignore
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

/* =========================================================
   1. REVERSE UNLOADING-ORDER (LIFO) GODOWN LOADING SLIP
   ========================================================= */
interface ReverseLoadingSlipModalProps {
  open: boolean;
  onClose: () => void;
  matrix: DemandMatrixData | null;
  materialSlocs: Record<string, string>;
  defaultBagWeightKg: number;
  fgStock?: FgStockItem[];
}

export const ReverseLoadingSlipModal: React.FC<ReverseLoadingSlipModalProps> = ({
  open,
  onClose,
  matrix,
  materialSlocs,
  defaultBagWeightKg,
  fgStock = [],
}) => {
  const stops = useMemo(() => {
    if (!open || !matrix) return [];
    return buildReverseLoadingPlan({ matrix, materialSlocs, defaultBagWeightKg, fgStock });
  }, [open, matrix, materialSlocs, defaultBagWeightKg, fgStock]);

  if (!open || !matrix) return null;

  const totalBags = stops.reduce((s, x) => s + x.totalBags, 0);
  const totalMt = stops.reduce((s, x) => s + x.totalMt, 0);

  const modalContent = (
    <div className="gd-print-modal-root fixed inset-0 z-50 bg-slate-900/50 backdrop-blur-[1px] flex items-center justify-center p-4">
      <div className="gd-print-modal-dialog bg-white border border-slate-200 rounded-xl shadow-2xl w-full max-w-4xl max-h-[90vh] flex flex-col overflow-hidden">
        <div className="no-print px-5 py-3.5 border-b border-slate-200 flex items-center justify-between gap-3 bg-slate-50">
          <div>
            <h2 className="text-base font-semibold text-slate-900 flex items-center gap-2">
              <Layers className="w-4 h-4 text-emerald-700" />
              Godown Reverse Loading Slip (LIFO Unloading Order)
            </h2>
            <p className="text-xs text-slate-500 mt-0.5">
              Load Step #1 sabse pehle truck ke andar rakhein (last drop); akhiri step gate ke paas.
            </p>
          </div>
          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={() =>
                void copyTextToClipboard(
                  buildReverseLoadingSlipText(matrix, stops),
                  'LIFO Loading Slip'
                )
              }
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md"
            >
              <Copy className="w-3.5 h-3.5" />
              Copy Loader Text
            </button>
            <button
              type="button"
              onClick={triggerIsolatedModalPrint}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md"
            >
              <Printer className="w-3.5 h-3.5" />
              Print Slip
            </button>
            <button
              type="button"
              onClick={onClose}
              className="p-1.5 text-slate-500 hover:text-slate-900 rounded"
              aria-label="Close Reverse Loading Slip"
            >
              <X className="w-4 h-4" />
            </button>
          </div>
        </div>

        <div className="gd-print-modal-scroll p-5 overflow-y-auto space-y-4 text-xs">
          <div className="grid grid-cols-2 sm:grid-cols-4 gap-3 bg-slate-50 border border-slate-200 rounded-lg p-3">
            <div>
              <div className="text-[11px] text-slate-500">Vehicle No</div>
              <div className="font-mono-num font-bold text-sm text-slate-900">{matrix.vehicleNo}</div>
            </div>
            <div>
              <div className="text-[11px] text-slate-500">Demand ID / Colour</div>
              <div className="font-mono-num font-bold text-slate-900">
                {matrix.demandId} ({matrix.colorCode})
              </div>
            </div>
            <div>
              <div className="text-[11px] text-slate-500">Route / Drop Stops</div>
              <div className="font-mono-num font-bold text-slate-900">
                {matrix.route || 'ALL'} · {stops.length} stops
              </div>
            </div>
            <div>
              <div className="text-[11px] text-slate-500">Total Load</div>
              <div className="font-mono-num font-bold text-emerald-700">
                {totalBags} bags · {totalMt.toFixed(2)} MT
              </div>
            </div>
          </div>

          <div className="bg-amber-50 border border-amber-200 rounded-lg px-3 py-2 text-[11px] text-amber-950 flex flex-wrap items-center justify-between gap-2">
            <span>
              <strong>Godown FIFO + Stack Guide:</strong> Purane batch / stack ko pehle uthayein; Load #1 sabse andar aur aakhiri stop gate ke paas rakhein.
            </span>
          </div>

          <div className="space-y-2.5">
            {stops.map((st, idx) => (
              <div
                key={`${st.loadStep}_${st.drCode}_${st.salesOrder}`}
                className={`border rounded-lg p-3 ${
                  idx === 0
                    ? 'border-amber-300 bg-amber-50/50'
                    : idx === stops.length - 1
                    ? 'border-emerald-300 bg-emerald-50/40'
                    : 'border-slate-200 bg-white'
                }`}
              >
                <div className="flex flex-wrap items-center justify-between gap-2 pb-2 border-b border-slate-200/80">
                  <div className="flex flex-wrap items-center gap-2">
                    <span className="px-2 py-0.5 rounded font-mono-num font-bold text-[11px] bg-slate-900 text-white">
                      LOAD #{st.loadStep}
                    </span>
                    <span className="px-2 py-0.5 rounded font-mono-num font-semibold text-[11px] bg-slate-100 text-slate-700 border border-slate-200">
                      Drop Stop #{st.dropStopNo}
                    </span>
                    {idx === 0 && (
                      <span className="text-[11px] font-bold text-amber-800">
                        ★ SABSE ANDAR / PEHLE LOAD KAREIN
                      </span>
                    )}
                    {idx === stops.length - 1 && stops.length > 1 && (
                      <span className="text-[11px] font-bold text-emerald-800">
                        ★ SABSE AAKHIRI / GATE PAR RAKHEIN
                      </span>
                    )}
                  </div>
                  <div className="font-mono-num font-bold text-slate-900">
                    {st.totalBags} bags · {st.totalMt.toFixed(2)} MT
                  </div>
                </div>

                <div className="mt-2 flex flex-wrap items-center gap-x-4 gap-y-1 text-slate-700">
                  <span>
                    Party: <strong className="text-slate-900">{st.partyName}</strong>
                  </span>
                  <span className="font-mono-num">
                    {st.agNo ? `AG ${st.agNo}` : ''} {st.drCode ? `(${st.drCode})` : ''}
                  </span>
                  <span className="font-mono-num">SO: {st.salesOrder || '—'}</span>
                </div>

                <div className="mt-2 grid grid-cols-1 sm:grid-cols-2 gap-2">
                  {st.slocGroups.map((grp) => (
                    <div
                      key={grp.sloc}
                      className="bg-slate-50 border border-slate-200 rounded px-2.5 py-1.5"
                    >
                      <div className="text-[10px] font-bold uppercase tracking-wider text-blue-800 mb-1">
                        Godown / SLoc: {grp.sloc}
                      </div>
                      <ul className="space-y-0.5">
                        {grp.items.map((it) => (
                          <li
                            key={`${it.materialCode}_${it.productDescription}`}
                            className="flex items-center justify-between gap-2 text-[11px]"
                          >
                            <span className="truncate text-slate-800">
                              {it.productDescription}{' '}
                              <span className="font-mono-num text-slate-400">
                                ({it.materialCode})
                              </span>
                              {it.batchOrLocation && (
                                <span className="ml-1.5 px-1.5 py-0.2 bg-amber-100 text-amber-900 rounded font-mono-num text-[10px] font-semibold">
                                  Stack: {it.batchOrLocation}
                                </span>
                              )}
                            </span>
                            <strong className="font-mono-num text-slate-900 shrink-0">
                              {it.qty} bags
                            </strong>
                          </li>
                        ))}
                      </ul>
                    </div>
                  ))}
                </div>
              </div>
            ))}
          </div>
        </div>
      </div>
    </div>
  );

  return typeof document !== 'undefined' ? createPortal(modalContent, document.body) : modalContent;
};

/* =========================================================
   2. A5 GATE / DRIVER CHALLAN WITH SVG BARCODE & QR
   ========================================================= */
interface A5DriverChallanModalProps {
  open: boolean;
  onClose: () => void;
  matrix: DemandMatrixData | null;
  logisticsMeta?: DemandLogisticsMeta;
  archive: ArchiveRecord[];
  defaultBagWeightKg: number;
  branding?: WorkspaceBrandingConfig;
}

export const A5DriverChallanModal: React.FC<A5DriverChallanModalProps> = ({
  open,
  onClose,
  matrix,
  logisticsMeta,
  archive,
  defaultBagWeightKg,
  branding,
}) => {
  const [realQrDataUrl, setRealQrDataUrl] = useState<string>('');
  const [qrFailedMsg, setQrFailedMsg] = useState<string>('');

  const challanData = useMemo(() => {
    if (!open || !matrix) return null;
    const obd =
      archive.find((r) => r.demandId === matrix.demandId && r.sapObdNo?.trim())?.sapObdNo || '';
    const uniqueSos = Array.from(
      new Set(matrix.rows.map((r) => r.salesOrder).filter(Boolean))
    );
    let totalBags = 0;
    let totalKg = 0;
    const stopLines = matrix.rows.map((row, idx) => {
      let q = 0;
      let kg = 0;
      for (const p of matrix.products) {
        const v = Number(row.quantities[p.key]) || 0;
        if (v > 0) {
          q += v;
          const { kg: uKg } = parseUnitWeightKg(p.productDescription, defaultBagWeightKg);
          kg += v * uKg;
        }
      }
      totalBags += q;
      totalKg += kg;
      return {
        stopNo: idx + 1,
        agNo: row.agNo,
        drCode: row.drCode,
        salesOrder: row.salesOrder,
        partyName: row.partyName,
        route: row.route,
        bags: q,
        mt: kg / 1000,
      };
    });

    const barcodeSeed = `${matrix.vehicleNo}-${matrix.colorCode}`;

    return {
      obd,
      uniqueSos,
      totalBags,
      totalMt: totalKg / 1000,
      stopLines,
      bars: encodeCode39Bars(barcodeSeed),
    };
  }, [open, matrix, archive, defaultBagWeightKg]);

  useEffect(() => {
    if (!open || !matrix || !challanData) {
      setRealQrDataUrl('');
      setQrFailedMsg('');
      return;
    }
    let cancelled = false;
    setQrFailedMsg('');
    void generateDemandDownloadQr({
      matrix,
      obdNo: challanData.obd,
      logisticsMeta,
    })
      .then((res) => {
        if (!cancelled) {
          const url =
            res.dataUrl ||
            (res.modules.length > 0 ? renderModulesToSvgDataUrl(res.modules, 2) : '');
          setRealQrDataUrl(url);
          if (!url && res.errorMessage) {
            setQrFailedMsg('QR Limit');
          }
        }
      })
      .catch(() => {
        if (!cancelled) {
          setRealQrDataUrl('');
          setQrFailedMsg('QR Err');
        }
      });
    return () => {
      cancelled = true;
    };
  }, [open, matrix, challanData, logisticsMeta]);

  if (!open || !matrix || !challanData) return null;
  const maxBarX =
    challanData.bars.length > 0 ? challanData.bars[challanData.bars.length - 1].x + 2 : 100;

  const modalContent = (
    <div className="gd-print-modal-root fixed inset-0 z-50 bg-slate-900/50 backdrop-blur-[1px] flex items-center justify-center p-4">
      <div className="gd-print-modal-dialog bg-white border border-slate-200 rounded-xl shadow-2xl w-full max-w-3xl max-h-[92vh] flex flex-col overflow-hidden">
        <div className="no-print px-5 py-3 border-b border-slate-200 bg-slate-50 flex items-center justify-between gap-2">
          <div className="flex items-center gap-2">
            <QrCode className="w-4 h-4 text-blue-700" />
            <h2 className="text-sm font-semibold text-slate-900">
              A5 Driver Gate-Pass &amp; Barcode Challan
            </h2>
          </div>
          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={triggerIsolatedModalPrint}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md"
            >
              <Printer className="w-3.5 h-3.5" />
              Print A5 Challan
            </button>
            <button
              type="button"
              onClick={onClose}
              className="p-1.5 text-slate-500 hover:text-slate-900 rounded"
              aria-label="Close Challan"
            >
              <X className="w-4 h-4" />
            </button>
          </div>
        </div>

        <div className="gd-print-modal-scroll p-5 overflow-y-auto">
          <div className="border-2 border-slate-800 rounded-lg p-4 space-y-3 text-xs bg-white text-slate-900">
            {/* Top Strip with Barcode & QR */}
            <div className="flex flex-wrap items-start justify-between gap-4 border-b border-slate-300 pb-3">
              <div className="space-y-1">
                <div className="text-[10px] font-bold uppercase tracking-widest text-slate-500">
                  {(branding?.companyLegalName || '').trim() || getDisplayBrandName(branding)} · DISPATCH GATE CHALLAN / TRIP SHEET
                </div>
                <div className="text-lg font-bold font-mono-num text-slate-900">
                  {matrix.vehicleNo}{' '}
                  <span className="text-xs font-semibold px-2 py-0.5 rounded border border-slate-300 ml-1">
                    {matrix.colorCode}
                  </span>
                </div>
                <div className="text-[11px] text-slate-700 font-mono-num">
                  Demand: <strong>{matrix.demandId}</strong> · Date:{' '}
                  <strong>{formatDisplayDate(matrix.dateTime)}</strong> · Route:{' '}
                  <strong>{matrix.route || 'ALL'}</strong>
                </div>
                <div className="text-[11px] text-slate-700 font-mono-num">
                  SAP OBD: <strong>{challanData.obd || 'PENDING PUNCH'}</strong> · LR/Gate Pass:{' '}
                  <strong>{logisticsMeta?.lrChallanNo || '—'}</strong>
                </div>
              </div>

              <div className="flex items-center gap-3">
                {/* Code-39 Vector Barcode */}
                <div className="text-center border border-slate-200 rounded p-1.5 bg-white">
                  <svg
                    viewBox={`0 0 ${maxBarX} 36`}
                    className="w-36 h-9"
                    aria-label="Vehicle Barcode"
                  >
                    {challanData.bars.map((b, i) => (
                      <rect key={i} x={b.x} y={0} width={b.w} height={36} fill="#0f172a" />
                    ))}
                  </svg>
                  <div className="text-[9px] font-mono-num tracking-widest mt-0.5 text-slate-700">
                    *{matrix.vehicleNo}-{matrix.colorCode}*
                  </div>
                </div>

                {/* Scannable Demand Download QR */}
                <div className="border border-slate-200 rounded p-1 bg-white text-center">
                  {realQrDataUrl ? (
                    <img
                      src={realQrDataUrl}
                      alt="Scan to Download Demand"
                      className="w-16 h-16 object-contain mx-auto"
                    />
                  ) : (
                    <div className="w-16 h-16 flex items-center justify-center text-[9px] text-slate-400">
                      {qrFailedMsg || 'QR…'}
                    </div>
                  )}
                  <div className="text-[8px] font-semibold text-slate-600 leading-tight mt-0.5">
                    Scan → Demand
                  </div>
                </div>
              </div>
            </div>

            {/* Driver & Weight Bar */}
            <div className="grid grid-cols-2 sm:grid-cols-4 gap-2 bg-slate-50 border border-slate-200 rounded p-2 text-[11px]">
              <div>
                Driver: <strong>{logisticsMeta?.driverName || '—'}</strong>
              </div>
              <div className="font-mono-num">
                Mobile: <strong>{logisticsMeta?.driverMobile || '—'}</strong>
              </div>
              <div>
                Transporter: <strong>{logisticsMeta?.transporterName || '—'}</strong>
              </div>
              <div className="font-mono-num">
                Kanta Net:{' '}
                <strong>
                  {logisticsMeta?.kantaNetMt ? `${logisticsMeta.kantaNetMt} MT` : 'Pending'}
                </strong>
              </div>
            </div>

            {/* Unloading Drop Sequence Table */}
            <table className="w-full border-collapse text-[11px]">
              <thead>
                <tr className="bg-slate-900 text-white">
                  <th className="px-2 py-1.5 text-center border border-slate-700">Drop #</th>
                  <th className="px-2 py-1.5 text-left border border-slate-700">AG / DR</th>
                  <th className="px-2 py-1.5 text-left border border-slate-700">Party Name</th>
                  <th className="px-2 py-1.5 text-left border border-slate-700">Sales Order</th>
                  <th className="px-2 py-1.5 text-right border border-slate-700">Bags</th>
                  <th className="px-2 py-1.5 text-right border border-slate-700">Est. MT</th>
                </tr>
              </thead>
              <tbody>
                {challanData.stopLines.map((s) => (
                  <tr key={s.stopNo} className="border-b border-slate-200">
                    <td className="px-2 py-1.5 text-center font-mono-num font-bold">{s.stopNo}</td>
                    <td className="px-2 py-1.5 font-mono-num">
                      {s.agNo ? `AG ${s.agNo}` : ''} {s.drCode}
                    </td>
                    <td className="px-2 py-1.5 font-medium">{s.partyName}</td>
                    <td className="px-2 py-1.5 font-mono-num">{s.salesOrder || '—'}</td>
                    <td className="px-2 py-1.5 text-right font-mono-num font-bold">{s.bags}</td>
                    <td className="px-2 py-1.5 text-right font-mono-num">{s.mt.toFixed(2)}</td>
                  </tr>
                ))}
                <tr className="bg-slate-100 font-bold">
                  <td colSpan={4} className="px-2 py-1.5 text-right">
                    TOTAL LOAD
                  </td>
                  <td className="px-2 py-1.5 text-right font-mono-num">
                    {challanData.totalBags}
                  </td>
                  <td className="px-2 py-1.5 text-right font-mono-num">
                    {challanData.totalMt.toFixed(2)} MT
                  </td>
                </tr>
              </tbody>
            </table>

            {/* Sign-off Footer */}
            <div className="grid grid-cols-3 gap-4 pt-4 text-[11px] text-slate-600 items-end">
              <div className="border-t border-slate-400 pt-1 text-center">Godown Loader Sign</div>
              <div className="border-t border-slate-400 pt-1 text-center">Kanta / Weighbridge</div>
              <div className="text-center flex flex-col items-center justify-end">
                {branding?.showStampOnChallan && (branding.stampDataUrl || branding.signatureDataUrl) && (
                  <div className="flex items-center justify-center gap-1.5 mb-1">
                    {branding.stampDataUrl && (
                      <img
                        src={branding.stampDataUrl}
                        alt="Digital Stamp"
                        className="h-12 w-auto object-contain"
                      />
                    )}
                    {branding.signatureDataUrl && (
                      <img
                        src={branding.signatureDataUrl}
                        alt="Digital Signature"
                        className="h-9 max-w-[90px] object-contain"
                      />
                    )}
                  </div>
                )}
                <div className="border-t border-slate-400 pt-1 w-full">
                  {branding?.showStampOnChallan && branding.signatoryName?.trim()
                    ? `${branding.signatoryName.trim()} / Gate Sign`
                    : 'Driver / Security Gate'}
                </div>
              </div>
            </div>
          </div>
        </div>
      </div>
    </div>
  );

  return typeof document !== 'undefined' ? createPortal(modalContent, document.body) : modalContent;
};

/* =========================================================
   2B. DRIVER DELIVERY PROOF SLIPS (1-PAGE WITH CUT-LINES)
   ========================================================= */
interface DeliveryProofSlipsModalProps {
  open: boolean;
  onClose: () => void;
  matrix: DemandMatrixData | null;
  logisticsMeta?: DemandLogisticsMeta;
  archive: ArchiveRecord[];
  defaultBagWeightKg: number;
  branding?: WorkspaceBrandingConfig;
}

export const DeliveryProofSlipsModal: React.FC<DeliveryProofSlipsModalProps> = ({
  open,
  onClose,
  matrix,
  logisticsMeta,
  archive,
  defaultBagWeightKg,
  branding,
}) => {
  const [layoutMode, setLayoutMode] = useState<'auto_one_page' | 'two_col' | 'single_col'>(
    'auto_one_page'
  );

  const slips = useMemo(() => {
    if (!open || !matrix) return [];
    return buildPartyDeliverySlipItems({
      matrix,
      archive,
      defaultBagWeightKg,
    });
  }, [open, matrix, archive, defaultBagWeightKg]);

  if (!open || !matrix) return null;

  const firmTitle =
    (branding?.companyLegalName || '').trim() || getDisplayBrandName(branding);
  const effectiveCols =
    layoutMode === 'single_col'
      ? 1
      : layoutMode === 'two_col'
      ? 2
      : slips.length <= 2
      ? 1
      : 2;

  const isCompactOnePage = layoutMode === 'auto_one_page' && slips.length >= 5;

  const modalContent = (
    <div className="gd-print-modal-root fixed inset-0 z-50 bg-slate-900/55 backdrop-blur-[1px] flex items-center justify-center p-3 sm:p-4">
      <div className="gd-print-modal-dialog bg-white border border-slate-200 rounded-xl shadow-2xl w-full max-w-5xl max-h-[93vh] flex flex-col overflow-hidden">
        <div className="no-print px-4 sm:px-5 py-3 border-b border-slate-200 bg-slate-50 flex flex-wrap items-center justify-between gap-2">
          <div className="flex items-center gap-2 min-w-0">
            <Scissors className="w-4 h-4 text-blue-700 shrink-0" />
            <div className="min-w-0">
              <h2 className="text-sm font-semibold text-slate-900 truncate">
                Driver Delivery Proof Slips ({slips.length}{' '}
                {slips.length === 1 ? 'Party' : 'Parties'})
              </h2>
              <p className="text-[11px] text-slate-500">
                Dashed cut-lines ke sath party-wise POD / signature slips · Print ya 1-Page PDF download karein
              </p>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <div className="inline-flex rounded-md border border-slate-300 bg-white p-0.5 text-[11px] font-semibold">
              {(
                [
                  ['auto_one_page', 'Auto 1-Page Fit'],
                  ['two_col', '2-Col Cut Grid'],
                  ['single_col', '1-Col Full'],
                ] as const
              ).map(([modeKey, lbl]) => (
                <button
                  key={modeKey}
                  type="button"
                  onClick={() => setLayoutMode(modeKey)}
                  className={`px-2 py-1 rounded transition-colors ${
                    layoutMode === modeKey
                      ? 'bg-slate-900 text-white'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  {lbl}
                </button>
              ))}
            </div>

            <button
              type="button"
              onClick={() =>
                downloadDeliveryProofSlipsPdf({
                  matrix,
                  archive,
                  logisticsMeta,
                  defaultBagWeightKg,
                  branding,
                  layoutMode,
                })
              }
              disabled={slips.length === 0}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-emerald-700 hover:bg-emerald-800 rounded-md disabled:opacity-40"
            >
              <Download className="w-3.5 h-3.5" />
              Download PDF
            </button>

            <button
              type="button"
              onClick={triggerIsolatedModalPrint}
              disabled={slips.length === 0}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md disabled:opacity-40"
            >
              <Printer className="w-3.5 h-3.5" />
              Print Slips
            </button>

            <button
              type="button"
              onClick={onClose}
              className="p-1.5 text-slate-500 hover:text-slate-900 rounded"
              aria-label="Close Delivery Proof Slips"
            >
              <X className="w-4 h-4" />
            </button>
          </div>
        </div>

        <div className="gd-print-modal-scroll p-4 sm:p-5 overflow-y-auto bg-slate-100/70">
          {slips.length === 0 ? (
            <div className="rounded-lg border border-dashed border-slate-300 bg-white p-8 text-center text-xs text-slate-500">
              Is demand me koi active non-zero party slip nahi hai.
            </div>
          ) : (
            <div className="bg-white border border-slate-200 rounded-lg p-3 sm:p-4 print:border-0 print:p-0">
              <div
                className={`grid ${
                  effectiveCols === 2
                    ? 'grid-cols-1 md:grid-cols-2 print:grid-cols-2 gap-3'
                    : 'grid-cols-1 gap-3'
                }`}
              >
                {slips.map((slip) => (
                  <div
                    key={`${slip.stopNo}-${slip.drCode}-${slip.salesOrder}`}
                    className="relative border-2 border-dashed border-slate-400 rounded-md p-2.5 bg-white text-slate-900 break-inside-avoid flex flex-col justify-between"
                  >
                    <div>
                      {/* Top Header Strip */}
                      <div className="flex items-center justify-between gap-2 bg-slate-100 border-b border-slate-300 -mx-2.5 -mt-2.5 px-2.5 py-1.5 rounded-t">
                        <span className="text-[10px] font-bold uppercase tracking-wider text-slate-800 truncate">
                          {firmTitle} · DELIVERY PROOF SLIP
                        </span>
                        <span className="font-mono-num text-[10px] font-bold px-1.5 py-0.5 rounded bg-slate-900 text-white shrink-0">
                          STOP {slip.stopNo}/{slips.length}
                        </span>
                      </div>

                      {/* Truck / Demand / Date Row */}
                      <div className="mt-2 flex flex-wrap items-center justify-between gap-1 text-[11px] font-mono-num">
                        <div className="font-bold text-slate-900">
                          {matrix.vehicleNo || '—'}{' '}
                          <span className="px-1.5 py-0.2 rounded border border-slate-300 text-[10px] font-semibold">
                            {matrix.colorCode}
                          </span>
                        </div>
                        <div className="text-slate-600 text-[10px]">
                          {matrix.demandId} · {formatDisplayDate(matrix.dateTime)}
                        </div>
                      </div>

                      {/* Party Identity */}
                      <div className="mt-1.5 border-b border-slate-200 pb-1.5">
                        <div className="font-bold text-xs text-slate-950 leading-snug">
                          {slip.partyName}
                        </div>
                        <div className="text-[10px] font-mono-num text-slate-600 flex flex-wrap gap-x-2 gap-y-0.5 mt-0.5">
                          {slip.agNo && <span>AG {slip.agNo}</span>}
                          {slip.drCode && <span>DR {slip.drCode}</span>}
                          {slip.posCode && <span>POS {slip.posCode}</span>}
                          {slip.route && <span>Route {slip.route}</span>}
                          {slip.salesOrder && <span>SO {slip.salesOrder}</span>}
                          {slip.sapObdNo && (
                            <span className="font-semibold text-emerald-800">
                              OBD {slip.sapObdNo}
                            </span>
                          )}
                          {logisticsMeta?.lrChallanNo && (
                            <span>LR {logisticsMeta.lrChallanNo}</span>
                          )}
                        </div>
                      </div>

                      {/* SKU Table */}
                      <table
                        className={`w-full border-collapse mt-1.5 ${
                          isCompactOnePage ? 'text-[10px]' : 'text-[11px]'
                        }`}
                      >
                        <thead>
                          <tr className="bg-slate-50 border-y border-slate-300 text-slate-700">
                            <th className="py-1 px-1.5 text-left font-semibold">Material / SKU</th>
                            <th className="py-1 px-1.5 text-right font-semibold">Bags</th>
                            <th className="py-1 px-1.5 text-right font-semibold">MT</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-100">
                          {slip.skus.map((sk) => (
                            <tr key={`${sk.materialCode}-${sk.description}`}>
                              <td className="py-0.5 px-1.5 text-slate-800 truncate max-w-[230px]">
                                {sk.description}
                              </td>
                              <td className="py-0.5 px-1.5 text-right font-mono-num font-bold text-slate-900">
                                {sk.bags}
                              </td>
                              <td className="py-0.5 px-1.5 text-right font-mono-num text-slate-600">
                                {sk.mt.toFixed(2)}
                              </td>
                            </tr>
                          ))}
                        </tbody>
                        <tfoot>
                          <tr className="bg-slate-100 border-t border-slate-300 font-bold text-slate-950 font-mono-num">
                            <td className="py-1 px-1.5">TOTAL</td>
                            <td className="py-1 px-1.5 text-right">{slip.totalBags} Bags</td>
                            <td className="py-1 px-1.5 text-right">{slip.totalMt.toFixed(2)} MT</td>
                          </tr>
                        </tfoot>
                      </table>
                    </div>

                    {/* Receiver Stamp & Shortage Footer */}
                    <div className="mt-2 pt-1.5 border-t border-slate-300 grid grid-cols-2 gap-2 text-[10px] text-slate-600">
                      <div className="border-r border-slate-200 pr-2 min-h-[34px] flex flex-col justify-between">
                        <span>Shortage / Cut / Remarks:</span>
                        <span className="border-b border-dotted border-slate-400 h-3" />
                      </div>
                      <div className="min-h-[34px] flex flex-col justify-between pl-1">
                        <span>Receiver Stamp &amp; Sign:</span>
                        <span className="text-[9px] text-slate-400">Date / Time: __________</span>
                      </div>
                    </div>
                  </div>
                ))}
              </div>
            </div>
          )}
        </div>
      </div>
    </div>
  );

  return typeof document !== 'undefined' ? createPortal(modalContent, document.body) : modalContent;
};

/* =========================================================
   3. WHAT-IF TRUCK DOWNGRADE / RESIZE SIMULATOR MODAL
   ========================================================= */
interface TruckDowngradeModalProps {
  open: boolean;
  onClose: () => void;
  matrix: DemandMatrixData | null;
  defaultBagWeightKg: number;
  onApplyResizeAndSplit: (
    movedRowIndices: number[],
    newCapMt: number,
    newMaxBags: number,
    splitVehicleNo: string
  ) => void;
}

export const TruckDowngradeModal: React.FC<TruckDowngradeModalProps> = ({
  open,
  onClose,
  matrix,
  defaultBagWeightKg,
  onApplyResizeAndSplit,
}) => {
  const [targetCapMt, setTargetCapMt] = useState(16);
  const [targetMaxBags, setTargetMaxBags] = useState(0);
  const [splitVehicleNo, setSplitVehicleNo] = useState('');

  const sim = useMemo(() => {
    if (!open || !matrix) return null;
    return simulateTruckDowngrade({
      matrix,
      targetCapMt,
      targetMaxBags,
      defaultBagWeightKg,
    });
  }, [open, matrix, targetCapMt, targetMaxBags, defaultBagWeightKg]);

  if (!open || !matrix || !sim) return null;

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/50 backdrop-blur-[1px] flex items-center justify-center p-4">
      <div className="bg-white border border-slate-200 rounded-xl shadow-2xl w-full max-w-2xl max-h-[90vh] flex flex-col overflow-hidden">
        <div className="px-5 py-3.5 border-b border-slate-200 bg-slate-50 flex items-center justify-between shrink-0">
          <div>
            <h2 className="text-base font-semibold text-slate-900 flex items-center gap-2">
              <Scale className="w-4 h-4 text-amber-600" />
              What-If Truck Resize / Downgrade Simulator
            </h2>
            <p className="text-xs text-slate-500 mt-0.5">
              Agar badi gaadi cancel hokar chhoti aaye (e.g. 21 MT → 16 MT), to tail stops ko seedhe
              new truck me split karein.
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-1.5 text-slate-500 hover:text-slate-900 rounded"
            aria-label="Close Resize Simulator"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="p-5 space-y-4 text-xs overflow-y-auto flex-1">
          <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
            <div>
              <label className="block font-medium text-slate-700 mb-1">New Truck Cap (MT)</label>
              <input
                type="number"
                min={1}
                step={0.5}
                value={targetCapMt}
                onChange={(e) => setTargetCapMt(Math.max(1, Number(e.target.value) || 16))}
                className="w-full px-3 py-1.5 border border-slate-300 rounded-md font-mono-num font-semibold"
              />
            </div>
            <div>
              <label className="block font-medium text-slate-700 mb-1">
                Max Body Bags (0 = off)
              </label>
              <input
                type="number"
                min={0}
                step={10}
                value={targetMaxBags}
                onChange={(e) => setTargetMaxBags(Math.max(0, Number(e.target.value) || 0))}
                className="w-full px-3 py-1.5 border border-slate-300 rounded-md font-mono-num"
              />
            </div>
            <div>
              <label className="block font-medium text-slate-700 mb-1">
                Overflow New Gaadi No
              </label>
              <input
                type="text"
                value={splitVehicleNo}
                onChange={(e) => setSplitVehicleNo(e.target.value.toUpperCase())}
                placeholder="e.g. PB10XY9988"
                className="w-full px-3 py-1.5 border border-slate-300 rounded-md font-mono-num uppercase"
              />
            </div>
          </div>

          <div className="grid grid-cols-3 gap-3 bg-slate-50 border border-slate-200 rounded-lg p-3">
            <div>
              <div className="text-[11px] text-slate-500">Current Truck</div>
              <div className="font-mono-num font-bold text-slate-900">
                {sim.currentMt.toFixed(2)} MT · {sim.currentBags} bags
              </div>
            </div>
            <div>
              <div className="text-[11px] text-emerald-700">Kept on {matrix.vehicleNo}</div>
              <div className="font-mono-num font-bold text-emerald-700">
                {sim.keptMt.toFixed(2)} MT · {sim.keptBags} bags
              </div>
            </div>
            <div>
              <div className="text-[11px] text-amber-700">Overflow to Split</div>
              <div className="font-mono-num font-bold text-amber-700">
                {sim.movedMt.toFixed(2)} MT · {sim.movedBags} bags ({sim.movedParties.length} stops)
              </div>
            </div>
          </div>

          {sim.movedParties.length === 0 ? (
            <div className="p-3 bg-emerald-50 border border-emerald-200 rounded text-emerald-800">
              Current load already fits inside {sim.targetCapMt} MT! No rows need to be split.
            </div>
          ) : (
            <div className="max-h-52 overflow-y-auto border border-slate-200 rounded-lg divide-y divide-slate-100">
              {sim.movedParties.map((p) => (
                <div key={p.rowIndex} className="px-3 py-2 flex items-center justify-between">
                  <div>
                    <strong className="text-slate-900">{p.partyName}</strong>{' '}
                    <span className="font-mono-num text-slate-500">
                      ({p.agNo ? `AG ${p.agNo}` : p.drCode})
                    </span>
                  </div>
                  <div className="font-mono-num font-semibold text-amber-800">
                    {p.qty} bags · {p.mt.toFixed(2)} MT
                  </div>
                </div>
              ))}
            </div>
          )}

          <div className="flex justify-end gap-2 pt-2 border-t border-slate-200">
            <button
              type="button"
              onClick={onClose}
              className="px-3 py-1.5 text-xs font-medium text-slate-700 border border-slate-300 rounded-md hover:bg-slate-50"
            >
              Cancel
            </button>
            <button
              type="button"
              disabled={sim.movedRowIndices.length === 0 || !splitVehicleNo.trim()}
              onClick={() => {
                onApplyResizeAndSplit(
                  sim.movedRowIndices,
                  targetCapMt,
                  targetMaxBags,
                  splitVehicleNo.trim().toUpperCase()
                );
                onClose();
              }}
              className="inline-flex items-center gap-1.5 px-4 py-1.5 text-xs font-semibold text-white bg-indigo-700 hover:bg-indigo-800 rounded-md disabled:opacity-45"
            >
              <GitFork className="w-3.5 h-3.5" />
              Resize &amp; Split {sim.movedParties.length} Stops to New Truck
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};

/* =========================================================
   4. CROSS-DEMAND BORROW / SWAP STOCK MODAL
   ========================================================= */
interface BorrowStockModalProps {
  open: boolean;
  onClose: () => void;
  matrix: DemandMatrixData | null;
  shortVariants: VariantShortageInfo[];
  archive: ArchiveRecord[];
  onExecuteBorrow: (params: {
    fromDemandId: string;
    toDemandId: string;
    materialCode: string;
    borrowQty: number;
  }) => void;
}

export const BorrowStockModal: React.FC<BorrowStockModalProps> = ({
  open,
  onClose,
  matrix,
  shortVariants,
  archive,
  onExecuteBorrow,
}) => {
  const [selectedSku, setSelectedSku] = useState('');
  const [borrowQtyMap, setBorrowQtyMap] = useState<Record<string, number>>({});

  const effectiveSku = useMemo(() => {
    const candidates =
      shortVariants.length > 0
        ? shortVariants.map((v) => v.materialCode)
        : (matrix?.products || []).map((p) => p.materialCode);
    if (
      selectedSku &&
      candidates.some((c) => c.toUpperCase() === selectedSku.toUpperCase())
    ) {
      return selectedSku;
    }
    return candidates[0] || '';
  }, [selectedSku, shortVariants, matrix]);

  const sources = useMemo(() => {
    if (!open || !matrix || !effectiveSku) return [];
    return findBorrowableDemandsForSku({
      targetDemandId: matrix.demandId,
      materialCode: effectiveSku,
      archive,
    });
  }, [open, matrix, effectiveSku, archive]);

  if (!open || !matrix) return null;

  const activeVariant = shortVariants.find(
    (v) => v.materialCode.toUpperCase() === effectiveSku.toUpperCase()
  );

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/50 backdrop-blur-[1px] flex items-center justify-center p-4">
      <div className="bg-white border border-slate-200 rounded-xl shadow-2xl w-full max-w-2xl max-h-[90vh] flex flex-col overflow-hidden">
        <div className="px-5 py-3.5 border-b border-slate-200 bg-slate-50 flex items-center justify-between shrink-0">
          <div>
            <h2 className="text-base font-semibold text-slate-900 flex items-center gap-2">
              <ArrowRightLeft className="w-4 h-4 text-blue-700" />
              Borrow / Swap Stock from Other Un-Punched Demand
            </h2>
            <p className="text-xs text-slate-500 mt-0.5">
              Gate par ready gaadi ({matrix.vehicleNo}) ke liye baad me nikalne wali un-punched gaadi
              se material borrow karein.
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-1.5 text-slate-500 hover:text-slate-900 rounded"
            aria-label="Close Borrow Modal"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="p-5 space-y-4 text-xs overflow-y-auto flex-1">
          <div>
            <label className="block font-medium text-slate-700 mb-1">Select Short Material</label>
            <select
              value={effectiveSku}
              onChange={(e) => setSelectedSku(e.target.value)}
              className="w-full px-3 py-2 border border-slate-300 rounded-md font-medium"
            >
              {shortVariants.map((v) => (
                <option key={v.materialCode} value={v.materialCode}>
                  {v.productDescription} ({v.materialCode}) — Short: {v.shortageQty} bags
                </option>
              ))}
              {shortVariants.length === 0 &&
                matrix.products.map((p) => (
                  <option key={p.key} value={p.materialCode}>
                    {p.productDescription} ({p.materialCode})
                  </option>
                ))}
            </select>
          </div>

          {activeVariant && (
            <div className="bg-amber-50 border border-amber-200 rounded px-3 py-2 text-amber-900">
              Need <strong>{activeVariant.demandQty}</strong> bags · Ready FG Avail{' '}
              <strong>{activeVariant.fgAvailableForDemand ?? 0}</strong> · Short{' '}
              <strong className="text-red-700">−{activeVariant.shortageQty} bags</strong>
            </div>
          )}

          {sources.length === 0 ? (
            <div className="p-4 border border-dashed border-slate-300 rounded-lg text-center text-slate-500">
              Kisi doosri un-punched demand me iss material ka stock reserved nahi mila.
            </div>
          ) : (
            <div className="max-h-64 overflow-y-auto border border-slate-200 rounded-lg divide-y divide-slate-200">
              {sources.map((src) => {
                const defaultBorrow = activeVariant
                  ? Math.min(src.availableQtyInDemand, activeVariant.shortageQty)
                  : src.availableQtyInDemand;
                const val = borrowQtyMap[src.demandId] ?? defaultBorrow;
                return (
                  <div
                    key={src.demandId}
                    className="px-3.5 py-2.5 flex flex-wrap items-center justify-between gap-3"
                  >
                    <div>
                      <div className="font-semibold text-slate-900">
                        {src.vehicleNo}{' '}
                        <span className="font-mono-num text-slate-500">
                          ({src.demandId} · {src.colorCode})
                        </span>
                      </div>
                      <div className="text-[11px] text-slate-500">
                        Route {src.route || 'ALL'} · Reserved: <strong>{src.availableQtyInDemand} bags</strong>
                      </div>
                    </div>
                    <div className="flex items-center gap-2">
                      <input
                        type="number"
                        min={1}
                        max={src.availableQtyInDemand}
                        value={val}
                        onChange={(e) =>
                          setBorrowQtyMap((prev) => ({
                            ...prev,
                            [src.demandId]: Math.max(
                              1,
                              Math.min(src.availableQtyInDemand, Number(e.target.value) || 1)
                            ),
                          }))
                        }
                        className="w-20 px-2 py-1 border border-slate-300 rounded font-mono-num text-right"
                      />
                      <button
                        type="button"
                        onClick={() => {
                          onExecuteBorrow({
                            fromDemandId: src.demandId,
                            toDemandId: matrix.demandId,
                            materialCode: effectiveSku,
                            borrowQty: val,
                          });
                          onClose();
                        }}
                        className="px-3 py-1.5 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md whitespace-nowrap"
                      >
                        Borrow {val} Bags
                      </button>
                    </div>
                  </div>
                );
              })}
            </div>
          )}
        </div>
      </div>
    </div>
  );
};

/* =========================================================
   5. SAP BULK OBD PASTE-BACK AUTO-MATCH MODAL
   ========================================================= */
interface SapBulkObdPasteModalProps {
  open: boolean;
  onClose: () => void;
  archive: ArchiveRecord[];
  onApplyBulkObdMatches: (pairs: Array<{ demandId: string; obdNo: string }>) => void;
}

export const SapBulkObdPasteModal: React.FC<SapBulkObdPasteModalProps> = ({
  open,
  onClose,
  archive,
  onApplyBulkObdMatches,
}) => {
  const [rawText, setRawText] = useState('');
  const parsed = useMemo(() => parseBulkSapObdPaste(rawText, archive), [rawText, archive]);

  if (!open) return null;

  const totalDemandsMatched = new Set(parsed.matches.flatMap((m) => m.matchedDemandIds)).size;

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/50 backdrop-blur-[1px] flex items-center justify-center p-4">
      <div className="bg-white border border-slate-200 rounded-xl shadow-2xl w-full max-w-2xl max-h-[90vh] flex flex-col overflow-hidden">
        <div className="px-5 py-3.5 border-b border-slate-200 bg-slate-50 flex items-center justify-between shrink-0">
          <div>
            <h2 className="text-base font-semibold text-slate-900 flex items-center gap-2">
              <ClipboardCheck className="w-4 h-4 text-emerald-700" />
              SAP Bulk OBD Paste-Back Auto-Match
            </h2>
            <p className="text-xs text-slate-500 mt-0.5">
              SAP se Sales Order (ya Demand ID) aur OBD Number ek sath paste karein — app matching
              demands ko 1 click me SAP Punched mark kar dega.
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-1.5 text-slate-500 hover:text-slate-900 rounded"
            aria-label="Close Bulk OBD Paste Modal"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="p-5 space-y-4 text-xs overflow-y-auto flex-1">
          <textarea
            rows={5}
            value={rawText}
            onChange={(e) => setRawText(e.target.value)}
            placeholder={`Paste from Excel / SAP (har line me SO aur OBD):\n10452310\t8002145501\n10452311\t8002145502`}
            className="w-full px-3 py-2 border border-slate-300 rounded-lg font-mono-num focus:outline-none focus:ring-2 focus:ring-blue-600"
          />

          <div className="flex flex-wrap items-center justify-between gap-2 text-[11px] bg-slate-50 border border-slate-200 rounded px-3 py-2">
            <span>
              Matched Demands: <strong className="text-emerald-700">{totalDemandsMatched}</strong>{' '}
              (OBDs: <strong>{parsed.matches.length}</strong>)
            </span>
            {parsed.unmatchedLines.length > 0 && (
              <span className="text-amber-700">
                Unmatched Lines: <strong>{parsed.unmatchedLines.length}</strong>
              </span>
            )}
          </div>

          {parsed.matches.length > 0 && (
            <div className="max-h-48 overflow-y-auto border border-slate-200 rounded-lg divide-y divide-slate-100">
              {parsed.matches.map((m) => (
                <div key={m.obdNo} className="px-3 py-2 flex items-center justify-between">
                  <div>
                    <span className="font-mono-num font-bold text-emerald-700">OBD {m.obdNo}</span>{' '}
                    <span className="text-slate-500">← Token {m.token}</span>
                  </div>
                  <div className="font-mono-num text-slate-800">
                    {m.matchedVehicles.join(', ')} ({m.matchedDemandIds.length} demand)
                  </div>
                </div>
              ))}
            </div>
          )}

          <div className="flex justify-end gap-2 pt-2 border-t border-slate-200">
            <button
              type="button"
              onClick={onClose}
              className="px-3 py-1.5 text-xs font-medium text-slate-700 border border-slate-300 rounded-md"
            >
              Cancel
            </button>
            <button
              type="button"
              disabled={parsed.matches.length === 0}
              onClick={() => {
                const pairs: Array<{ demandId: string; obdNo: string }> = [];
                for (const m of parsed.matches) {
                  for (const id of m.matchedDemandIds) {
                    pairs.push({ demandId: id, obdNo: m.obdNo });
                  }
                }
                onApplyBulkObdMatches(pairs);
                onClose();
              }}
              className="px-4 py-1.5 text-xs font-semibold text-white bg-emerald-700 hover:bg-emerald-800 rounded-md disabled:opacity-45"
            >
              Mark {totalDemandsMatched} Demand(s) SAP Punched
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};

/* =========================================================
   6. END-OF-DAY GUIDED CLOSING & MORNING READY WIZARD
   ========================================================= */
interface EodClosingWizardModalProps {
  open: boolean;
  onClose: () => void;
  archive: ArchiveRecord[];
  cleanedData: CleanedOrderRow[];
  demandMeta: Record<string, DemandLogisticsMeta>;
  productionReceipts: FgProductionReceipt[];
  millPipeline: MillPipelineBatch[];
  fgStock?: FgStockItem[];
  openingBaselineBags?: number;
  onCopyHandoverSummary: () => void;
  onDownloadArchiveBackup: () => void;
  onSaveBackupSnapshot: (name: string) => void;
  onOpenMarkObd: (demandId?: string) => void;
  onOpenSapReconciler?: () => void;
}

export const EodClosingWizardModal: React.FC<EodClosingWizardModalProps> = ({
  open,
  onClose,
  archive,
  cleanedData,
  demandMeta,
  productionReceipts,
  millPipeline,
  fgStock = [],
  openingBaselineBags = 0,
  onCopyHandoverSummary,
  onDownloadArchiveBackup,
  onSaveBackupSnapshot,
  onOpenMarkObd,
  onOpenSapReconciler,
}) => {
  const [snapName, setSnapName] = useState(
    () => `EOD Closing ${new Date().toLocaleDateString('en-IN')}`
  );

  const stats = useMemo(() => {
    const todayIso = localDateIso();
    const demandMap = new Map<
      string,
      {
        vehicleNo: string;
        route: string;
        qty: number;
        punched: boolean;
        stage: string;
        dateIso: string;
        isPostponed: boolean;
      }
    >();
    for (const r of archive) {
      const rowPunched =
        Boolean(r.sapObdNo?.trim()) || /SAP\s*PUNCHED|BILLED/i.test(r.status || '');
      const metaEntry = getDemandMetaEntry(demandMeta, r.demandId);
      const isPostponed = metaEntry?.carryForwardStatus === 'POSTPONED_HOLD';
      const dIso = normalizeDateIso(r.dateTime) || todayIso;
      let d = demandMap.get(r.demandId);
      if (!d) {
        d = {
          vehicleNo: r.vehicleNo,
          route: r.route,
          qty: 0,
          punched: rowPunched,
          stage: metaEntry?.dockStage || 'PLANNED',
          dateIso: dIso,
          isPostponed,
        };
        demandMap.set(r.demandId, d);
      } else {
        d.punched = d.punched || rowPunched;
      }
      d.qty += Number(r.qty) || 0;
    }
    const entries = Array.from(demandMap.entries());
    const todayEntries = entries.filter(([, d]) => d.dateIso === todayIso && !d.isPostponed);
    const todayUnpunched = todayEntries.filter(([, d]) => !d.punched);
    const olderOrHoldUnpunched = entries.filter(
      ([, d]) => !d.punched && (d.dateIso !== todayIso || d.isPostponed)
    );
    const unpunched = entries.filter(([, d]) => !d.punched);
    const inPlant = entries.filter(([, d]) => d.stage !== 'OUT');
    const openBags = cleanedData.reduce((s, r) => s + (Number(r.openQuantity) || 0), 0);
    const prodBags = productionReceipts.reduce((s, p) => s + (Number(p.producedQty) || 0), 0);
    const activePipe = millPipeline.filter(
      (b) => b.status === 'SCHEDULED' || b.status === 'MILLING'
    ).length;

    const fgVariance = computeEodFgVarianceSummary({
      archive,
      fgStock,
      productionReceipts,
      openingBaselineBags,
    });

    return {
      todayIso,
      totalDemands: entries.length,
      todayTotalDemands: todayEntries.length,
      todayUnpunched,
      olderOrHoldUnpunched,
      unpunched,
      inPlant,
      openBags,
      prodBags,
      activePipe,
      fgVariance,
    };
  }, [
    archive,
    cleanedData,
    demandMeta,
    productionReceipts,
    millPipeline,
    fgStock,
    openingBaselineBags,
  ]);

  if (!open) return null;

  const displayTotal = stats.todayTotalDemands > 0 ? stats.todayTotalDemands : stats.totalDemands;
  const displayUnpunched =
    stats.todayTotalDemands > 0 ? stats.todayUnpunched : stats.unpunched;
  const displayPunchedCount = Math.max(0, displayTotal - displayUnpunched.length);

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/50 backdrop-blur-[1px] flex items-center justify-center p-4">
      <div className="bg-white border border-slate-200 rounded-xl shadow-2xl w-full max-w-2xl max-h-[90vh] flex flex-col overflow-hidden">
        <div className="px-5 py-3.5 border-b border-slate-200 bg-slate-50 flex items-center justify-between shrink-0">
          <div>
            <h2 className="text-base font-semibold text-slate-900 flex items-center gap-2">
              <CheckCircle2 className="w-4 h-4 text-blue-700" />
              End-of-Day Guided Closing &amp; Morning Ready Check
            </h2>
            <p className="text-xs text-slate-500 mt-0.5">
              Din khatam karne se pehle SAP OBD pending gaadiyan check karein, backup save karein aur
              shift handover copy karein.
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-1.5 text-slate-500 hover:text-slate-900 rounded"
            aria-label="Close EOD Wizard"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="p-5 space-y-4 text-xs overflow-y-auto flex-1">
          {/* Step 1: SAP OBD Check */}
          <div className="border border-slate-200 rounded-lg p-3.5 space-y-2">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <strong className="text-slate-900">
                Step 1 · {stats.todayTotalDemands > 0 ? "Today's SAP OBD Status" : 'SAP OBD Status'} ({displayPunchedCount}/
                {displayTotal} Punched)
              </strong>
              <div className="flex items-center gap-3">
                {onOpenSapReconciler && (
                  <button
                    type="button"
                    onClick={() => {
                      onClose();
                      onOpenSapReconciler();
                    }}
                    className="text-emerald-700 font-semibold hover:underline"
                  >
                    VL06O Auto-Reco →
                  </button>
                )}
                {displayUnpunched.length > 0 && (
                  <button
                    type="button"
                    onClick={() => {
                      onClose();
                      onOpenMarkObd(displayUnpunched[0]?.[0] || '');
                    }}
                    className="text-blue-700 font-semibold hover:underline"
                  >
                    Mark OBD Now →
                  </button>
                )}
              </div>
            </div>
            {displayUnpunched.length === 0 ? (
              <div className="text-emerald-700 font-medium">
                {stats.todayTotalDemands > 0
                  ? 'Aaj ki sabhi active demands me SAP OBD punched hai!'
                  : 'All archived demands have SAP OBD punched!'}
              </div>
            ) : (
              <div className="text-amber-900 bg-amber-50 border border-amber-200 rounded px-3 py-2 space-y-1.5">
                <div>
                  {displayUnpunched.length} {stats.todayTotalDemands > 0 ? 'today ' : ''}demand(s) still SAP Pending (click Gaadi to Mark OBD):
                </div>
                <div className="flex flex-wrap gap-1.5">
                  {displayUnpunched.slice(0, 8).map(([demId, d]) => (
                    <button
                      key={demId}
                      type="button"
                      onClick={() => {
                        onClose();
                        onOpenMarkObd(demId);
                      }}
                      className="px-2 py-0.5 rounded bg-white border border-amber-300 hover:bg-amber-100 font-mono-num font-semibold text-amber-950"
                      title={`${demId} (${d.qty} bags)`}
                    >
                      {d.vehicleNo} ({d.qty}b)
                    </button>
                  ))}
                </div>
              </div>
            )}
            {stats.todayTotalDemands > 0 && stats.olderOrHoldUnpunched.length > 0 && (
              <div className="text-[11px] text-slate-600 bg-slate-50 border border-slate-200 rounded px-2.5 py-1.5 flex flex-wrap items-center justify-between gap-2">
                <span>
                  Note: {stats.olderOrHoldUnpunched.length} backdate / postponed-hold demand(s) abhi OBD pending hain (
                  {stats.olderOrHoldUnpunched
                    .slice(0, 4)
                    .map(([, d]) => `${d.vehicleNo} [${formatDisplayDate(d.dateIso)}]`)
                    .join(', ')}
                  {stats.olderOrHoldUnpunched.length > 4 ? '…' : ''}).
                </span>
                <button
                  type="button"
                  onClick={() => {
                    onClose();
                    onOpenMarkObd(stats.olderOrHoldUnpunched[0]?.[0] || '');
                  }}
                  className="text-blue-700 font-semibold hover:underline shrink-0"
                >
                  Punch Old/Hold →
                </button>
              </div>
            )}
          </div>

          {/* Step 2: Carryforward & Dock Check */}
          <div className="border border-slate-200 rounded-lg p-3.5 grid grid-cols-3 gap-3 bg-slate-50">
            <div>
              <div className="text-[11px] text-slate-500">Carryforward Open Pending</div>
              <div className="font-mono-num font-bold text-slate-900 text-sm">
                {stats.openBags.toLocaleString()} bags
              </div>
            </div>
            <div>
              <div className="text-[11px] text-slate-500">Trucks Still Inside Plant</div>
              <div className="font-mono-num font-bold text-slate-900 text-sm">
                {stats.inPlant.length} trucks
              </div>
            </div>
            <div>
              <div className="text-[11px] text-slate-500">Today Mill Output / Active Pipe</div>
              <div className="font-mono-num font-bold text-emerald-700 text-sm">
                +{stats.prodBags} / {stats.activePipe} queue
              </div>
            </div>
          </div>

          {/* Step 2B: EOD Physical FG Variance Check */}
          <div className="border border-slate-200 rounded-lg p-3.5 space-y-2">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <strong className="text-slate-900">
                Daily FG Variance Check (Opening + Mill - Dispatched vs Current FG)
              </strong>
              {stats.fgVariance.hasOpeningBaseline ? (
                <span
                  className={`px-2 py-0.5 rounded font-mono-num font-bold text-[11px] ${
                    stats.fgVariance.physicalVsExpectedDiffBags === 0
                      ? 'bg-emerald-100 text-emerald-800'
                      : Math.abs(stats.fgVariance.physicalVsExpectedDiffBags) <= 20
                      ? 'bg-amber-100 text-amber-900'
                      : 'bg-red-100 text-red-800'
                  }`}
                >
                  Variance: {stats.fgVariance.physicalVsExpectedDiffBags >= 0 ? '+' : ''}
                  {stats.fgVariance.physicalVsExpectedDiffBags} bags
                </span>
              ) : (
                <span className="text-[11px] text-slate-500">
                  Morning FG import karein for opening baseline
                </span>
              )}
            </div>
            <div className="grid grid-cols-2 sm:grid-cols-5 gap-2 text-[11px] bg-slate-50 border border-slate-200 rounded p-2">
              <div>
                <div className="text-slate-500">Opening Baseline</div>
                <div className="font-mono-num font-bold text-slate-900">
                  {stats.fgVariance.openingBags.toLocaleString()}
                </div>
              </div>
              <div>
                <div className="text-slate-500">+ Mill Prod</div>
                <div className="font-mono-num font-bold text-emerald-700">
                  +{stats.fgVariance.producedTodayBags.toLocaleString()}
                </div>
              </div>
              <div>
                <div className="text-slate-500">- Dispatched (All)</div>
                <div className="font-mono-num font-bold text-blue-700">
                  -{stats.fgVariance.dispatchedPlannedBags.toLocaleString()}
                </div>
              </div>
              <div>
                <div className="text-slate-500">Expected Closing</div>
                <div className="font-mono-num font-bold text-slate-900">
                  {stats.fgVariance.expectedClosingBags.toLocaleString()}
                </div>
              </div>
              <div>
                <div className="text-slate-500">Live FG Sheet</div>
                <div className="font-mono-num font-bold text-slate-900">
                  {stats.fgVariance.currentClosingFgBags.toLocaleString()}
                </div>
              </div>
            </div>
          </div>

          {/* Step 3: Save Snapshot, Export Backup, Copy Handover */}
          <div className="border border-slate-200 rounded-lg p-3.5 space-y-2.5">
            <strong className="text-slate-900 block">
              Step 3 · Backup Snapshot &amp; Shift Handover
            </strong>
            <div className="flex flex-wrap items-center gap-2">
              <input
                type="text"
                value={snapName}
                onChange={(e) => setSnapName(e.target.value)}
                className="flex-1 min-w-[180px] px-3 py-1.5 border border-slate-300 rounded-md"
              />
              <button
                type="button"
                onClick={() => onSaveBackupSnapshot(snapName.trim() || 'EOD Backup')}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md"
              >
                <DatabaseBackup className="w-3.5 h-3.5" />
                Save Snapshot
              </button>
              <button
                type="button"
                onClick={onDownloadArchiveBackup}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 font-semibold text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md"
              >
                Download .xlsx
              </button>
              <button
                type="button"
                onClick={onCopyHandoverSummary}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 font-semibold text-emerald-800 bg-emerald-50 border border-emerald-300 hover:bg-emerald-100 rounded-md"
              >
                <Copy className="w-3.5 h-3.5" />
                Copy Handover Slip
              </button>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};

/* =========================================================
   7. PENDING EXCEL DIFF MODAL (SHOWN AFTER MID-DAY UPLOAD)
   ========================================================= */
interface PendingDiffModalProps {
  open: boolean;
  onClose: () => void;
  diff: PendingDiffSummary | null;
  onOpenFullDiffHub: () => void;
}

export const PendingDiffModal: React.FC<PendingDiffModalProps> = ({
  open,
  onClose,
  diff,
  onOpenFullDiffHub,
}) => {
  if (!open || !diff) return null;

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/50 backdrop-blur-[1px] flex items-center justify-center p-4">
      <div className="bg-white border border-slate-200 rounded-xl shadow-2xl w-full max-w-3xl max-h-[85vh] flex flex-col overflow-hidden">
        <div className="px-5 py-3.5 border-b border-slate-200 bg-slate-50 flex items-center justify-between">
          <div>
            <h2 className="text-base font-semibold text-slate-900 flex items-center gap-2">
              <PackagePlus className="w-4 h-4 text-blue-700" />
              Pending Upload Diff — Pichhle Upload Se Kya Badla
            </h2>
            <p className="text-xs text-slate-500 mt-0.5">
              File: <strong>{diff.fileName}</strong> · Morning FG Stock &amp; Daytime Mill
              Production bilkul safe aur unchanged hain.
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-1.5 text-slate-500 hover:text-slate-900 rounded"
            aria-label="Close Diff Modal"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="p-5 overflow-y-auto space-y-4 text-xs">
          <div className="grid grid-cols-2 sm:grid-cols-4 gap-3 bg-slate-50 border border-slate-200 rounded-lg p-3">
            <div>
              <div className="text-[11px] text-emerald-700">+ New Orders Added</div>
              <div className="font-mono-num font-bold text-base text-emerald-700">
                {diff.addedCount} lines (+{diff.addedQty})
              </div>
            </div>
            <div>
              <div className="text-[11px] text-red-700">− Removed / Invoiced in SAP</div>
              <div className="font-mono-num font-bold text-base text-red-700">
                {diff.removedCount} lines (−{diff.removedQty})
              </div>
            </div>
            <div>
              <div className="text-[11px] text-amber-700">~ Qty Changed in SAP</div>
              <div className="font-mono-num font-bold text-base text-amber-700">
                {diff.changedCount} lines
              </div>
            </div>
            <div>
              <div className="text-[11px] text-slate-500">Net Open Qty Change</div>
              <div className="font-mono-num font-bold text-base text-slate-900">
                {diff.netDeltaQty >= 0 ? `+${diff.netDeltaQty}` : diff.netDeltaQty} bags
              </div>
            </div>
          </div>

          {diff.items.length === 0 ? (
            <div className="p-4 text-center text-slate-500 border border-dashed border-slate-300 rounded">
              Exact same pending orders as prior file (0 quantity changes).
            </div>
          ) : (
            <div className="max-h-72 overflow-y-auto border border-slate-200 rounded-lg">
              <table className="w-full border-collapse text-[11px]">
                <thead className="bg-slate-100 sticky top-0">
                  <tr>
                    <th className="px-2.5 py-2 text-left">Change</th>
                    <th className="px-2.5 py-2 text-left">Sales Order / DR</th>
                    <th className="px-2.5 py-2 text-left">Party (Route)</th>
                    <th className="px-2.5 py-2 text-left">Material</th>
                    <th className="px-2.5 py-2 text-right">Prev</th>
                    <th className="px-2.5 py-2 text-right">New</th>
                    <th className="px-2.5 py-2 text-right">Delta</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {diff.items.slice(0, 120).map((it, i) => (
                    <tr key={`${it.salesOrder}_${it.materialCode}_${i}`}>
                      <td className="px-2.5 py-1.5 font-semibold">
                        <span
                          className={
                            it.kind === 'ADDED' || it.kind === 'INCREASED'
                              ? 'text-emerald-700'
                              : it.kind === 'REMOVED'
                              ? 'text-red-700'
                              : 'text-amber-700'
                          }
                        >
                          {it.kind}
                        </span>
                      </td>
                      <td className="px-2.5 py-1.5 font-mono-num">
                        {it.salesOrder || '—'} · {it.drCode}
                      </td>
                      <td className="px-2.5 py-1.5 truncate max-w-[180px]">
                        {it.partyName} ({it.route || '—'})
                      </td>
                      <td className="px-2.5 py-1.5 truncate max-w-[180px]">
                        {it.productDescription}
                      </td>
                      <td className="px-2.5 py-1.5 text-right font-mono-num">{it.prevQty}</td>
                      <td className="px-2.5 py-1.5 text-right font-mono-num">{it.newQty}</td>
                      <td
                        className={`px-2.5 py-1.5 text-right font-mono-num font-bold ${
                          it.deltaQty >= 0 ? 'text-emerald-700' : 'text-red-700'
                        }`}
                      >
                        {it.deltaQty >= 0 ? `+${it.deltaQty}` : it.deltaQty}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}

          <div className="flex justify-between items-center pt-2 border-t border-slate-200">
            <span className="text-[11px] text-slate-500 flex items-center gap-1">
              <AlertTriangle className="w-3.5 h-3.5 text-emerald-600" />
              {formatDisplayDateTime(diff.comparedAtIso)}
            </span>
            <div className="flex gap-2">
              <button
                type="button"
                onClick={() => {
                  onClose();
                  onOpenFullDiffHub();
                }}
                className="px-3 py-1.5 text-xs font-medium text-blue-700 border border-blue-200 bg-blue-50 hover:bg-blue-100 rounded-md"
              >
                Open in Ops Hub
              </button>
              <button
                type="button"
                onClick={onClose}
                className="px-4 py-1.5 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md"
              >
                Done
              </button>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};

/* =========================================================
   8. BATCH A5 DRIVER CHALLAN PRINT MODAL (MULTI-TRUCK)
   ========================================================= */
interface BatchA5ChallanModalProps {
  open: boolean;
  onClose: () => void;
  matrices: DemandMatrixData[];
  demandMeta: Record<string, DemandLogisticsMeta>;
  archive: ArchiveRecord[];
  defaultBagWeightKg: number;
  branding?: WorkspaceBrandingConfig;
}

export const BatchA5ChallanModal: React.FC<BatchA5ChallanModalProps> = ({
  open,
  onClose,
  matrices,
  demandMeta,
  archive,
  defaultBagWeightKg,
  branding,
}) => {
  const [filterMode, setFilterMode] = useState<'TODAY' | 'ALL'>('TODAY');
  const [qrMap, setQrMap] = useState<Record<string, string>>({});

  const visibleMatrices = useMemo(() => {
    if (!open) return [];
    const todayKey = todayDateIso();
    const list =
      filterMode === 'TODAY'
        ? matrices.filter((m) => {
            const parsed = m.dateTime ? new Date(m.dateTime) : null;
            const dateKey =
              parsed && !Number.isNaN(parsed.getTime())
                ? localDateIso(parsed)
                : (m.dateTime || '').slice(0, 10);
            return dateKey === todayKey;
          })
        : matrices;
    return list.length > 0 || filterMode === 'ALL' ? list : matrices;
  }, [open, matrices, filterMode]);

  useEffect(() => {
    if (!open || visibleMatrices.length === 0) return;
    let cancelled = false;
    void Promise.all(
      visibleMatrices.map(async (m) => {
        const obd =
          archive.find((r) => r.demandId === m.demandId && r.sapObdNo?.trim())?.sapObdNo || '';
        const res = await generateDemandDownloadQr({
          matrix: m,
          obdNo: obd,
          logisticsMeta: getDemandMetaEntry(demandMeta, m.demandId),
        });
        const url =
          res.dataUrl ||
          (res.modules.length > 0 ? renderModulesToSvgDataUrl(res.modules, 2) : '');
        return [m.demandId, url] as const;
      })
    ).then((pairs) => {
      if (cancelled) return;
      const next: Record<string, string> = {};
      for (const [id, url] of pairs) {
        if (url) next[id] = url;
      }
      setQrMap(next);
    });
    return () => {
      cancelled = true;
    };
  }, [open, visibleMatrices, archive, demandMeta]);

  if (!open) return null;

  const modalContent = (
    <div className="gd-print-modal-root fixed inset-0 z-50 bg-slate-900/50 backdrop-blur-[1px] flex items-center justify-center p-4">
      <div className="gd-print-modal-dialog bg-white border border-slate-200 rounded-xl shadow-2xl w-full max-w-4xl max-h-[92vh] flex flex-col overflow-hidden">
        <div className="no-print px-5 py-3 border-b border-slate-200 bg-slate-50 flex flex-wrap items-center justify-between gap-2">
          <div className="flex items-center gap-2">
            <QrCode className="w-4 h-4 text-blue-700" />
            <h2 className="text-sm font-semibold text-slate-900">
              Batch A5 Driver Gate Challans ({visibleMatrices.length} Trucks)
            </h2>
          </div>
          <div className="flex flex-wrap items-center gap-2">
            <div className="inline-flex rounded-md border border-slate-300 bg-white p-0.5 text-xs">
              <button
                type="button"
                onClick={() => setFilterMode('TODAY')}
                className={`px-2.5 py-1 rounded font-medium ${
                  filterMode === 'TODAY' ? 'bg-slate-900 text-white' : 'text-slate-700'
                }`}
              >
                Today
              </button>
              <button
                type="button"
                onClick={() => setFilterMode('ALL')}
                className={`px-2.5 py-1 rounded font-medium ${
                  filterMode === 'ALL' ? 'bg-slate-900 text-white' : 'text-slate-700'
                }`}
              >
                All ({matrices.length})
              </button>
            </div>
            <button
              type="button"
              disabled={visibleMatrices.length === 0}
              onClick={triggerIsolatedModalPrint}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md disabled:opacity-45"
            >
              <Printer className="w-3.5 h-3.5" />
              Print All ({visibleMatrices.length}) Challans
            </button>
            <button
              type="button"
              onClick={onClose}
              className="p-1.5 text-slate-500 hover:text-slate-900 rounded"
              aria-label="Close Batch Challans"
            >
              <X className="w-4 h-4" />
            </button>
          </div>
        </div>

        <div className="gd-print-modal-scroll p-5 overflow-y-auto space-y-6">
          {visibleMatrices.length === 0 ? (
            <div className="text-center py-10 text-xs text-slate-500">
              No archived demands available to print.
            </div>
          ) : (
            visibleMatrices.map((matrix) => {
              const meta = getDemandMetaEntry(demandMeta, matrix.demandId);
              const obd =
                archive.find((r) => r.demandId === matrix.demandId && r.sapObdNo?.trim())
                  ?.sapObdNo || '';
              const bars = encodeCode39Bars(`${matrix.vehicleNo}-${matrix.colorCode}`);
              const maxBarX = bars.length > 0 ? bars[bars.length - 1].x + 2 : 100;
              let totalBags = 0;
              let totalKg = 0;
              const stopLines = matrix.rows.map((row, idx) => {
                let q = 0;
                let kg = 0;
                for (const p of matrix.products) {
                  const v = Number(row.quantities[p.key]) || 0;
                  if (v > 0) {
                    q += v;
                    const { kg: uKg } = parseUnitWeightKg(p.productDescription, defaultBagWeightKg);
                    kg += v * uKg;
                  }
                }
                totalBags += q;
                totalKg += kg;
                return {
                  stopNo: idx + 1,
                  agNo: row.agNo,
                  drCode: row.drCode,
                  salesOrder: row.salesOrder,
                  partyName: row.partyName,
                  route: row.route,
                  bags: q,
                  mt: kg / 1000,
                };
              });
              const qrSrc = qrMap[matrix.demandId] || '';

              return (
                <div
                  key={matrix.demandId}
                  className="print-demand-page-break border-2 border-slate-800 rounded-lg p-4 space-y-3 text-xs bg-white text-slate-900"
                >
                  <div className="flex flex-wrap items-start justify-between gap-4 border-b border-slate-300 pb-3">
                    <div className="space-y-1">
                      <div className="text-[10px] font-bold uppercase tracking-widest text-slate-500">
                        {(branding?.companyLegalName || '').trim() || getDisplayBrandName(branding)} · DISPATCH GATE CHALLAN / TRIP SHEET
                      </div>
                      <div className="text-base font-bold font-mono-num text-slate-900">
                        {matrix.vehicleNo}{' '}
                        <span className="text-xs font-semibold px-2 py-0.5 rounded border border-slate-300 ml-1">
                          {matrix.colorCode}
                        </span>
                      </div>
                      <div className="text-[11px] text-slate-700 font-mono-num">
                        Demand: <strong>{matrix.demandId}</strong> · Date:{' '}
                        <strong>{formatDisplayDate(matrix.dateTime)}</strong> · Route:{' '}
                        <strong>{matrix.route || 'ALL'}</strong>
                      </div>
                      <div className="text-[11px] text-slate-700 font-mono-num">
                        SAP OBD: <strong>{obd || 'PENDING PUNCH'}</strong> · LR/Gate Pass:{' '}
                        <strong>{meta?.lrChallanNo || '—'}</strong>
                      </div>
                    </div>

                    <div className="flex items-center gap-3">
                      <div className="text-center border border-slate-200 rounded p-1.5 bg-white">
                        <svg viewBox={`0 0 ${maxBarX} 32`} className="w-32 h-8">
                          {bars.map((b, i) => (
                            <rect key={i} x={b.x} y={0} width={b.w} height={32} fill="#0f172a" />
                          ))}
                        </svg>
                        <div className="text-[8px] font-mono-num tracking-widest mt-0.5 text-slate-700">
                          *{matrix.vehicleNo}-{matrix.colorCode}*
                        </div>
                      </div>
                      <div className="border border-slate-200 rounded p-1 bg-white text-center">
                        {qrSrc ? (
                          <img
                            src={qrSrc}
                            alt={`QR ${matrix.demandId}`}
                            className="w-14 h-14 object-contain mx-auto"
                          />
                        ) : (
                          <div className="w-14 h-14 flex items-center justify-center text-[9px] text-slate-400">
                            QR
                          </div>
                        )}
                      </div>
                    </div>
                  </div>

                  <div className="grid grid-cols-2 sm:grid-cols-4 gap-2 bg-slate-50 border border-slate-200 rounded p-2 text-[11px]">
                    <div>
                      Driver: <strong>{meta?.driverName || '—'}</strong>
                    </div>
                    <div className="font-mono-num">
                      Mobile: <strong>{meta?.driverMobile || '—'}</strong>
                    </div>
                    <div>
                      Transporter: <strong>{meta?.transporterName || '—'}</strong>
                    </div>
                    <div className="font-mono-num">
                      Total: <strong>{totalBags} Bags</strong> ·{' '}
                      <strong>{(totalKg / 1000).toFixed(2)} MT</strong>
                    </div>
                  </div>

                  <table className="w-full border-collapse text-[11px]">
                    <thead>
                      <tr className="bg-slate-900 text-white">
                        <th className="px-2 py-1 text-left">Stop</th>
                        <th className="px-2 py-1 text-left">AG / DR</th>
                        <th className="px-2 py-1 text-left">Party Name</th>
                        <th className="px-2 py-1 text-left">SO</th>
                        <th className="px-2 py-1 text-right">Bags</th>
                        <th className="px-2 py-1 text-right">MT</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-200">
                      {stopLines.map((s) => (
                        <tr key={`${matrix.demandId}_${s.stopNo}`}>
                          <td className="px-2 py-1 font-mono-num font-bold">#{s.stopNo}</td>
                          <td className="px-2 py-1 font-mono-num">
                            {s.agNo || '—'} / {s.drCode}
                          </td>
                          <td className="px-2 py-1 font-medium">{s.partyName}</td>
                          <td className="px-2 py-1 font-mono-num">{s.salesOrder || '—'}</td>
                          <td className="px-2 py-1 text-right font-mono-num font-bold">{s.bags}</td>
                          <td className="px-2 py-1 text-right font-mono-num">{s.mt.toFixed(2)}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>

                  {branding?.showStampOnChallan && (branding.stampDataUrl || branding.signatureDataUrl) && (
                    <div className="flex items-center justify-end gap-3 pt-2 border-t border-slate-200">
                      {branding.stampDataUrl && (
                        <img src={branding.stampDataUrl} alt="Stamp" className="h-12 w-auto object-contain" />
                      )}
                      {branding.signatureDataUrl && (
                        <img src={branding.signatureDataUrl} alt="Signature" className="h-9 max-w-[100px] object-contain" />
                      )}
                      <div className="text-[10px] text-slate-700 text-right">
                        <div className="font-bold">
                          {branding.signatoryName?.trim() || 'Authorized Signatory'}
                        </div>
                        <div>{branding.signatoryDesignation || 'Dispatch Authorized'}</div>
                      </div>
                    </div>
                  )}
                </div>
              );
            })
          )}
        </div>
      </div>
    </div>
  );

  return typeof document !== 'undefined' ? createPortal(modalContent, document.body) : modalContent;
};

/* =========================================================
   9. SMART SELECTIVE PENDING ORDER RECONCILIATION MODAL
   ========================================================= */
export interface SmartReconcileDemandOption {
  demandId: string;
  vehicleNo: string;
  route: string;
  colorCode: string;
  totalQty: number;
  status: string;
  sapObdNo?: string;
}

interface SmartPendingReconcileModalProps {
  open: boolean;
  pendingCount: number;
  currentPendingBags?: number;
  newFileTotalBags?: number;
  fromWatch?: boolean;
  diffPreview?: {
    addedCount: number;
    removedCount: number;
    addedQty: number;
    removedQty: number;
    netDeltaQty: number;
  } | null;
  alreadyReducedDemandIds?: string[];
  archiveDemands: SmartReconcileDemandOption[];
  onConfirmSelective: (selectedDemandIds: string[]) => void;
  onSkipReconcile: () => void;
  onCancel: () => void;
}

export const SmartPendingReconcileModal: React.FC<SmartPendingReconcileModalProps> = ({
  open,
  pendingCount,
  currentPendingBags,
  newFileTotalBags,
  fromWatch = false,
  diffPreview = null,
  alreadyReducedDemandIds = [],
  archiveDemands,
  onConfirmSelective,
  onSkipReconcile,
  onCancel,
}) => {
  const [selectedIds, setSelectedIds] = useState<Set<string>>(() => new Set());
  const alreadyReducedSet = useMemo(
    () => new Set(alreadyReducedDemandIds.map((id) => id.trim().toUpperCase())),
    [alreadyReducedDemandIds]
  );

  useEffect(() => {
    if (!open) return;
    const defaultSet = new Set<string>();
    for (const d of archiveDemands) {
      const isPunched =
        Boolean(d.sapObdNo?.trim()) ||
        (d.status || '').trim().toUpperCase().startsWith('SAP PUNCHED');
      const isAutoReduced = alreadyReducedSet.has(d.demandId.trim().toUpperCase());
      if (!isPunched && !isAutoReduced) defaultSet.add(d.demandId);
    }
    setSelectedIds(defaultSet);
  }, [open, archiveDemands, alreadyReducedSet]);

  if (!open) return null;

  const unpunchedDemands = archiveDemands.filter(
    (d) =>
      !d.sapObdNo?.trim() &&
      !(d.status || '').trim().toUpperCase().startsWith('SAP PUNCHED') &&
      !alreadyReducedSet.has(d.demandId.trim().toUpperCase())
  );

  const toggleId = (id: string) => {
    setSelectedIds((prev) => {
      const next = new Set(prev);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      return next;
    });
  };

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/50 backdrop-blur-[1px] flex items-center justify-center p-4">
      <div className="bg-white border border-slate-200 rounded-xl shadow-2xl w-full max-w-2xl max-h-[88vh] flex flex-col overflow-hidden">
        <div className="px-5 py-3.5 border-b border-slate-200 bg-amber-50 flex items-center justify-between gap-3">
          <div>
            <h2 className="text-base font-semibold text-amber-950 flex items-center gap-2">
              <AlertTriangle className="w-4 h-4 text-amber-700" />
              Smart Pending Re-upload Reconciliation ({pendingCount} new lines{fromWatch ? ' · Auto-Watch' : ''})
            </h2>
            <p className="text-xs text-amber-900 mt-0.5">
              Jis truck ka SAP bill (OBD) ban chuka hai usse SAP ne khud minus kar diya hai — sirf jo gaadiyan abhi SAP mein{' '}
              <strong>Un-punched (Pending)</strong> hain unhi ko tick rakhkar deduct karein, ya poori nayi file bina minus kiye load karein.
            </p>
          </div>
          <button
            type="button"
            onClick={onCancel}
            className="p-1.5 text-slate-500 hover:text-slate-900 rounded"
            aria-label="Cancel Re-upload"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="p-4 overflow-y-auto space-y-3 text-xs">
          {typeof newFileTotalBags === 'number' && (() => {
            const selectedDeductBags = archiveDemands
              .filter((d) => selectedIds.has(d.demandId))
              .reduce((s, d) => s + (Number(d.totalQty) || 0), 0);
            const netAfterDeductBags = Math.max(0, newFileTotalBags - selectedDeductBags);
            return (
              <div className="space-y-1.5">
                <div className="grid grid-cols-2 sm:grid-cols-4 gap-2 bg-blue-50/70 border border-blue-200 rounded-md px-3 py-2 text-[11px]">
                  <div>
                    <div className="text-slate-500">Current Pending</div>
                    <div className="font-mono-num font-bold text-slate-800">
                      {(currentPendingBags ?? 0).toLocaleString()} bags
                    </div>
                  </div>
                  <div>
                    <div className="text-slate-500">New File (As-Is)</div>
                    <div className="font-mono-num font-bold text-blue-800">
                      {newFileTotalBags.toLocaleString()} bags
                    </div>
                  </div>
                  <div>
                    <div className="text-slate-500">Selected Deduct</div>
                    <div className="font-mono-num font-bold text-amber-800">
                      -{selectedDeductBags.toLocaleString()} bags
                    </div>
                  </div>
                  <div>
                    <div className="text-slate-500">After Deduct</div>
                    <div className="font-mono-num font-bold text-emerald-800">
                      {netAfterDeductBags.toLocaleString()} bags
                    </div>
                  </div>
                </div>
                {diffPreview && (
                  <div className="flex flex-wrap items-center justify-between gap-2 bg-slate-50 border border-slate-200 rounded-md px-3 py-1.5 text-[11px]">
                    <span className="text-emerald-800 font-medium">
                      + Naye Orders Added: <strong className="font-mono-num">{diffPreview.addedCount}</strong> (+{diffPreview.addedQty.toLocaleString()} bags)
                    </span>
                    <span className="text-rose-800 font-medium">
                      − Purane Closed/Removed: <strong className="font-mono-num">{diffPreview.removedCount}</strong> (−{diffPreview.removedQty.toLocaleString()} bags)
                    </span>
                  </div>
                )}
              </div>
            );
          })()}
          <div className="flex flex-wrap items-center justify-between gap-2 bg-slate-50 border border-slate-200 rounded-md px-3 py-2">
            <span className="text-slate-700">
              Archived Trucks Today: <strong className="font-mono-num">{archiveDemands.length}</strong> ·{' '}
              Un-punched (Recommended to Deduct):{' '}
              <strong className="font-mono-num text-amber-800">{unpunchedDemands.length}</strong>
            </span>
            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={() =>
                  setSelectedIds(new Set(unpunchedDemands.map((d) => d.demandId)))
                }
                className="px-2 py-1 text-[11px] font-semibold text-amber-900 bg-amber-100 hover:bg-amber-200 rounded"
              >
                Only Un-punched
              </button>
              <button
                type="button"
                onClick={() => setSelectedIds(new Set(archiveDemands.map((d) => d.demandId)))}
                className="px-2 py-1 text-[11px] font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded"
              >
                All
              </button>
              <button
                type="button"
                onClick={() => setSelectedIds(new Set())}
                className="px-2 py-1 text-[11px] font-medium text-slate-600 bg-white border border-slate-300 hover:bg-slate-50 rounded"
              >
                None
              </button>
            </div>
          </div>

          <div className="border border-slate-200 rounded-md divide-y divide-slate-200">
            {archiveDemands.map((d) => {
              const isPunched =
                Boolean(d.sapObdNo?.trim()) ||
                (d.status || '').trim().toUpperCase().startsWith('SAP PUNCHED');
              const checked = selectedIds.has(d.demandId);
              return (
                <label
                  key={d.demandId}
                  className={`px-3 py-2 flex items-center justify-between gap-3 cursor-pointer ${
                    checked ? 'bg-blue-50/70' : 'hover:bg-slate-50'
                  }`}
                >
                  <div className="flex items-center gap-2.5 min-w-0">
                    <input
                      type="checkbox"
                      checked={checked}
                      onChange={() => toggleId(d.demandId)}
                      className="rounded border-slate-300 text-blue-700"
                    />
                    <span className="font-mono-num font-bold text-slate-900">
                      {d.vehicleNo}
                    </span>
                    <span className="font-mono-num text-slate-500">{d.demandId}</span>
                    {d.route && (
                      <span className="px-1.5 py-0.5 rounded bg-slate-100 text-slate-700 font-mono-num text-[10px]">
                        R-{d.route}
                      </span>
                    )}
                    {isPunched ? (
                      <span className="px-1.5 py-0.5 rounded bg-emerald-100 text-emerald-800 text-[10px] font-semibold">
                        SAP Punched {d.sapObdNo ? `(${d.sapObdNo})` : ''}
                      </span>
                    ) : alreadyReducedSet.has(d.demandId.trim().toUpperCase()) ? (
                      <span className="px-1.5 py-0.5 rounded bg-emerald-100 text-emerald-800 text-[10px] font-semibold">
                        SAP Already Reduced
                      </span>
                    ) : (
                      <span className="px-1.5 py-0.5 rounded bg-amber-100 text-amber-900 text-[10px] font-semibold">
                        Un-punched
                      </span>
                    )}
                  </div>
                  <div className="font-mono-num font-bold text-slate-800 shrink-0">
                    {d.totalQty.toLocaleString()} bags
                  </div>
                </label>
              );
            })}
          </div>
        </div>

        <div className="px-5 py-3 border-t border-slate-200 bg-slate-50 flex flex-wrap items-center justify-between gap-2">
          <button
            type="button"
            onClick={onSkipReconcile}
            className="px-3 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-100 rounded-md"
          >
            Load Fresh File As-Is (0 Deduct)
          </button>
          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={onCancel}
              className="px-3 py-2 text-xs font-medium text-slate-600 hover:text-slate-900"
            >
              Cancel
            </button>
            <button
              type="button"
              onClick={() => onConfirmSelective(Array.from(selectedIds))}
              className="px-4 py-2 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md"
            >
              Deduct Selected ({selectedIds.size} Demand{selectedIds.size === 1 ? '' : 's'})
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};

