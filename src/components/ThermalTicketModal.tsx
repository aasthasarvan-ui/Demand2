import React, { useEffect, useMemo, useState } from 'react';
import { createPortal } from 'react-dom';
import { Download, Printer, Receipt, Tag, X } from 'lucide-react';
import {
  ArchiveRecord,
  DemandLogisticsMeta,
  DemandMatrixData,
  ShortNameAliases,
  WorkspaceBrandingConfig,
} from '../types/demand';
import { computeMatrixWeightSummary, formatDisplayDateTime } from '../utils/demandEngine';
import { generateDemandDownloadQr, renderModulesToSvgDataUrl } from '../utils/demandQr';
import { getDisplayBrandName } from '../utils/documentBranding';
import { getMaterialShortLabel, getPartyShortLabel } from '../utils/dispatchExtras';
import { exportBatchThermalSlipsPdf } from '../utils/shiftReportsPdf';

interface ThermalTicketModalProps {
  open: boolean;
  onClose: () => void;
  matrix: DemandMatrixData | null;
  archive: ArchiveRecord[];
  logisticsMeta?: DemandLogisticsMeta;
  defaultBagWeightKg: number;
  branding?: WorkspaceBrandingConfig;
  shortNameAliases?: ShortNameAliases;
  onToast?: (
    tone: 'success' | 'info' | 'warning' | 'error',
    title: string,
    detail?: string
  ) => void;
}

type SlipPrinterType = 'thermal_80mm' | 'a4_printer';
const PRINTER_TYPE_KEY = 'gaadidispatch_thermal_printer_type_v1';

export const ThermalTicketModal: React.FC<ThermalTicketModalProps> = ({
  open,
  onClose,
  matrix,
  archive,
  logisticsMeta,
  defaultBagWeightKg,
  branding,
  shortNameAliases,
  onToast,
}) => {
  const [ticketMode, setTicketMode] = useState<'gate_pass' | 'bundle_tags'>('gate_pass');
  const [downloadingPdf, setDownloadingPdf] = useState(false);
  const [printerType, setPrinterType] = useState<SlipPrinterType>(() => {
    try {
      const saved = localStorage.getItem(PRINTER_TYPE_KEY);
      if (saved === 'a4_printer' || saved === 'thermal_80mm') return saved;
    } catch {
      // ignore storage errors
    }
    return 'thermal_80mm';
  });
  const [qrDataUrl, setQrDataUrl] = useState('');

  const handleChangePrinterType = (next: SlipPrinterType) => {
    setPrinterType(next);
    try {
      localStorage.setItem(PRINTER_TYPE_KEY, next);
    } catch {
      // ignore storage errors
    }
  };

  useEffect(() => {
    if (!open) return;
    document.body.classList.add('gd-printing-modal');
    if (printerType === 'a4_printer') {
      document.body.classList.remove('gd-print-thermal-80mm');
      document.body.classList.add('gd-print-thermal-a4');
    } else {
      document.body.classList.remove('gd-print-thermal-a4');
      document.body.classList.add('gd-print-thermal-80mm');
    }
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.stopPropagation();
        onClose();
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => {
      window.removeEventListener('keydown', onKeyDown);
      document.body.classList.remove(
        'gd-printing-modal',
        'gd-print-thermal-80mm',
        'gd-print-thermal-a4'
      );
    };
  }, [open, printerType, onClose]);

  const obdNo = useMemo(() => {
    if (!matrix) return '';
    const idUp = matrix.demandId.trim().toUpperCase();
    return (
      archive.find((r) => r.demandId.trim().toUpperCase() === idUp && r.sapObdNo?.trim())
        ?.sapObdNo || ''
    );
  }, [matrix, archive]);

  useEffect(() => {
    if (!open || !matrix || matrix.isMultiDemand) {
      setQrDataUrl('');
      return;
    }
    let cancelled = false;
    void generateDemandDownloadQr({ matrix, obdNo, logisticsMeta })
      .then((res) => {
        if (cancelled) return;
        setQrDataUrl(
          res.dataUrl || (res.modules.length > 0 ? renderModulesToSvgDataUrl(res.modules, 2) : '')
        );
      })
      .catch(() => {
        if (!cancelled) setQrDataUrl('');
      });
    return () => {
      cancelled = true;
    };
  }, [open, matrix, obdNo, logisticsMeta]);

  const weightSummary = useMemo(
    () =>
      computeMatrixWeightSummary(matrix, defaultBagWeightKg, logisticsMeta?.truckCapacityMt || 0),
    [matrix, defaultBagWeightKg, logisticsMeta?.truckCapacityMt]
  );

  if (!open || !matrix) return null;

  const skuTotals = matrix.products
    .map((prod) => ({
      materialCode: prod.materialCode,
      productDescription: prod.productDescription,
      qty: matrix.rows.reduce((s, r) => s + (Number(r.quantities[prod.key]) || 0), 0),
    }))
    .filter((s) => s.qty > 0);

  const renderGateTokenSlipBody = (copyLabel?: string) => (
    <>
      <div className="text-center border-b border-dashed border-black pb-2">
        <div className="text-xs font-bold uppercase tracking-wider">
          {getDisplayBrandName(branding).toUpperCase()} GATE TOKEN
          {copyLabel ? ` · ${copyLabel}` : ''}
        </div>
        <div className="text-[10px]">{formatDisplayDateTime(matrix.dateTime)}</div>
      </div>

      <div className="space-y-0.5 text-[11px]">
        <div className="flex justify-between">
          <span>GAADI NO:</span>
          <strong>{matrix.vehicleNo}</strong>
        </div>
        <div className="flex justify-between">
          <span>CLR CODE:</span>
          <strong>{matrix.colorCode}</strong>
        </div>
        <div className="flex justify-between">
          <span>DEMAND:</span>
          <span>{matrix.demandId}</span>
        </div>
        <div className="flex justify-between">
          <span>ROUTE:</span>
          <span>{matrix.route || 'ALL'}</span>
        </div>
        {obdNo && (
          <div className="flex justify-between">
            <span>SAP OBD:</span>
            <strong>{obdNo}</strong>
          </div>
        )}
        {logisticsMeta?.driverName && (
          <div className="flex justify-between">
            <span>DRIVER:</span>
            <span>
              {logisticsMeta.driverName}
              {logisticsMeta.driverMobile ? ` (${logisticsMeta.driverMobile})` : ''}
            </span>
          </div>
        )}
        {logisticsMeta?.lrChallanNo && (
          <div className="flex justify-between">
            <span>LR/GP NO:</span>
            <span>{logisticsMeta.lrChallanNo}</span>
          </div>
        )}
      </div>

      <div className="border-t border-b border-dashed border-black py-1.5">
        <div className="font-bold text-[10px] mb-1">MATERIAL SUMMARY:</div>
        {skuTotals.map((s) => {
          const matShort = getMaterialShortLabel(s.materialCode, shortNameAliases);
          return (
            <div key={s.materialCode} className="flex justify-between gap-2 text-[10px]">
              <span className="truncate">
                {matShort ? `[${matShort}] ` : ''}
                {s.productDescription}
              </span>
              <strong className="shrink-0">{s.qty} b</strong>
            </div>
          );
        })}
        <div className="border-t border-dotted border-black mt-1 pt-1 flex justify-between font-bold">
          <span>TOTAL ({matrix.rows.length} PARTIES):</span>
          <span>
            {weightSummary.totalBags} b / {weightSummary.totalMt.toFixed(2)} MT
          </span>
        </div>
      </div>

      {qrDataUrl && (
        <div className="flex flex-col items-center pt-1">
          <img src={qrDataUrl} alt="Token QR" className="w-24 h-24 object-contain" />
          <span className="text-[9px] mt-0.5">Scan QR for Digital Demand Sheet</span>
        </div>
      )}

      {branding?.showStampOnThermal && (branding.stampDataUrl || branding.signatureDataUrl) && (
        <div className="flex items-center justify-end gap-2 pt-1">
          {branding.stampDataUrl && (
            <img src={branding.stampDataUrl} alt="Stamp" className="h-11 w-auto object-contain" />
          )}
          {branding.signatureDataUrl && (
            <img
              src={branding.signatureDataUrl}
              alt="Signature"
              className="h-8 max-w-[90px] object-contain"
            />
          )}
        </div>
      )}

      <div className="border-t border-dashed border-black pt-2 text-[10px] flex justify-between">
        <span>Gate Sign: _________</span>
        <span>
          {branding?.signatoryName?.trim()
            ? branding.signatoryName.trim()
            : 'Supervisor: _________'}
        </span>
      </div>
    </>
  );

  const renderBundleTagCard = (row: (typeof matrix.rows)[number], idx: number) => {
    const rowBags = matrix.products.reduce((s, p) => s + (Number(row.quantities[p.key]) || 0), 0);
    const partyNick = getPartyShortLabel(
      row.drCode || '',
      row.agNo,
      shortNameAliases
    );
    return (
      <div
        key={`${row.orderKey}_${idx}`}
        className="border border-dashed border-black p-2 space-y-1 break-inside-avoid bg-white"
      >
        <div className="flex justify-between font-bold border-b border-black pb-0.5">
          <span>
            STOP #{idx + 1} · {matrix.colorCode}
          </span>
          <span>{matrix.vehicleNo}</span>
        </div>
        <div className="font-bold text-xs">
          {partyNick ? `[${partyNick}] ` : ''}
          {row.partyName}
        </div>
        <div className="text-[10px] flex justify-between">
          <span>DR: {row.drCode || row.agNo || '—'}</span>
          <span>SO: {row.salesOrder || '—'}</span>
        </div>
        <div className="border-t border-dotted border-black pt-1 space-y-0.5 text-[10px]">
          {matrix.products.map((prod) => {
            const q = Number(row.quantities[prod.key]) || 0;
            if (q <= 0) return null;
            const matShort = getMaterialShortLabel(prod.materialCode, shortNameAliases);
            return (
              <div key={prod.key} className="flex justify-between gap-2">
                <span className="truncate">
                  {matShort ? `[${matShort}] ` : ''}
                  {prod.productDescription}
                </span>
                <strong>{q}</strong>
              </div>
            );
          })}
        </div>
        <div className="border-t border-black pt-0.5 flex justify-between font-bold">
          <span>BUNDLE TOTAL:</span>
          <span>{rowBags} BAGS</span>
        </div>
      </div>
    );
  };

  const modalContent = (
    <div
      className="gd-print-modal-root fixed inset-0 z-50 bg-slate-900/60 flex items-center justify-center p-3 sm:p-4"
      onClick={onClose}
    >
      <div
        className={`gd-print-modal-dialog bg-white border border-slate-200 rounded-xl shadow-2xl w-full ${
          printerType === 'a4_printer' ? 'max-w-2xl' : 'max-w-md'
        } max-h-[92vh] flex flex-col overflow-hidden`}
        onClick={(e) => e.stopPropagation()}
      >
        <div className="no-print px-4 py-3 border-b border-slate-200 bg-slate-50 flex items-center justify-between gap-2">
          <div className="flex items-center gap-2">
            <Receipt className="w-4 h-4 text-slate-800" />
            <h2 className="text-sm font-bold text-slate-900">
              {printerType === 'a4_printer' ? '80mm Slip on A4 Printer' : '80mm Thermal Slip Print'}
            </h2>
          </div>
          <div className="flex items-center gap-1.5">
            <button
              type="button"
              disabled={downloadingPdf}
              onClick={async () => {
                if (!matrix || downloadingPdf) return;
                setDownloadingPdf(true);
                try {
                  await exportBatchThermalSlipsPdf({
                    matrices: [matrix],
                    archive,
                    demandMeta: logisticsMeta ? { [matrix.demandId]: logisticsMeta } : {},
                    defaultBagWeightKg,
                    branding,
                    shortNameAliases,
                  });
                  onToast?.(
                    'success',
                    '80mm Slip PDF Downloaded',
                    `${matrix.vehicleNo} (${matrix.demandId}) 80mm thermal PDF ready.`
                  );
                } catch (err) {
                  onToast?.(
                    'error',
                    '80mm PDF Failed',
                    err instanceof Error ? err.message : 'Thermal PDF export failed'
                  );
                } finally {
                  setDownloadingPdf(false);
                }
              }}
              className="inline-flex items-center gap-1 px-2.5 py-1 text-xs font-semibold text-amber-950 bg-amber-100 hover:bg-amber-200 border border-amber-300 rounded disabled:opacity-50"
            >
              <Download className="w-3.5 h-3.5" />
              {downloadingPdf ? 'Saving...' : '80mm PDF'}
            </button>
            <button
              type="button"
              onClick={() => window.print()}
              className="inline-flex items-center gap-1 px-2.5 py-1 text-xs font-semibold text-white bg-slate-900 hover:bg-slate-800 rounded"
            >
              <Printer className="w-3.5 h-3.5" />
              {printerType === 'a4_printer' ? 'Print on A4' : 'Print 80mm'}
            </button>
            <button
              type="button"
              onClick={onClose}
              aria-label="Close thermal slip"
              className="p-1 text-slate-400 hover:text-slate-700 rounded"
            >
              <X className="w-4 h-4" />
            </button>
          </div>
        </div>

        <div className="no-print px-4 py-2 border-b border-slate-200 bg-white space-y-2 text-xs">
          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={() => setTicketMode('gate_pass')}
              className={`flex-1 min-w-[140px] inline-flex items-center justify-center gap-1.5 py-1.5 rounded font-semibold border ${
                ticketMode === 'gate_pass'
                  ? 'bg-slate-900 text-white border-slate-900'
                  : 'bg-slate-50 text-slate-700 border-slate-300'
              }`}
            >
              <Receipt className="w-3.5 h-3.5" />
              Gate Token Slip
            </button>
            <button
              type="button"
              onClick={() => setTicketMode('bundle_tags')}
              className={`flex-1 min-w-[140px] inline-flex items-center justify-center gap-1.5 py-1.5 rounded font-semibold border ${
                ticketMode === 'bundle_tags'
                  ? 'bg-slate-900 text-white border-slate-900'
                  : 'bg-slate-50 text-slate-700 border-slate-300'
              }`}
            >
              <Tag className="w-3.5 h-3.5" />
              Bag Bundle Tags ({matrix.rows.length})
            </button>
          </div>

          <div className="flex flex-wrap items-center justify-between gap-2 pt-1 border-t border-slate-100">
            <span className="text-[11px] font-semibold text-slate-600">Printer Size:</span>
            <div className="inline-flex rounded-md border border-slate-300 overflow-hidden bg-slate-50">
              <button
                type="button"
                onClick={() => handleChangePrinterType('thermal_80mm')}
                className={`px-2.5 py-1 text-[11px] font-semibold transition-colors ${
                  printerType === 'thermal_80mm'
                    ? 'bg-blue-700 text-white'
                    : 'text-slate-700 hover:bg-slate-100'
                }`}
              >
                80mm Thermal Roll
              </button>
              <button
                type="button"
                onClick={() => handleChangePrinterType('a4_printer')}
                className={`px-2.5 py-1 text-[11px] font-semibold border-l border-slate-300 transition-colors ${
                  printerType === 'a4_printer'
                    ? 'bg-blue-700 text-white'
                    : 'text-slate-700 hover:bg-slate-100'
                }`}
              >
                A4 Printer (2-Col Cut Sheet)
              </button>
            </div>
          </div>

          <div className="text-[11px] px-2.5 py-1.5 rounded bg-amber-50 border border-amber-200 text-amber-900">
            {printerType === 'a4_printer' ? (
              <span>
                <strong>Bada A4 Printer Mode:</strong> Gate Token ek A4 par 2 copies (Gate + Office) aur Bag Tags 2-column grid me print honge — print dialog me Paper <strong>A4</strong> rakhein aur dashed border se cut kar lein.
              </span>
            ) : (
              <span>
                <strong>80mm Thermal Printer Mode:</strong> USB/Bluetooth 80mm POS receipt printer par Paper Size <strong>80mm</strong> rakhkar direct roll print nikaalein.
              </span>
            )}
          </div>
        </div>

        <div className="gd-print-modal-scroll p-4 overflow-y-auto flex-1 bg-slate-100 flex justify-center">
          {printerType === 'a4_printer' ? (
            <div className="gd-thermal-a4-sheet w-full max-w-[185mm] font-mono text-[11px] leading-snug text-black">
              {ticketMode === 'gate_pass' ? (
                <div className="grid grid-cols-1 sm:grid-cols-2 print:grid-cols-2 gap-4 items-start justify-items-center">
                  <div className="w-[78mm] bg-white p-3 border border-dashed border-slate-500 space-y-2.5 break-inside-avoid">
                    {renderGateTokenSlipBody('GATE COPY')}
                  </div>
                  <div className="w-[78mm] bg-white p-3 border border-dashed border-slate-500 space-y-2.5 break-inside-avoid">
                    {renderGateTokenSlipBody('OFFICE COPY')}
                  </div>
                </div>
              ) : (
                <div className="grid grid-cols-1 sm:grid-cols-2 print:grid-cols-2 gap-3">
                  {matrix.rows.map((row, idx) => renderBundleTagCard(row, idx))}
                </div>
              )}
            </div>
          ) : (
            <div className="gd-thermal-paper w-[74mm] bg-white text-black font-mono text-[11px] leading-snug p-3 border border-slate-300 shadow-xs space-y-2.5">
              {ticketMode === 'gate_pass' ? (
                renderGateTokenSlipBody()
              ) : (
                <div className="space-y-3">
                  {matrix.rows.map((row, idx) => renderBundleTagCard(row, idx))}
                </div>
              )}
            </div>
          )}
        </div>
      </div>
    </div>
  );

  return typeof document !== 'undefined' ? createPortal(modalContent, document.body) : modalContent;
};
