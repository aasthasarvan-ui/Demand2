import React, { useEffect, useMemo, useState } from 'react';
import {
  AlertCircle,
  CheckCircle2,
  ClipboardPaste,
  Link2,
  Sparkles,
  X,
} from 'lucide-react';
import { ArchiveRecord, CleanedOrderRow, PartyRouteMasterEntry } from '../types/demand';
import {
  loadLastImportedSapHeaders,
  parsePastedSapVa05Text,
  PastedSapVa05ParseResult,
  PendingImportAccuracyOptions,
  SMART_PASTE_ROLE_LABELS,
  SmartPasteColRole,
} from '../utils/excelIO';
import {
  isPlaceholderSalesOrder,
  mergePastedPendingRows,
} from '../utils/sanityGuard';
import { formatDisplayDate, normalizeSkuKey } from '../utils/demandEngine';

interface PasteVa05RowsModalProps {
  open: boolean;
  onClose: () => void;
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  partyRouteMaster?: PartyRouteMasterEntry[];
  accuracyOptions?: PendingImportAccuracyOptions;
  onConfirmMerge: (result: {
    pastedRows: CleanedOrderRow[];
    modeLabel: string;
  }) => void;
}

const ROLE_OPTIONS: SmartPasteColRole[] = [
  'ignore',
  'salesOrder',
  'drCode',
  'partyName',
  'productCode',
  'productDescription',
  'openQuantity',
  'uom',
  'orderDate',
  'route',
  'agency',
  'plantCode',
  'distributionChannel',
  'lineItemNo',
  'unitRate',
];

export const PasteVa05RowsModal: React.FC<PasteVa05RowsModalProps> = ({
  open,
  onClose,
  cleanedData,
  archive,
  partyRouteMaster = [],
  accuracyOptions,
  onConfirmMerge,
}) => {
  const [rawText, setRawText] = useState('');
  const [colOverrides, setColOverrides] = useState<Record<number, SmartPasteColRole>>({});

  useEffect(() => {
    if (!open) return;
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.stopPropagation();
        onClose();
      }
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [open, onClose]);

  const savedHeadersMeta = useMemo(() => loadLastImportedSapHeaders(), [open]);

  const lookupDictionaries = useMemo(() => {
    const knownDrCodes = new Set<string>();
    const knownProductCodes = new Set<string>();
    const partyByDr = new Map<
      string,
      { partyName?: string; route?: string; agency?: string; posCode?: string }
    >();
    const descByProductCode = new Map<string, string>();

    for (const m of partyRouteMaster) {
      const dr = (m.drCode || '').trim().toUpperCase();
      if (dr) {
        knownDrCodes.add(dr);
        partyByDr.set(dr, {
          partyName: m.partyName,
          route: m.route,
          agency: m.agNo,
          posCode: m.posCode,
        });
      }
    }
    for (const r of cleanedData) {
      const dr = (r.drCode || '').trim().toUpperCase();
      if (dr) {
        knownDrCodes.add(dr);
        if (!partyByDr.has(dr)) {
          partyByDr.set(dr, {
            partyName: r.partyName,
            route: r.route,
            agency: r.agency,
            posCode: r.posCode,
          });
        }
      }
      const pc = (r.productCode || '').trim().toUpperCase();
      if (pc) {
        knownProductCodes.add(pc);
        if (r.productDescription && !descByProductCode.has(pc)) {
          descByProductCode.set(pc, r.productDescription);
        }
      }
    }
    for (const a of archive) {
      const dr = (a.drCode || '').trim().toUpperCase();
      if (dr) {
        knownDrCodes.add(dr);
        if (!partyByDr.has(dr)) {
          partyByDr.set(dr, {
            partyName: a.partyName,
            route: a.route,
            agency: a.agNo,
            posCode: a.posCode,
          });
        }
      }
      const pc = (a.materialCode || '').trim().toUpperCase();
      if (pc) {
        knownProductCodes.add(pc);
        if (a.productDescription && !descByProductCode.has(pc)) {
          descByProductCode.set(pc, a.productDescription);
        }
      }
    }
    return { knownDrCodes, knownProductCodes, partyByDr, descByProductCode };
  }, [cleanedData, archive, partyRouteMaster]);

  const parsedState: {
    result: PastedSapVa05ParseResult | null;
    error: string;
  } = useMemo(() => {
    if (!rawText.trim()) return { result: null, error: '' };
    try {
      const result = parsePastedSapVa05Text(rawText, {
        columnRoleOverrides: Object.keys(colOverrides).length > 0 ? colOverrides : undefined,
        knownDrCodes: lookupDictionaries.knownDrCodes,
        knownProductCodes: lookupDictionaries.knownProductCodes,
        partyByDr: lookupDictionaries.partyByDr,
        descByProductCode: lookupDictionaries.descByProductCode,
        options: accuracyOptions,
      });
      return { result, error: '' };
    } catch (err) {
      return {
        result: null,
        error: err instanceof Error ? err.message : 'Unable to parse pasted rows.',
      };
    }
  }, [rawText, colOverrides, lookupDictionaries, accuracyOptions]);

  const mergePreview = useMemo(() => {
    if (!parsedState.result) return null;
    return mergePastedPendingRows(cleanedData, parsedState.result.rows);
  }, [cleanedData, parsedState.result]);

  const potentialManualLinkCount = useMemo(() => {
    if (!parsedState.result || parsedState.result.rows.length === 0) return 0;
    const unpunchedManuals = archive.filter(
      (r) =>
        !(r.status || '').toUpperCase().includes('PUNCHED') &&
        (Number(r.qty) || 0) > 0 &&
        (Boolean(r.isManual) || isPlaceholderSalesOrder(r.salesOrder))
    );
    if (unpunchedManuals.length === 0) return 0;

    let hits = 0;
    for (const rec of unpunchedManuals) {
      const recSku = normalizeSkuKey(rec.materialCode || rec.productDescription || '');
      const recDr = (rec.drCode || '').trim().toUpperCase().replace(/^0+/, '');
      const found = parsedState.result.rows.some((pr) => {
        if (isPlaceholderSalesOrder(pr.salesOrder)) return false;
        const pSku = normalizeSkuKey(pr.productCode || pr.productDescription || '');
        if (!recSku || pSku !== recSku) return false;
        const pDr = (pr.drCode || '').trim().toUpperCase().replace(/^0+/, '');
        return Boolean(recDr && pDr && recDr === pDr);
      });
      if (found) hits += 1;
    }
    return hits;
  }, [archive, parsedState.result]);

  if (!open) return null;

  const totalPastedBags = (parsedState.result?.rows || []).reduce(
    (s, r) => s + (Number(r.openQuantity) || 0),
    0
  );

  return (
    <div
      className="fixed inset-0 bg-slate-900/55 backdrop-blur-[1px] flex items-center justify-center p-4"
      style={{ zIndex: 55 }}
      role="dialog"
      aria-modal="true"
    >
      <div className="w-full max-w-5xl bg-white border border-slate-200 rounded-lg shadow-2xl overflow-hidden flex flex-col max-h-[92vh]">
        {/* Header */}
        <div className="px-5 py-3.5 border-b border-slate-200 flex items-start justify-between gap-4 bg-slate-50 shrink-0">
          <div>
            <h2 className="text-base font-semibold text-slate-900 flex items-center gap-2">
              <ClipboardPaste className="w-4 h-4 text-blue-700" />
              Paste New SAP VA05 Rows (Delta Sync — Any SAP Layout)
            </h2>
            <p className="text-xs text-slate-600 mt-0.5">
              SAP VA05 ya Excel se 1–20 nayi rows seedhe <kbd className="px-1 py-0.5 bg-white border border-slate-300 rounded font-mono-num text-[10px]">Ctrl+C</kbd> karke neeche paste karein — poori file dobara upload karne ki zaroorat nahi.
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Close Paste VA05 Modal"
            className="p-1 text-slate-400 hover:text-slate-700 rounded"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        {/* Format Assurance Strip */}
        <div className="px-5 py-2.5 bg-blue-50/75 border-b border-blue-200 text-xs text-blue-950 flex flex-wrap items-center justify-between gap-2 shrink-0">
          <div className="space-y-0.5">
            <div className="font-semibold flex items-center gap-1.5">
              <Sparkles className="w-3.5 h-3.5 text-blue-700" />
              <span>Koi Fixed Format Nahi Chahiye (Teeno Tarike Auto-Detect):</span>
            </div>
            <div className="text-[11px] text-blue-900">
              1) <strong>Header Row ke sath</strong> (aapka saved SAP Column Mapping auto-apply hoga) ·{' '}
              2) <strong>Bina Header, Last Imported VA05 Layout</strong> ({savedHeadersMeta ? `${savedHeadersMeta.headers.length} cols saved` : 'auto on 1st file upload'}) ·{' '}
              3) <strong>Sirf SO + DR + Material + Qty</strong> (Smart Content Auto-Detect + dropdown edit)
            </div>
          </div>
          {savedHeadersMeta && (
            <span className="px-2 py-0.5 rounded bg-white border border-blue-200 text-[10px] font-mono-num text-blue-900">
              Saved Layout: {savedHeadersMeta.headers.length} cols
            </span>
          )}
        </div>

        <div className="p-5 overflow-y-auto flex-1 space-y-4">
          {/* Paste Input */}
          <div>
            <div className="flex items-center justify-between gap-2 mb-1.5">
              <label className="text-xs font-semibold text-slate-700">
                Paste SAP VA05 / Excel Rows Here (Ctrl+V):
              </label>
              <div className="flex items-center gap-2">
                {Object.keys(colOverrides).length > 0 && (
                  <button
                    type="button"
                    onClick={() => setColOverrides({})}
                    className="text-[11px] font-medium text-blue-700 hover:underline"
                  >
                    Reset Column Auto-Detect
                  </button>
                )}
                {rawText && (
                  <button
                    type="button"
                    onClick={() => {
                      setRawText('');
                      setColOverrides({});
                    }}
                    className="text-[11px] font-medium text-slate-600 hover:text-slate-900"
                  >
                    Clear Paste Box
                  </button>
                )}
              </div>
            </div>
            <textarea
              autoFocus
              rows={5}
              value={rawText}
              onChange={(e) => {
                setRawText(e.target.value);
                if (!e.target.value.trim()) setColOverrides({});
              }}
              placeholder={
                'SAP VA05 se row select karke Ctrl+C dabayein aur yahan Ctrl+V karein...\nExample (with or without headers):\n1200998412\t18.12.2026\tDR001122\tSHARMA AGENCIES\tFG102030\tBROILER STARTER 50KG\t120\tBAG'
              }
              className="w-full px-3 py-2 text-xs font-mono-num border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600 bg-slate-50/50"
            />
          </div>

          {parsedState.error && (
            <div className="p-3 rounded-md bg-red-50 border border-red-200 text-xs text-red-900 flex items-start gap-2">
              <AlertCircle className="w-4 h-4 text-red-700 shrink-0 mt-0.5" />
              <div>
                <div className="font-semibold">Paste Parse Error</div>
                <div className="mt-0.5">{parsedState.error}</div>
              </div>
            </div>
          )}

          {/* Column Detection & Override Bar (visible in SMART_CONTENT_DETECT mode or when user overrides) */}
          {parsedState.result && parsedState.result.mode === 'SMART_CONTENT_DETECT' && (
            <div className="p-3 rounded-md bg-slate-50 border border-slate-200 space-y-2">
              <div className="flex flex-wrap items-center justify-between gap-2 text-xs">
                <span className="font-semibold text-slate-800">
                  Detected Columns ({parsedState.result.modeLabel}) — zaroorat ho to dropdown badal sakte hain:
                </span>
              </div>
              <div className="grid grid-cols-2 sm:grid-cols-3 md:grid-cols-4 lg:grid-cols-5 gap-2">
                {parsedState.result.colAssignments.map((col) => (
                  <div
                    key={col.colIndex}
                    className="p-2 bg-white border border-slate-200 rounded text-[11px] space-y-1"
                  >
                    <div className="font-mono-num text-[10px] text-slate-500 truncate" title={col.sample}>
                      Col #{col.colIndex + 1}: {col.sample || '—'}
                    </div>
                    <select
                      value={colOverrides[col.colIndex] ?? col.role}
                      onChange={(e) =>
                        setColOverrides((prev) => ({
                          ...prev,
                          [col.colIndex]: e.target.value as SmartPasteColRole,
                        }))
                      }
                      className="w-full px-1.5 py-1 text-[11px] font-semibold border border-slate-300 rounded bg-white text-slate-900"
                    >
                      {ROLE_OPTIONS.map((roleOpt) => (
                        <option key={roleOpt} value={roleOpt}>
                          {SMART_PASTE_ROLE_LABELS[roleOpt]}
                        </option>
                      ))}
                    </select>
                  </div>
                ))}
              </div>
            </div>
          )}

          {/* Live Preview & Merge Summary */}
          {parsedState.result && parsedState.result.rows.length > 0 && mergePreview && (
            <div className="space-y-2.5">
              <div className="flex flex-wrap items-center justify-between gap-2 text-xs">
                <div className="flex flex-wrap items-center gap-2">
                  <span className="px-2 py-0.5 rounded bg-emerald-50 border border-emerald-200 text-emerald-900 font-semibold">
                    {parsedState.result.modeLabel}
                  </span>
                  <span className="font-mono-num text-slate-700">
                    Parsed: <strong>{parsedState.result.rows.length}</strong> row(s) ·{' '}
                    <strong>{totalPastedBags.toLocaleString()}</strong> bags
                  </span>
                  {mergePreview.addedCount > 0 && (
                    <span className="px-2 py-0.5 rounded bg-blue-50 border border-blue-200 text-blue-900 font-semibold font-mono-num">
                      +{mergePreview.addedCount} Brand New
                    </span>
                  )}
                  {mergePreview.updatedCount > 0 && (
                    <span className="px-2 py-0.5 rounded bg-amber-50 border border-amber-200 text-amber-900 font-semibold font-mono-num">
                      {mergePreview.updatedCount} Qty Updated
                    </span>
                  )}
                  {mergePreview.skippedDuplicateCount > 0 && (
                    <span className="px-2 py-0.5 rounded bg-slate-100 border border-slate-200 text-slate-600 font-mono-num">
                      {mergePreview.skippedDuplicateCount} Already Present (Skipped)
                    </span>
                  )}
                </div>

                {potentialManualLinkCount > 0 && (
                  <span className="inline-flex items-center gap-1 px-2.5 py-0.5 rounded bg-indigo-50 border border-indigo-300 text-indigo-900 font-semibold">
                    <Link2 className="w-3.5 h-3.5 text-indigo-700" />
                    {potentialManualLinkCount} Manual Line(s) will Auto-Link Real SO!
                  </span>
                )}
              </div>

              <div className="border border-slate-200 rounded-md overflow-hidden">
                <div className="max-h-60 overflow-auto">
                  <table className="w-full text-xs border-collapse">
                    <thead className="bg-slate-100 text-slate-700 sticky top-0">
                      <tr>
                        <th className="px-2.5 py-1.5 text-left font-semibold border-b border-slate-200">#</th>
                        <th className="px-2.5 py-1.5 text-left font-semibold border-b border-slate-200">Sales Order</th>
                        <th className="px-2.5 py-1.5 text-left font-semibold border-b border-slate-200">SO Date</th>
                        <th className="px-2.5 py-1.5 text-left font-semibold border-b border-slate-200">DR Code</th>
                        <th className="px-2.5 py-1.5 text-left font-semibold border-b border-slate-200">Party Name</th>
                        <th className="px-2.5 py-1.5 text-left font-semibold border-b border-slate-200">Material</th>
                        <th className="px-2.5 py-1.5 text-left font-semibold border-b border-slate-200">Product</th>
                        <th className="px-2.5 py-1.5 text-left font-semibold border-b border-slate-200">Route</th>
                        <th className="px-2.5 py-1.5 text-right font-semibold border-b border-slate-200">Open Qty</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {parsedState.result.rows.map((r, idx) => (
                        <tr key={r.id || idx} className="hover:bg-slate-50">
                          <td className="px-2.5 py-1.5 font-mono-num text-slate-500">{idx + 1}</td>
                          <td className="px-2.5 py-1.5 font-mono-num font-semibold text-blue-900">
                            {r.salesOrder || '—'}
                          </td>
                          <td className="px-2.5 py-1.5 font-mono-num text-slate-600">
                            {r.orderDate ? formatDisplayDate(r.orderDate) : '—'}
                          </td>
                          <td className="px-2.5 py-1.5 font-mono-num text-slate-800">{r.drCode || '—'}</td>
                          <td className="px-2.5 py-1.5 text-slate-900 max-w-[200px] truncate">
                            {r.partyName || '—'}
                          </td>
                          <td className="px-2.5 py-1.5 font-mono-num text-slate-700">{r.productCode || '—'}</td>
                          <td className="px-2.5 py-1.5 text-slate-800 max-w-[200px] truncate">
                            {r.productDescription || '—'}
                          </td>
                          <td className="px-2.5 py-1.5 font-mono-num text-slate-600">{r.route || '—'}</td>
                          <td className="px-2.5 py-1.5 text-right font-mono-num font-bold text-slate-900">
                            {r.openQuantity}
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            </div>
          )}
        </div>

        {/* Footer */}
        <div className="px-5 py-3 border-t border-slate-200 bg-slate-50 flex flex-wrap items-center justify-between gap-3 shrink-0">
          <div className="text-[11px] text-slate-500">
            Existing planned/deducted Pending Orders safe rahenge — sirf nayi SOs merge hongi aur unlinked Manual orders auto-update honge.
          </div>
          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={onClose}
              className="px-4 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-md hover:bg-slate-100"
            >
              Cancel
            </button>
            <button
              type="button"
              disabled={!parsedState.result || parsedState.result.rows.length === 0}
              onClick={() => {
                if (!parsedState.result || parsedState.result.rows.length === 0) return;
                onConfirmMerge({
                  pastedRows: parsedState.result.rows,
                  modeLabel: parsedState.result.modeLabel,
                });
                onClose();
              }}
              className="inline-flex items-center gap-1.5 px-4 py-1.5 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md disabled:opacity-45 disabled:cursor-not-allowed"
            >
              <CheckCircle2 className="w-3.5 h-3.5" />
              Merge {parsedState.result?.rows.length || 0} Row(s) &amp; Auto-Link SOs
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};
