import React, { useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  CheckCircle2,
  ClipboardCheck,
  FileSpreadsheet,
  MessageSquare,
  RotateCcw,
  Sparkles,
  Truck,
  Upload,
  X,
} from 'lucide-react';
import {
  ArchiveRecord,
  CleanedOrderRow,
  QuickPlanMode,
  SapBillingReconcileResult,
  VehicleDirectoryEntry,
} from '../types/demand';
import { formatDispatchChannelLabel } from '../utils/demandEngine';
import { parseSapBillingReportFile } from '../utils/excelIO';
import {
  parseWhatsAppOrderMessage,
  reconcileSapBillingAgainstArchive,
} from '../utils/opsEngine';

/* =========================================================
   1. WHATSAPP ORDER-TEXT AUTO-PARSER MODAL (QUICK INPUT DIRECT)
   ========================================================= */

interface WhatsAppOrderParserModalProps {
  open: boolean;
  onClose: () => void;
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  vehicleDirectory: VehicleDirectoryEntry[];
  defaultBagWeightKg: number;
  onApplyDraft: (draft: {
    tokensText: string;
    vehicleNo?: string;
    routeFilter?: string;
    planMode?: QuickPlanMode;
    posCode?: string;
  }) => void;
}

export const WhatsAppOrderParserModal: React.FC<WhatsAppOrderParserModalProps> = ({
  open,
  onClose,
  cleanedData,
  archive,
  vehicleDirectory,
  defaultBagWeightKg,
  onApplyDraft,
}) => {
  const [rawText, setRawText] = useState('');

  const parsed = useMemo(() => {
    if (!open || !rawText.trim()) return null;
    return parseWhatsAppOrderMessage(rawText, cleanedData, archive, {
      vehicleDirectory,
      defaultBagWeightKg,
    });
  }, [open, rawText, cleanedData, archive, vehicleDirectory, defaultBagWeightKg]);

  const matchedVehicleEntry = useMemo(() => {
    if (!parsed?.detectedVehicleNo) return null;
    return (
      vehicleDirectory.find(
        (v) => v.vehicleNo.trim().toUpperCase() === parsed.detectedVehicleNo.trim().toUpperCase()
      ) || null
    );
  }, [parsed?.detectedVehicleNo, vehicleDirectory]);

  if (!open) return null;

  const handleFillSample = () => {
    const sampleVeh = vehicleDirectory[0]?.vehicleNo || 'HR38X1446';
    const sampleTokens: string[] = [];
    for (const r of cleanedData) {
      if ((Number(r.openQuantity) || 0) <= 0) continue;
      const tok = r.agency?.trim() || r.drCode?.trim();
      if (tok && !sampleTokens.includes(tok)) sampleTokens.push(tok);
      if (sampleTokens.length >= 3) break;
    }
    const routeHint = cleanedData.find((r) => (Number(r.openQuantity) || 0) > 0 && r.route)?.route || 'R-1';
    setRawText(
      `Route ${routeHint} Gaadi ${sampleVeh}: ${
        sampleTokens.length > 0 ? sampleTokens.join(', ') : '81, 14, 205'
      }`
    );
  };

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/50 flex items-center justify-center p-4 no-print">
      <div className="bg-white border border-slate-200 rounded-lg shadow-xl max-w-2xl w-full max-h-[90vh] flex flex-col overflow-hidden">
        <div className="px-5 py-3.5 border-b border-slate-200 flex items-center justify-between gap-3">
          <div className="flex items-center gap-2">
            <MessageSquare className="w-4 h-4 text-emerald-700" />
            <div>
              <h2 className="text-sm font-semibold text-slate-900">
                WhatsApp / Broker Order Auto-Parser
              </h2>
              <p className="text-[11px] text-slate-500">
                Kachcha WhatsApp message paste karein — Route, Gaadi, Channel/POS aur Parties seedhe pakad ke Quick Input mein bhar dega.
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-1 text-slate-400 hover:text-slate-700 rounded"
            aria-label="Close WhatsApp parser"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="p-5 space-y-4 overflow-y-auto text-xs">
          <div className="space-y-1.5">
            <div className="flex items-center justify-between">
              <label htmlFor="wa-modal-input" className="font-semibold text-slate-700">
                Paste WhatsApp / SMS / Broker Order Text
              </label>
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={handleFillSample}
                  className="text-[11px] font-medium text-blue-700 hover:underline"
                >
                  Insert Example Format
                </button>
                {rawText && (
                  <button
                    type="button"
                    onClick={() => setRawText('')}
                    className="inline-flex items-center gap-1 text-[11px] text-slate-500 hover:text-slate-900"
                  >
                    <RotateCcw className="w-3 h-3" />
                    Clear
                  </button>
                )}
              </div>
            </div>
            <textarea
              id="wa-modal-input"
              rows={4}
              autoFocus
              value={rawText}
              onChange={(e) => setRawText(e.target.value)}
              placeholder={`Example:\nR-04 Gaadi HR38X1446 (or 1446): AG 81 - 120 bag, AG 14, DR105\nYa: POS POS-101 Gaadi PB10AB1234: 205 210`}
              className="w-full px-3 py-2.5 border border-slate-300 rounded-md font-mono-num bg-amber-50/40 focus:outline-none focus:ring-2 focus:ring-emerald-600"
            />
          </div>

          {parsed ? (
            <div className="space-y-3 bg-slate-50 border border-slate-200 rounded-md p-3.5">
              {/* Detected Entities */}
              <div className="grid grid-cols-2 sm:grid-cols-4 gap-2">
                <div className="bg-white border border-slate-200 rounded p-2">
                  <div className="text-[10px] text-slate-500 uppercase">Route</div>
                  <div className="font-mono-num font-bold text-slate-900 mt-0.5">
                    {parsed.detectedRoute || 'All / Auto'}
                  </div>
                </div>
                <div className="bg-white border border-slate-200 rounded p-2">
                  <div className="text-[10px] text-slate-500 uppercase">Vehicle No</div>
                  <div className="font-mono-num font-bold text-blue-800 mt-0.5 truncate">
                    {parsed.detectedVehicleNo || 'Not detected'}
                  </div>
                  {matchedVehicleEntry && (
                    <div className="text-[10px] text-emerald-700 truncate">
                      {matchedVehicleEntry.transporterName || matchedVehicleEntry.driverName}
                    </div>
                  )}
                </div>
                <div className="bg-white border border-slate-200 rounded p-2">
                  <div className="text-[10px] text-slate-500 uppercase">Channel / POS</div>
                  <div className="font-semibold text-slate-900 mt-0.5 truncate">
                    {parsed.detectedChannel
                      ? formatDispatchChannelLabel(parsed.detectedChannel, parsed.detectedPosCode)
                      : 'Auto / Standard'}
                  </div>
                </div>
                <div className="bg-white border border-slate-200 rounded p-2">
                  <div className="text-[10px] text-slate-500 uppercase">Est. Total Load</div>
                  <div className="font-mono-num font-bold text-emerald-800 mt-0.5">
                    {parsed.estimatedBags} Bags · {parsed.estimatedMt.toFixed(2)} MT
                  </div>
                </div>
              </div>

              {/* Matched Parties */}
              {parsed.matchedParties.length > 0 ? (
                <div className="space-y-1.5">
                  <div className="text-[11px] font-semibold text-emerald-900 flex items-center gap-1">
                    <CheckCircle2 className="w-3.5 h-3.5 text-emerald-700" />
                    Matched Pending Parties ({parsed.matchedParties.length} in loading order)
                  </div>
                  <div className="max-h-44 overflow-y-auto bg-white border border-slate-200 rounded divide-y divide-slate-100">
                    {parsed.matchedParties.map((m) => (
                      <div
                        key={m.token + m.drCode}
                        className="px-3 py-1.5 flex items-center justify-between gap-2"
                      >
                        <div className="min-w-0 flex items-center gap-2">
                          <span className="font-mono-num font-bold text-slate-900 shrink-0">
                            {m.token}
                          </span>
                          <span className="font-mono-num text-slate-400 shrink-0">
                            {m.drCode}
                          </span>
                          <span className="truncate font-medium text-slate-800">
                            {m.partyName}
                          </span>
                        </div>
                        <div className="font-mono-num shrink-0 text-right">
                          <span className="text-slate-500 mr-2">{m.route || '—'}</span>
                          <strong className="text-slate-900">{m.availQty}b</strong>
                          <span className="text-slate-500 ml-1">({m.availMt.toFixed(2)}T)</span>
                          {m.hintQty && (
                            <span className="ml-1.5 px-1.5 py-0.5 rounded bg-blue-50 text-blue-800 text-[10px]">
                              msg:{m.hintQty}
                            </span>
                          )}
                        </div>
                      </div>
                    ))}
                  </div>
                </div>
              ) : (
                <div className="p-3 bg-amber-50 border border-amber-200 rounded text-amber-900">
                  Is message se koi unplanned pending AG/DR/SO match nahi hua. Check karein ki pending order file loaded hai aur party already archived to nahi hai.
                </div>
              )}

              {parsed.unmatchedTokens.length > 0 && (
                <div className="text-[11px] text-amber-800 font-medium">
                  Unmatched tokens/numbers:{' '}
                  <span className="font-mono-num">{parsed.unmatchedTokens.join(', ')}</span>
                </div>
              )}
            </div>
          ) : (
            <div className="p-4 border border-dashed border-slate-200 rounded text-center text-slate-500">
              <Sparkles className="w-5 h-5 text-emerald-600 mx-auto mb-1" />
              Message paste karte hi live party match, route, gaadi aur total MT yahan dikhega.
            </div>
          )}
        </div>

        <div className="px-5 py-3 border-t border-slate-200 bg-slate-50 flex items-center justify-end gap-2">
          <button
            type="button"
            onClick={onClose}
            className="px-3.5 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-100 rounded-md"
          >
            Cancel
          </button>
          <button
            type="button"
            disabled={!parsed || parsed.extractedTokens.length === 0}
            onClick={() => {
              if (!parsed) return;
              onApplyDraft({
                tokensText: parsed.extractedTokens.join(' '),
                vehicleNo: parsed.detectedVehicleNo || undefined,
                routeFilter: parsed.detectedRoute || undefined,
                planMode: parsed.detectedChannel || undefined,
                posCode: parsed.detectedPosCode || undefined,
              });
              onClose();
            }}
            className="inline-flex items-center gap-1.5 px-4 py-1.5 text-xs font-semibold text-white bg-emerald-700 hover:bg-emerald-800 disabled:opacity-45 rounded-md"
          >
            <Truck className="w-3.5 h-3.5" />
            Load {parsed?.extractedTokens.length || 0} Parties into Quick Input
          </button>
        </div>
      </div>
    </div>
  );
};

/* =========================================================
   2. SAP VL06O / BILLING EXCEL AUTO-RECONCILER MODAL
   ========================================================= */

interface SapBillingReconcilerModalProps {
  open: boolean;
  onClose: () => void;
  archive: ArchiveRecord[];
  onApplyMatchedObds: (pairs: Array<{ demandId: string; obdNo: string }>) => void;
  onLoadDemand?: (demandId: string) => void;
}

export const SapBillingReconcilerModal: React.FC<SapBillingReconcilerModalProps> = ({
  open,
  onClose,
  archive,
  onApplyMatchedObds,
  onLoadDemand,
}) => {
  const fileRef = useRef<HTMLInputElement | null>(null);
  const [result, setResult] = useState<SapBillingReconcileResult | null>(null);
  const [errorMsg, setErrorMsg] = useState('');
  const [activeSubTab, setActiveSubTab] = useState<'matches' | 'mismatches' | 'unmatched'>('matches');
  const [selectedDemands, setSelectedDemands] = useState<Set<string>>(() => new Set());

  const handleUploadFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    setErrorMsg('');
    try {
      const { lines, fileName } = await parseSapBillingReportFile(file);
      const rec = reconcileSapBillingAgainstArchive(lines, archive, fileName);
      setResult(rec);
      const autoCheck = new Set<string>();
      for (const m of rec.demandMatches) {
        if (m.suggestedObdNos.length > 0 && !m.existingObdNo) {
          autoCheck.add(m.demandId);
        }
      }
      setSelectedDemands(autoCheck);
      setActiveSubTab('matches');
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : 'Unable to parse SAP VL06O/Billing file.');
    }
  };

  if (!open) return null;

  const toggleSelect = (demandId: string) => {
    setSelectedDemands((prev) => {
      const next = new Set(prev);
      if (next.has(demandId)) next.delete(demandId);
      else next.add(demandId);
      return next;
    });
  };

  const handleApplySelected = () => {
    if (!result) return;
    const pairs: Array<{ demandId: string; obdNo: string }> = [];
    for (const m of result.demandMatches) {
      if (selectedDemands.has(m.demandId) && m.suggestedObdNos.length > 0) {
        pairs.push({
          demandId: m.demandId,
          obdNo: m.suggestedObdNos.join(', '),
        });
      }
    }
    if (pairs.length === 0) return;
    onApplyMatchedObds(pairs);
    onClose();
  };

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/50 flex items-center justify-center p-4 no-print">
      <input
        ref={fileRef}
        type="file"
        accept=".xlsx,.xls,.xlsm,.csv"
        onChange={handleUploadFile}
        className="hidden"
      />
      <div className="bg-white border border-slate-200 rounded-lg shadow-xl max-w-5xl w-full max-h-[90vh] flex flex-col overflow-hidden">
        <div className="px-5 py-3.5 border-b border-slate-200 flex items-center justify-between gap-3">
          <div className="flex items-center gap-2.5">
            <FileSpreadsheet className="w-5 h-5 text-blue-700 shrink-0" />
            <div>
              <h2 className="text-sm font-semibold text-slate-900">
                SAP VL06O / Billing Excel Auto-Reconciler
              </h2>
              <p className="text-[11px] text-slate-500">
                SAP Delivery / VL06O / VF05N sheet upload karein — Sales Order + Material match karke OBD punch karein aur short-bill difference pakdein.
              </p>
            </div>
          </div>
          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={() => fileRef.current?.click()}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md"
            >
              <Upload className="w-3.5 h-3.5" />
              {result ? 'Upload Another File' : 'Upload SAP Excel / CSV'}
            </button>
            <button
              type="button"
              onClick={onClose}
              className="p-1 text-slate-400 hover:text-slate-700 rounded"
              aria-label="Close SAP Reconciler"
            >
              <X className="w-4 h-4" />
            </button>
          </div>
        </div>

        <div className="p-5 space-y-4 overflow-y-auto flex-1 text-xs">
          {errorMsg && (
            <div className="p-3 bg-red-50 border border-red-200 rounded text-red-800 font-medium">
              {errorMsg}
            </div>
          )}

          {!result ? (
            <div className="border-2 border-dashed border-slate-300 rounded-lg p-10 text-center space-y-3 bg-slate-50/70">
              <FileSpreadsheet className="w-8 h-8 text-blue-600 mx-auto" />
              <div className="text-sm font-semibold text-slate-900">
                SAP VL06O / Delivery / Billing Excel Upload Karein
              </div>
              <p className="text-xs text-slate-500 max-w-lg mx-auto">
                Supported columns: <strong>Delivery / OBD No</strong>,{' '}
                <strong>Reference / Sales Order</strong>, <strong>Material Code</strong>,{' '}
                <strong>Delivery Qty / Billed Qty</strong>, Sold-to / DR Code, Vehicle No.
              </p>
              <button
                type="button"
                onClick={() => fileRef.current?.click()}
                className="inline-flex items-center gap-2 px-4 py-2 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md"
              >
                <Upload className="w-4 h-4" />
                Choose SAP .xlsx / .csv File
              </button>
            </div>
          ) : (
            <>
              {/* Summary KPIs */}
              <div className="grid grid-cols-2 sm:grid-cols-5 border border-slate-200 rounded-lg divide-y sm:divide-y-0 sm:divide-x divide-slate-200 bg-slate-50">
                <div className="p-3">
                  <div className="text-[11px] text-slate-500">File</div>
                  <div className="font-semibold text-slate-900 truncate" title={result.fileName}>
                    {result.fileName}
                  </div>
                  <div className="text-[11px] font-mono-num text-slate-500">
                    {result.totalSapRows} SAP lines
                  </div>
                </div>
                <div className="p-3">
                  <div className="text-[11px] text-slate-500">Demands Matched</div>
                  <div className="text-lg font-bold font-mono-num text-blue-700">
                    {result.demandMatches.length}
                  </div>
                </div>
                <div className="p-3">
                  <div className="text-[11px] text-emerald-700">Ready to Auto-Punch</div>
                  <div className="text-lg font-bold font-mono-num text-emerald-700">
                    {result.readyToPunchCount}
                  </div>
                </div>
                <div className="p-3">
                  <div className="text-[11px] text-red-700">Qty Mismatches</div>
                  <div className="text-lg font-bold font-mono-num text-red-700">
                    {result.mismatches.length}
                  </div>
                </div>
                <div className="p-3">
                  <div className="text-[11px] text-amber-700">Unmatched SAP Lines</div>
                  <div className="text-lg font-bold font-mono-num text-amber-700">
                    {result.unmatchedSapRows.length}
                  </div>
                </div>
              </div>

              {/* Sub Tabs */}
              <div className="flex flex-wrap items-center gap-2 border-b border-slate-200 pb-2">
                <button
                  type="button"
                  onClick={() => setActiveSubTab('matches')}
                  className={`px-3 py-1.5 rounded-md font-semibold ${
                    activeSubTab === 'matches'
                      ? 'bg-slate-900 text-white'
                      : 'bg-slate-100 text-slate-700 hover:bg-slate-200'
                  }`}
                >
                  Matched Demands ({result.demandMatches.length})
                </button>
                <button
                  type="button"
                  onClick={() => setActiveSubTab('mismatches')}
                  className={`px-3 py-1.5 rounded-md font-semibold ${
                    activeSubTab === 'mismatches'
                      ? 'bg-red-700 text-white'
                      : 'bg-red-50 text-red-800 hover:bg-red-100'
                  }`}
                >
                  Qty Mismatches ({result.mismatches.length})
                </button>
                <button
                  type="button"
                  onClick={() => setActiveSubTab('unmatched')}
                  className={`px-3 py-1.5 rounded-md font-semibold ${
                    activeSubTab === 'unmatched'
                      ? 'bg-amber-700 text-white'
                      : 'bg-amber-50 text-amber-900 hover:bg-amber-100'
                  }`}
                >
                  Unmatched SAP Rows ({result.unmatchedSapRows.length})
                </button>
              </div>

              {activeSubTab === 'matches' && (
                <div className="border border-slate-200 rounded-md overflow-x-auto">
                  <table className="w-full border-collapse text-xs">
                    <thead>
                      <tr className="bg-slate-900 text-white">
                        <th className="py-2 px-2.5 text-center w-10">Use</th>
                        <th className="py-2 px-2.5 text-left">Demand ID</th>
                        <th className="py-2 px-2.5 text-left">Colour</th>
                        <th className="py-2 px-2.5 text-left">Gaadi No</th>
                        <th className="py-2 px-2.5 text-center">Lines Matched</th>
                        <th className="py-2 px-2.5 text-right">Planned Qty</th>
                        <th className="py-2 px-2.5 text-right">SAP Billed Qty</th>
                        <th className="py-2 px-2.5 text-left">Existing OBD</th>
                        <th className="py-2 px-2.5 text-left">SAP OBD From Excel</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-200">
                      {result.demandMatches.length === 0 ? (
                        <tr>
                          <td colSpan={9} className="py-8 text-center text-slate-500">
                            No Archive demands matched Sales Orders/DR codes in this SAP sheet.
                          </td>
                        </tr>
                      ) : (
                        result.demandMatches.map((m) => (
                          <tr
                            key={m.demandId}
                            className={m.hasMismatch ? 'bg-red-50/40' : 'hover:bg-slate-50'}
                          >
                            <td className="py-2 px-2.5 text-center">
                              <input
                                type="checkbox"
                                checked={selectedDemands.has(m.demandId)}
                                disabled={m.suggestedObdNos.length === 0}
                                onChange={() => toggleSelect(m.demandId)}
                                className="rounded border-slate-300 text-emerald-700"
                              />
                            </td>
                            <td className="py-2 px-2.5 font-mono-num font-semibold">
                              {onLoadDemand ? (
                                <button
                                  type="button"
                                  onClick={() => {
                                    onLoadDemand(m.demandId);
                                    onClose();
                                  }}
                                  className="text-blue-700 hover:underline"
                                >
                                  {m.demandId}
                                </button>
                              ) : (
                                m.demandId
                              )}
                            </td>
                            <td className="py-2 px-2.5 font-mono-num font-bold text-slate-800">
                              {m.colorCode}
                            </td>
                            <td className="py-2 px-2.5 font-mono-num font-semibold">
                              {m.vehicleNo}
                            </td>
                            <td className="py-2 px-2.5 text-center font-mono-num">
                              {m.matchedLines} / {m.totalLines}
                            </td>
                            <td className="py-2 px-2.5 text-right font-mono-num">{m.plannedQty}</td>
                            <td
                              className={`py-2 px-2.5 text-right font-mono-num font-bold ${
                                m.hasMismatch ? 'text-red-700' : 'text-emerald-700'
                              }`}
                            >
                              {m.sapBilledQty}
                            </td>
                            <td className="py-2 px-2.5 font-mono-num text-slate-500">
                              {m.existingObdNo || '—'}
                            </td>
                            <td className="py-2 px-2.5 font-mono-num font-bold text-emerald-800">
                              {m.suggestedObdNos.join(', ') || '—'}
                            </td>
                          </tr>
                        ))
                      )}
                    </tbody>
                  </table>
                </div>
              )}

              {activeSubTab === 'mismatches' && (
                <div className="border border-slate-200 rounded-md overflow-x-auto">
                  <table className="w-full border-collapse text-xs">
                    <thead>
                      <tr className="bg-red-900 text-white">
                        <th className="py-2 px-2.5 text-left">Demand / Gaadi</th>
                        <th className="py-2 px-2.5 text-left">Sales Order</th>
                        <th className="py-2 px-2.5 text-left">Party</th>
                        <th className="py-2 px-2.5 text-left">Material</th>
                        <th className="py-2 px-2.5 text-right">Planned</th>
                        <th className="py-2 px-2.5 text-right">SAP Billed</th>
                        <th className="py-2 px-2.5 text-right">Diff</th>
                        <th className="py-2 px-2.5 text-left">OBD</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-200">
                      {result.mismatches.length === 0 ? (
                        <tr>
                          <td colSpan={8} className="py-8 text-center text-emerald-700 font-medium">
                            All matched SAP billed quantities match your Planned Demand 100%!
                          </td>
                        </tr>
                      ) : (
                        result.mismatches.map((mm, idx) => (
                          <tr key={`${mm.demandId}_${mm.salesOrder}_${idx}`} className="bg-red-50/30">
                            <td className="py-2 px-2.5 font-mono-num">
                              <strong>{mm.demandId}</strong> · {mm.vehicleNo}
                            </td>
                            <td className="py-2 px-2.5 font-mono-num">{mm.salesOrder}</td>
                            <td className="py-2 px-2.5">
                              {mm.drCode} · {mm.partyName}
                            </td>
                            <td className="py-2 px-2.5">
                              {mm.productDescription} ({mm.materialCode})
                            </td>
                            <td className="py-2 px-2.5 text-right font-mono-num">{mm.plannedQty}</td>
                            <td className="py-2 px-2.5 text-right font-mono-num font-bold">
                              {mm.sapBilledQty}
                            </td>
                            <td className="py-2 px-2.5 text-right font-mono-num font-bold text-red-700">
                              {mm.diffQty > 0 ? `+${mm.diffQty}` : mm.diffQty}
                            </td>
                            <td className="py-2 px-2.5 font-mono-num">{mm.obdNo || '—'}</td>
                          </tr>
                        ))
                      )}
                    </tbody>
                  </table>
                </div>
              )}

              {activeSubTab === 'unmatched' && (
                <div className="border border-slate-200 rounded-md overflow-x-auto">
                  <table className="w-full border-collapse text-xs">
                    <thead>
                      <tr className="bg-amber-900 text-white">
                        <th className="py-2 px-2.5 text-left">Excel Row</th>
                        <th className="py-2 px-2.5 text-left">SAP OBD</th>
                        <th className="py-2 px-2.5 text-left">Sales Order</th>
                        <th className="py-2 px-2.5 text-left">DR Code</th>
                        <th className="py-2 px-2.5 text-left">Material</th>
                        <th className="py-2 px-2.5 text-right">Billed Qty</th>
                        <th className="py-2 px-2.5 text-left">Vehicle</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-200">
                      {result.unmatchedSapRows.length === 0 ? (
                        <tr>
                          <td colSpan={7} className="py-8 text-center text-emerald-700 font-medium">
                            Zero unmatched SAP rows! Every line matched Archive.
                          </td>
                        </tr>
                      ) : (
                        result.unmatchedSapRows.slice(0, 150).map((u, i) => (
                          <tr key={`${u.obdNo}_${u.salesOrder}_${i}`}>
                            <td className="py-1.5 px-2.5 font-mono-num text-slate-500">#{u.rowNum}</td>
                            <td className="py-1.5 px-2.5 font-mono-num font-semibold">{u.obdNo}</td>
                            <td className="py-1.5 px-2.5 font-mono-num">{u.salesOrder || '—'}</td>
                            <td className="py-1.5 px-2.5 font-mono-num">{u.drCode || '—'}</td>
                            <td className="py-1.5 px-2.5">
                              {u.productDescription} ({u.materialCode})
                            </td>
                            <td className="py-1.5 px-2.5 text-right font-mono-num">{u.billedQty}</td>
                            <td className="py-1.5 px-2.5 font-mono-num">{u.vehicleNo || '—'}</td>
                          </tr>
                        ))
                      )}
                    </tbody>
                  </table>
                </div>
              )}
            </>
          )}
        </div>

        <div className="px-5 py-3 border-t border-slate-200 bg-slate-50 flex flex-wrap items-center justify-between gap-2">
          <div className="text-[11px] text-slate-600 flex items-center gap-1.5">
            <AlertTriangle className="w-3.5 h-3.5 text-amber-600 shrink-0" />
            <span>
              Checkboxes pre-select un-punched demands; you can also re-punch/update OBD for already punched demands.
            </span>
          </div>
          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={onClose}
              className="px-3.5 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-100 rounded-md"
            >
              Close
            </button>
            <button
              type="button"
              disabled={!result || selectedDemands.size === 0}
              onClick={handleApplySelected}
              className="inline-flex items-center gap-1.5 px-4 py-1.5 text-xs font-semibold text-white bg-emerald-700 hover:bg-emerald-800 disabled:opacity-45 rounded-md"
            >
              <ClipboardCheck className="w-3.5 h-3.5" />
              Auto-Punch {selectedDemands.size} Selected OBDs
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};
