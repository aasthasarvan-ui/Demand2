import React, { useDeferredValue, useEffect, useMemo, useState } from 'react';
import {
  Check,
  CheckCircle2,
  ClipboardCheck,
  Copy,
  DatabaseBackup,
  Download,
  Eye,
  FileSpreadsheet,
  Keyboard,
  Layers,
  MinusCircle,
  Printer,
  RotateCcw,
  Search,
  Trash2,
  Upload,
} from 'lucide-react';
import {
  ArchiveRecord,
  CleanedOrderRow,
  DemandMatrixData,
  ProductTallyRow,
  RemainingBalanceRow,
  SapPunchLine,
  VehicleSummaryRow,
} from '../types/demand';
import { copyTextToClipboard, uniqueNonEmpty } from '../utils/clipboard';
import { getDemandColorTheme } from '../utils/colorEngine';
import {
  buildSapVl01nGridText,
  buildSapVl01nVbsScript,
  formatDispatchChannelLabel,
  formatDisplayDateTime,
  getDistinctDemandSummaries,
  normalizeSkuKey,
} from '../utils/demandEngine';
import { computeSapCollectiveClusters } from '../utils/opsEngine';
import { CopyableValue, QuickCopyButton } from './CopyableValue';

/* =========================================================
   4. SAP PUNCH LIST (OBD_Punch_Sheet)
   ========================================================= */
interface SapPunchViewProps {
  lines: SapPunchLine[];
  currentMatrix: DemandMatrixData | null;
  materialSlocs?: Record<string, string>;
  onOpenBulkObdModal?: () => void;
  onOpenSapBillingReconciler?: () => void;
  onExportExcel: () => void;
  onGoToDemandView: () => void;
}

export const SapPunchView: React.FC<SapPunchViewProps> = ({
  lines,
  currentMatrix,
  materialSlocs = {},
  onOpenBulkObdModal,
  onOpenSapBillingReconciler,
  onExportExcel,
  onGoToDemandView,
}) => {
  const [search, setSearch] = useState('');
  const deferredSearch = useDeferredValue(search);
  const [copiedMode, setCopiedMode] = useState<'none' | 'so' | 'mat' | 'sap_tsv' | 'vl01n' | 'full'>('none');
  const [groupBySloc, setGroupBySloc] = useState(false);
  const [stepperActive, setStepperActive] = useState(false);
  const [cursorIdx, setCursorIdx] = useState(0);

  const getLineSloc = (materialCode: string) =>
    materialSlocs[materialCode.trim().toUpperCase()] ||
    materialSlocs[normalizeSkuKey(materialCode)] ||
    'FG01';

  const filtered = useMemo(() => {
    const q = deferredSearch.trim().toLowerCase();
    const base = !q
      ? lines
      : lines.filter(
          (l) =>
            l.vehicleNo.toLowerCase().includes(q) ||
            l.drCode.toLowerCase().includes(q) ||
            l.agNo.toLowerCase().includes(q) ||
            l.salesOrder.toLowerCase().includes(q) ||
            l.materialCode.toLowerCase().includes(q) ||
            l.productDescription.toLowerCase().includes(q) ||
            (l.posCode || '').toLowerCase().includes(q) ||
            (l.channel || '').toLowerCase().includes(q)
        );
    if (!groupBySloc) return base;
    return [...base].sort((a, b) => {
      const sa =
        materialSlocs[a.materialCode.trim().toUpperCase()] ||
        materialSlocs[normalizeSkuKey(a.materialCode)] ||
        'FG01';
      const sb =
        materialSlocs[b.materialCode.trim().toUpperCase()] ||
        materialSlocs[normalizeSkuKey(b.materialCode)] ||
        'FG01';
      if (sa !== sb) return sa.localeCompare(sb);
      return a.salesOrder.localeCompare(b.salesOrder);
    });
  }, [lines, deferredSearch, groupBySloc, materialSlocs]);

  const collectiveClusters = useMemo(
    () => computeSapCollectiveClusters(filtered),
    [filtered]
  );

  useEffect(() => {
    setCursorIdx((prev) => Math.min(prev, Math.max(0, filtered.length - 1)));
  }, [filtered.length]);

  useEffect(() => {
    if (!stepperActive || filtered.length === 0) return;
    const onKeyDown = (e: KeyboardEvent) => {
      const tag = (e.target as HTMLElement | null)?.tagName;
      if (tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT') return;
      if (e.key === 'ArrowDown' || e.key === ' ' || e.key === 'Enter') {
        e.preventDefault();
        const cur = filtered[cursorIdx];
        if (cur) {
          void copyTextToClipboard(
            `${cur.salesOrder}\t${cur.materialCode}\t${cur.dispatchQty}`,
            `Line #${cursorIdx + 1} (SO ${cur.salesOrder})`
          );
        }
        setCursorIdx((prev) => (prev + 1) % filtered.length);
      } else if (e.key === 'ArrowUp') {
        e.preventDefault();
        setCursorIdx((prev) => (prev - 1 + filtered.length) % filtered.length);
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [stepperActive, filtered, cursorIdx]);

  const totalQty = useMemo(
    () => filtered.reduce((acc, l) => acc + l.dispatchQty, 0),
    [filtered]
  );

  const uniqueSalesOrders = useMemo(() => {
    const seen = new Set<string>();
    const list: string[] = [];
    for (const l of filtered) {
      const so = (l.salesOrder || '').trim();
      if (so && !seen.has(so)) {
        seen.add(so);
        list.push(so);
      }
    }
    return list;
  }, [filtered]);

  const uniqueMaterials = useMemo(
    () => uniqueNonEmpty(filtered.map((l) => l.materialCode)),
    [filtered]
  );

  const uniqueDrCodes = useMemo(
    () => uniqueNonEmpty(filtered.map((l) => l.drCode)),
    [filtered]
  );

  const copyTextWithMode = async (
    text: string,
    mode: 'so' | 'mat' | 'sap_tsv' | 'vl01n' | 'full',
    label: string
  ) => {
    const ok = await copyTextToClipboard(text, label);
    if (ok) {
      setCopiedMode(mode);
      setTimeout(() => setCopiedMode('none'), 1900);
    }
  };

  // 1-Click Copy: Unique Sales Orders (newline-separated) for SAP VL10B Multiple Selection
  const handleCopyVl10bSalesOrders = () => {
    void copyTextWithMode(
      uniqueSalesOrders.join('\n'),
      'so',
      `Sales Orders (${uniqueSalesOrders.length})`
    );
  };

  // 1-Click Copy: Tab-separated (Sales Order \t Material Code \t Dispatch Qty) for SAP GUI / Excel paste
  const handleCopySapMaterialQty = () => {
    const body = filtered
      .map((l) => [l.salesOrder, l.materialCode, l.dispatchQty].join('\t'))
      .join('\n');
    void copyTextWithMode(body, 'sap_tsv', 'SAP Punch (SO + Mat + Qty)');
  };

  const handleCopyVl01nGrid = () => {
    const text = currentMatrix
      ? buildSapVl01nGridText(currentMatrix, materialSlocs)
      : filtered
          .map((l) => [l.salesOrder, l.materialCode, l.dispatchQty, getLineSloc(l.materialCode)].join('\t'))
          .join('\n');
    void copyTextWithMode(text, 'vl01n', 'SAP VL01N Grid (SO+Mat+Qty+SLoc)');
  };

  const handleDownloadSapVbs = () => {
    if (!currentMatrix) return;
    const script = buildSapVl01nVbsScript(currentMatrix, materialSlocs);
    const blob = new Blob([script], { type: 'text/plain;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${currentMatrix.demandId}_${currentMatrix.vehicleNo || 'TRUCK'}_SAP_VL01N.vbs`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  };

  const handleCopyTsv = () => {
    const header = [
      'SR',
      'Vehicle No',
      'Route',
      'AG No',
      'DR Code',
      'Sales Order',
      'Material Code',
      'Product Description',
      'Dispatch Qty',
      'Channel / Market',
      'POS Code',
    ].join('\t');
    const body = filtered
      .map((l) =>
        [
          l.sr,
          l.vehicleNo,
          l.route,
          l.agNo,
          l.drCode,
          l.salesOrder,
          l.materialCode,
          l.productDescription,
          l.dispatchQty,
          formatDispatchChannelLabel(l.channel, l.posCode),
          l.posCode || '',
        ].join('\t')
      )
      .join('\n');
    void copyTextWithMode(`${header}\n${body}`, 'full', 'SAP Punch Table (TSV)');
  };

  if (lines.length === 0) {
    return (
      <div className="bg-white border border-slate-200 rounded-lg p-12 text-center">
        <h2 className="text-lg font-semibold text-slate-900">No SAP Punch Lines Yet</h2>
        <p className="text-sm text-slate-500 mt-1.5 max-w-md mx-auto">
          Generate or preview a demand first, then run SAP Punch List to flatten the demand matrix
          into row-wise SAP OBD entry lines.
        </p>
        <button
          type="button"
          onClick={onGoToDemandView}
          className="mt-5 px-4 py-2 text-sm font-medium text-white bg-blue-700 hover:bg-blue-800 rounded-md transition-colors"
        >
          Open Demand View
        </button>
      </div>
    );
  }

  return (
    <div className="space-y-4">
      <div className="no-print bg-white border border-slate-200 rounded-lg px-4 py-3 flex flex-wrap items-center justify-between gap-3">
        <div>
          <h1 className="text-base font-semibold text-slate-900">OBD Punch Sheet (SAP Ready)</h1>
          <p className="text-xs text-slate-500 mt-0.5">
            {currentMatrix
              ? `Source: ${currentMatrix.demandId} · Vehicle ${currentMatrix.vehicleNo} · ${lines.length} punch lines · ${uniqueSalesOrders.length} unique SOs`
              : `${lines.length} punch lines · ${uniqueSalesOrders.length} unique SOs ready for SAP`}
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <div className="relative">
            <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
            <input
              type="text"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder="Filter SO, DR, Material..."
              className="pl-8 pr-3 py-1.5 text-xs border border-slate-300 rounded-md w-44 focus:outline-none focus:ring-2 focus:ring-blue-600"
            />
          </div>
          <button
            type="button"
            onClick={handleCopyVl10bSalesOrders}
            title="Copy unique Sales Orders (1 per line) to paste directly into SAP VL10B Multiple Selection"
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-amber-900 bg-amber-50 border border-amber-300 hover:bg-amber-100 rounded-md transition-colors whitespace-nowrap"
          >
            {copiedMode === 'so' ? (
              <Check className="w-3.5 h-3.5 text-emerald-600" />
            ) : (
              <Copy className="w-3.5 h-3.5 text-amber-700" />
            )}
            {copiedMode === 'so'
              ? `Copied ${uniqueSalesOrders.length} SOs`
              : `Copy SO List (VL10B · ${uniqueSalesOrders.length})`}
          </button>
          <button
            type="button"
            onClick={() =>
              void copyTextWithMode(
                uniqueMaterials.join('\n'),
                'mat',
                `Material Codes (${uniqueMaterials.length})`
              )
            }
            title="Copy unique Material Codes (1 per line) for SAP VL10B / Yellow-Arrow Paste"
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-indigo-800 bg-indigo-50 border border-indigo-200 hover:bg-indigo-100 rounded-md transition-colors whitespace-nowrap"
          >
            {copiedMode === 'mat' ? (
              <Check className="w-3.5 h-3.5 text-emerald-600" />
            ) : (
              <Copy className="w-3.5 h-3.5 text-indigo-700" />
            )}
            {copiedMode === 'mat' ? 'Copied Materials' : `Copy Materials (${uniqueMaterials.length})`}
          </button>
          <QuickCopyButton
            getText={() => uniqueDrCodes.join('\n')}
            label={`Copy DRs (${uniqueDrCodes.length})`}
            copiedLabel={`Copied ${uniqueDrCodes.length} DRs`}
            toastLabel={`DR Codes (${uniqueDrCodes.length})`}
            title="Copy all filtered unique DR Codes together (1 per line)"
            disabled={uniqueDrCodes.length === 0}
            tone="blue"
          />
          <button
            type="button"
            onClick={handleCopySapMaterialQty}
            title="Copy Sales Order + Material Code + Qty (Tab-Separated) for direct SAP GUI / Excel paste"
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-blue-800 bg-blue-50 border border-blue-200 hover:bg-blue-100 rounded-md transition-colors whitespace-nowrap"
          >
            {copiedMode === 'sap_tsv' ? (
              <Check className="w-3.5 h-3.5 text-emerald-600" />
            ) : (
              <Copy className="w-3.5 h-3.5 text-blue-700" />
            )}
            {copiedMode === 'sap_tsv' ? 'Copied SO+Mat+Qty' : 'Copy SO + Mat + Qty'}
          </button>
          <button
            type="button"
            onClick={handleCopyVl01nGrid}
            title="Copy SO + Material + Qty + Storage Location (SLoc) TSV for SAP VL01N / VL02N"
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-sky-900 bg-sky-50 border border-sky-200 hover:bg-sky-100 rounded-md transition-colors whitespace-nowrap"
          >
            {copiedMode === 'vl01n' ? (
              <Check className="w-3.5 h-3.5 text-emerald-600" />
            ) : (
              <Copy className="w-3.5 h-3.5 text-sky-700" />
            )}
            {copiedMode === 'vl01n' ? 'Copied VL01N Grid' : 'VL01N Grid (+SLoc)'}
          </button>
          {currentMatrix && !currentMatrix.isMultiDemand && (
            <button
              type="button"
              onClick={handleDownloadSapVbs}
              title="Download SAP GUI Scripting .vbs file for VL01N auto-fill"
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-indigo-900 bg-indigo-50 border border-indigo-200 hover:bg-indigo-100 rounded-md transition-colors whitespace-nowrap"
            >
              <Download className="w-3.5 h-3.5 text-indigo-700" />
              SAP .vbs Script
            </button>
          )}
          <button
            type="button"
            onClick={() => setGroupBySloc((v) => !v)}
            title="Sort and split punch lines by Godown Storage Location (SLoc)"
            className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium rounded-md border transition-colors whitespace-nowrap ${
              groupBySloc
                ? 'bg-teal-700 text-white border-teal-700'
                : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
            }`}
          >
            <Layers className="w-3.5 h-3.5" />
            Group by SLoc
          </button>
          <button
            type="button"
            onClick={() => setStepperActive((v) => !v)}
            title="Rapid SAP Keyboard Stepper — press Space / Enter / Down Arrow to copy active line & advance"
            className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium rounded-md border transition-colors whitespace-nowrap ${
              stepperActive
                ? 'bg-slate-900 text-white border-slate-900'
                : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
            }`}
          >
            <Keyboard className="w-3.5 h-3.5" />
            {stepperActive ? 'Stepper ON' : 'Rapid Punch Keys'}
          </button>
          {onOpenBulkObdModal && (
            <button
              type="button"
              onClick={onOpenBulkObdModal}
              title="Paste generated SAP OBD numbers back against SO / Demand IDs in 1 click"
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-emerald-800 bg-emerald-50 border border-emerald-300 hover:bg-emerald-100 rounded-md transition-colors whitespace-nowrap"
            >
              <ClipboardCheck className="w-3.5 h-3.5" />
              Bulk Paste OBDs
            </button>
          )}
          {onOpenSapBillingReconciler && (
            <button
              type="button"
              onClick={onOpenSapBillingReconciler}
              title="Upload SAP VL06O / Billing Excel to auto-match OBDs & detect short-billed qty"
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-blue-800 bg-blue-50 border border-blue-300 hover:bg-blue-100 rounded-md transition-colors whitespace-nowrap"
            >
              <FileSpreadsheet className="w-3.5 h-3.5" />
              Reconcile SAP VL06O
            </button>
          )}
          <button
            type="button"
            onClick={handleCopyTsv}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md transition-colors whitespace-nowrap"
          >
            {copiedMode === 'full' ? (
              <Check className="w-3.5 h-3.5 text-emerald-600" />
            ) : (
              <Copy className="w-3.5 h-3.5" />
            )}
            {copiedMode === 'full' ? 'Copied Table' : 'Copy Full Table'}
          </button>
          <button
            type="button"
            onClick={() => window.print()}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md transition-colors whitespace-nowrap"
          >
            <Printer className="w-3.5 h-3.5" />
            Print B&amp;W
          </button>
          <button
            type="button"
            onClick={onExportExcel}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-white bg-blue-700 hover:bg-blue-800 rounded-md transition-colors whitespace-nowrap"
          >
            <FileSpreadsheet className="w-3.5 h-3.5" />
            Export Punch .xlsx
          </button>
        </div>
      </div>

      {/* Keyboard Rapid-Punch Stepper Bar */}
      {stepperActive && filtered.length > 0 && (
        <div className="no-print bg-slate-900 text-white rounded-lg px-4 py-2.5 flex flex-wrap items-center justify-between gap-3 text-xs">
          <div className="flex flex-wrap items-center gap-2">
            <Keyboard className="w-4 h-4 text-emerald-400" />
            <span>
              Rapid Stepper Line{' '}
              <strong className="font-mono-num text-emerald-300">
                #{cursorIdx + 1} / {filtered.length}
              </strong>
              :
            </span>
            <span className="font-mono-num bg-white/10 px-2 py-0.5 rounded">
              SO {filtered[cursorIdx]?.salesOrder || '—'} · Mat {filtered[cursorIdx]?.materialCode} ·
              Qty {filtered[cursorIdx]?.dispatchQty}
            </span>
            <span className="text-slate-400">(Press Space / Enter / ↓ to copy &amp; next)</span>
          </div>
          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={() => {
                const cur = filtered[cursorIdx];
                if (cur) {
                  void copyTextToClipboard(
                    `${cur.salesOrder}\t${cur.materialCode}\t${cur.dispatchQty}`,
                    `Line #${cursorIdx + 1}`
                  );
                }
                setCursorIdx((p) => (p + 1) % filtered.length);
              }}
              className="px-3 py-1 bg-emerald-600 hover:bg-emerald-500 rounded font-semibold"
            >
              Copy &amp; Next →
            </button>
          </div>
        </div>
      )}

      {/* SAP Collective Delivery Cluster Banner */}
      {collectiveClusters.length > 0 && (
        <div className="no-print bg-sky-50 border border-sky-200 rounded-lg px-4 py-2.5 text-xs flex flex-wrap items-center justify-between gap-2">
          <div className="text-sky-950">
            <strong>SAP Collective Delivery Clusters ({collectiveClusters.length}):</strong> Single
            dealer with 2+ SOs — VL10A me ek sath club karke 1 OBD/e-Way bana sakte hain:
          </div>
          <div className="flex flex-wrap items-center gap-2">
            {collectiveClusters.map((c) => (
              <button
                key={c.drCode}
                type="button"
                onClick={() =>
                  void copyTextToClipboard(
                    c.salesOrders.join('\n'),
                    `Cluster SOs (${c.partyName})`
                  )
                }
                className="px-2.5 py-1 bg-white hover:bg-sky-100 border border-sky-300 rounded font-mono-num text-[11px] font-semibold text-sky-900"
              >
                {c.partyName} ({c.salesOrders.length} SOs · {c.totalQty} bags) — Copy SOs
              </button>
            ))}
          </div>
        </div>
      )}

      <div className="print-bw bg-white border border-slate-200 rounded-lg overflow-x-auto">
        <table className="w-full border-collapse text-xs">
          <thead>
            <tr className="bg-[#1F4E78] text-white">
              <th className="px-3 py-2.5 text-center font-semibold border-r border-white/15">SR</th>
              <th className="px-3 py-2.5 text-left font-semibold border-r border-white/15 min-w-[115px] whitespace-nowrap">Vehicle No</th>
              <th className="px-3 py-2.5 text-center font-semibold border-r border-white/15 whitespace-nowrap">Route</th>
              <th className="px-3 py-2.5 text-center font-semibold border-r border-white/15 whitespace-nowrap">AG No</th>
              <th className="px-3 py-2.5 text-left font-semibold border-r border-white/15 min-w-[105px] whitespace-nowrap">DR Code</th>
              <th className="px-3 py-2.5 text-left font-semibold border-r border-white/15 min-w-[125px] whitespace-nowrap">Sales Order</th>
              <th className="px-2.5 py-2.5 text-center font-semibold border-r border-white/15 whitespace-nowrap">SLoc</th>
              <th className="px-3 py-2.5 text-left font-semibold border-r border-white/15 min-w-[120px] whitespace-nowrap">Material Code</th>
              <th className="px-3 py-2.5 text-left font-semibold border-r border-white/15 min-w-[205px]">Product Description</th>
              <th className="px-3 py-2.5 text-right font-semibold border-r border-white/15 whitespace-nowrap">Dispatch Qty</th>
              <th className="px-3 py-2.5 text-left font-semibold border-r border-white/15 min-w-[125px] whitespace-nowrap">Channel / POS</th>
              <th className="no-print px-2.5 py-2.5 text-center font-semibold">Copy</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-200">
            {filtered.map((line, idx) => {
              const isStepped = stepperActive && idx === cursorIdx;
              const sloc = getLineSloc(line.materialCode);
              return (
              <tr
                key={`${line.sr}_${line.salesOrder}_${line.materialCode}_${idx}`}
                onClick={() => {
                  if (stepperActive) setCursorIdx(idx);
                }}
                className={isStepped ? 'bg-amber-100/80 ring-1 ring-inset ring-amber-400' : 'hover:bg-slate-50'}
              >
                <td className="px-3 py-2 text-center font-mono-num text-slate-500">{line.sr}</td>
                <td className="px-3 py-2 font-mono-num font-medium text-slate-900 whitespace-nowrap">
                  <CopyableValue value={line.vehicleNo} label="Vehicle No" nowrap />
                </td>
                <td className="px-3 py-2 text-center font-mono-num text-slate-700">{line.route || '—'}</td>
                <td className="px-3 py-2 text-center font-mono-num font-semibold text-slate-800">
                  <CopyableValue value={line.agNo} label="AG No" nowrap />
                </td>
                <td className="px-3 py-2 font-mono-num text-slate-700 whitespace-nowrap">
                  <CopyableValue value={line.drCode} label="DR Code" nowrap />
                </td>
                <td className="px-3 py-2 font-mono-num font-semibold text-slate-900 whitespace-nowrap">
                  <CopyableValue value={line.salesOrder} label="Sales Order" iconAlwaysVisible nowrap />
                </td>
                <td className="px-2.5 py-2 text-center font-mono-num text-[11px] font-semibold text-teal-800 whitespace-nowrap">
                  {sloc}
                </td>
                <td className="px-3 py-2 font-mono-num text-slate-700 whitespace-nowrap">
                  <CopyableValue value={line.materialCode} label="Material Code" iconAlwaysVisible nowrap />
                </td>
                <td className="px-3 py-2 text-slate-800 whitespace-normal leading-snug">{line.productDescription}</td>
                <td className="px-3 py-2 text-right font-mono-num font-semibold text-slate-900">
                  <CopyableValue value={line.dispatchQty} label="Dispatch Qty" nowrap />
                </td>
                <td className="px-3 py-2 text-slate-700 whitespace-nowrap text-[11px] font-medium">
                  {formatDispatchChannelLabel(line.channel, line.posCode)}
                </td>
                <td className="no-print px-2 py-1.5 text-center">
                  <button
                    type="button"
                    onClick={() =>
                      void copyTextToClipboard(
                        `${line.salesOrder}\t${line.materialCode}\t${line.dispatchQty}`,
                        'SAP Line (SO + Mat + Qty)'
                      )
                    }
                    title={`Copy line: ${line.salesOrder} / ${line.materialCode} / ${line.dispatchQty}`}
                    className="inline-flex items-center justify-center p-1 rounded text-slate-500 hover:text-blue-700 hover:bg-blue-50 transition-colors"
                  >
                    <Copy className="w-3.5 h-3.5" />
                  </button>
                </td>
              </tr>
              );
            })}
            <tr className="bg-slate-50 font-bold border-t-2 border-slate-300">
              <td colSpan={9} className="px-3 py-2.5 text-right text-slate-800">
                TOTAL QTY
              </td>
              <td className="px-3 py-2.5 text-right font-mono-num text-slate-900">{totalQty}</td>
              <td className="px-3 py-2.5" />
              <td className="no-print" />
            </tr>
          </tbody>
        </table>
      </div>
    </div>
  );
};

/* =========================================================
   DEMAND ARCHIVE (Demand_Archive)
   ========================================================= */
interface DemandArchiveViewProps {
  archive: ArchiveRecord[];
  onLoadDemand: (demandId: string) => void;
  onMarkObdForId: (demandId: string) => void;
  onBulkMarkObd?: (demandIds: string[], obdNo: string) => void;
  onOpenBulkObdModal?: () => void;
  onOpenSapBillingReconciler?: () => void;
  onOpenBatchChallan?: () => void;
  onDeleteDemandId: (demandId: string) => void;
  onOpenBackupModal: () => void;
  onGoToQuickInput: () => void;
}

export const DemandArchiveView: React.FC<DemandArchiveViewProps> = ({
  archive,
  onLoadDemand,
  onMarkObdForId,
  onBulkMarkObd,
  onOpenBulkObdModal,
  onOpenSapBillingReconciler,
  onOpenBatchChallan,
  onDeleteDemandId,
  onOpenBackupModal,
  onGoToQuickInput,
}) => {
  const [search, setSearch] = useState('');
  const deferredSearch = useDeferredValue(search);
  const [viewMode, setViewMode] = useState<'demands' | 'lines'>('demands');
  const [selectedDemandIds, setSelectedDemandIds] = useState<Set<string>>(() => new Set());
  const [bulkObdNo, setBulkObdNo] = useState('');
  const [linesPage, setLinesPage] = useState(1);
  const [showAllArchiveLines, setShowAllArchiveLines] = useState(false);

  useEffect(() => {
    setLinesPage(1);
  }, [deferredSearch, viewMode]);

  const demandSummaries = useMemo(() => getDistinctDemandSummaries(archive), [archive]);

  const filteredSummaries = useMemo(() => {
    const q = deferredSearch.trim().toLowerCase();
    if (!q) return [...demandSummaries].reverse();
    return [...demandSummaries]
      .reverse()
      .filter(
        (d) =>
          d.demandId.toLowerCase().includes(q) ||
          d.vehicleNo.toLowerCase().includes(q) ||
          d.colorCode.toLowerCase().includes(q) ||
          d.route.toLowerCase().includes(q) ||
          (d.posCode || '').toLowerCase().includes(q) ||
          (d.planChannel || '').toLowerCase().includes(q) ||
          d.status.toLowerCase().includes(q) ||
          d.sapObdNo.toLowerCase().includes(q)
      );
  }, [demandSummaries, deferredSearch]);

  const filteredLines = useMemo(() => {
    const q = deferredSearch.trim().toLowerCase();
    if (!q) return archive;
    return archive.filter(
      (r) =>
        r.demandId.toLowerCase().includes(q) ||
        r.vehicleNo.toLowerCase().includes(q) ||
        r.colorCode.toLowerCase().includes(q) ||
        r.drCode.toLowerCase().includes(q) ||
        r.agNo.toLowerCase().includes(q) ||
        r.salesOrder.toLowerCase().includes(q) ||
        r.partyName.toLowerCase().includes(q) ||
        r.materialCode.toLowerCase().includes(q) ||
        (r.posCode || '').toLowerCase().includes(q) ||
        (r.channel || '').toLowerCase().includes(q) ||
        r.status.toLowerCase().includes(q) ||
        r.sapObdNo.toLowerCase().includes(q)
    );
  }, [archive, deferredSearch]);

  const ARCHIVE_PAGE_SIZE = 100;
  const totalLinesPages = Math.max(1, Math.ceil(filteredLines.length / ARCHIVE_PAGE_SIZE));
  const safeLinesPage = Math.min(linesPage, totalLinesPages);
  const renderedArchiveLines = useMemo(
    () =>
      showAllArchiveLines || filteredLines.length <= ARCHIVE_PAGE_SIZE
        ? filteredLines
        : filteredLines.slice(
            (safeLinesPage - 1) * ARCHIVE_PAGE_SIZE,
            safeLinesPage * ARCHIVE_PAGE_SIZE
          ),
    [filteredLines, showAllArchiveLines, safeLinesPage]
  );

  const visibleDemandIds = useMemo(
    () => filteredSummaries.map((d) => d.demandId),
    [filteredSummaries]
  );
  const allVisibleSelected =
    visibleDemandIds.length > 0 && visibleDemandIds.every((id) => selectedDemandIds.has(id));

  const toggleSelectDemand = (id: string) => {
    setSelectedDemandIds((prev) => {
      const next = new Set(prev);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      return next;
    });
  };

  const toggleSelectAllVisible = () => {
    setSelectedDemandIds((prev) => {
      const next = new Set(prev);
      if (allVisibleSelected) {
        visibleDemandIds.forEach((id) => next.delete(id));
      } else {
        visibleDemandIds.forEach((id) => next.add(id));
      }
      return next;
    });
  };

  const handleApplyBulkObd = (e: React.FormEvent) => {
    e.preventDefault();
    if (!onBulkMarkObd || selectedDemandIds.size === 0) return;
    onBulkMarkObd(Array.from(selectedDemandIds), bulkObdNo.trim());
    setSelectedDemandIds(new Set());
    setBulkObdNo('');
  };

  if (archive.length === 0) {
    return (
      <div className="bg-white border border-slate-200 rounded-lg p-12 text-center">
        <h2 className="text-lg font-semibold text-slate-900">Demand Archive Is Empty</h2>
        <p className="text-sm text-slate-500 mt-1.5 max-w-md mx-auto">
          Generated vehicle demands are automatically recorded here with unique never-repeating
          colour codes and SAP OBD tracking.
        </p>
        <button
          type="button"
          onClick={onGoToQuickInput}
          className="mt-5 px-4 py-2 text-sm font-medium text-white bg-blue-700 hover:bg-blue-800 rounded-md transition-colors"
        >
          Generate First Demand
        </button>
      </div>
    );
  }

  return (
    <div className="space-y-4">
      <div className="no-print bg-white border border-slate-200 rounded-lg px-4 py-3 flex flex-wrap items-center justify-between gap-3">
        <div>
          <h1 className="text-base font-semibold text-slate-900">Demand Archive</h1>
          <p className="text-xs text-slate-500 mt-0.5">
            {demandSummaries.length} saved demands · {archive.length} archived material lines
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <div className="flex items-center gap-1 p-1 bg-slate-100 rounded-md">
            <button
              type="button"
              onClick={() => setViewMode('demands')}
              className={`px-2.5 py-1 text-xs font-medium rounded transition-colors whitespace-nowrap ${
                viewMode === 'demands'
                  ? 'bg-white text-slate-900 shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              By Demand ID ({demandSummaries.length})
            </button>
            <button
              type="button"
              onClick={() => setViewMode('lines')}
              className={`px-2.5 py-1 text-xs font-medium rounded transition-colors whitespace-nowrap ${
                viewMode === 'lines'
                  ? 'bg-white text-slate-900 shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              All Lines ({archive.length})
            </button>
          </div>

          <div className="relative">
            <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
            <input
              type="text"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder="Search CLR, Gaadi, DR, OBD..."
              className="pl-8 pr-3 py-1.5 text-xs border border-slate-300 rounded-md w-52 focus:outline-none focus:ring-2 focus:ring-blue-600"
            />
          </div>

          <QuickCopyButton
            getText={() => uniqueNonEmpty(filteredLines.map((r) => r.salesOrder)).join('\n')}
            label={`Copy SOs (${uniqueNonEmpty(filteredLines.map((r) => r.salesOrder)).length})`}
            copiedLabel="SOs Copied"
            toastLabel="Archived Sales Orders"
            title="Copy all filtered unique Sales Orders (1 per line)"
            disabled={filteredLines.length === 0}
            tone="amber"
          />

          <QuickCopyButton
            getText={() => uniqueNonEmpty(filteredLines.map((r) => r.drCode)).join('\n')}
            label={`Copy DRs (${uniqueNonEmpty(filteredLines.map((r) => r.drCode)).length})`}
            copiedLabel="DRs Copied"
            toastLabel="Archived DR Codes"
            title="Copy all filtered unique DR Codes together (1 per line)"
            disabled={filteredLines.length === 0}
            tone="blue"
          />

          <QuickCopyButton
            getText={() => {
              if (viewMode === 'demands') {
                const hdr = ['Colour Code', 'Demand ID', 'Date Time', 'Vehicle No', 'Route', 'Channel / POS', 'Total Qty', 'Status', 'SAP OBD'].join('\t');
                const body = filteredSummaries
                  .map((d) =>
                    [d.colorCode, d.demandId, formatDisplayDateTime(d.dateTime), d.vehicleNo, d.route || 'ALL', formatDispatchChannelLabel(d.planChannel, d.posCode), d.totalQty, d.status, d.sapObdNo].join('\t')
                  )
                  .join('\n');
                return `${hdr}\n${body}`;
              }
              const hdr = ['Colour', 'Demand ID', 'Date Time', 'Vehicle', 'Route', 'AG', 'DR Code', 'Sales Order', 'Party Name', 'Material', 'Description', 'Qty', 'Channel / POS', 'Status', 'SAP OBD'].join('\t');
              const body = filteredLines
                .map((r) =>
                  [r.colorCode, r.demandId, formatDisplayDateTime(r.dateTime), r.vehicleNo, r.route, r.agNo, r.drCode, r.salesOrder, r.partyName, r.materialCode, r.productDescription, r.qty, formatDispatchChannelLabel(r.channel, r.posCode), r.status, r.sapObdNo].join('\t')
                )
                .join('\n');
              return `${hdr}\n${body}`;
            }}
            label="Copy Table"
            copiedLabel="Copied"
            toastLabel="Archive Table (TSV)"
          />

          {onOpenBulkObdModal && (
            <button
              type="button"
              onClick={onOpenBulkObdModal}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-emerald-800 bg-emerald-50 border border-emerald-300 hover:bg-emerald-100 rounded-md transition-colors whitespace-nowrap"
            >
              <ClipboardCheck className="w-3.5 h-3.5" />
              Paste Bulk OBDs
            </button>
          )}
          {onOpenSapBillingReconciler && (
            <button
              type="button"
              onClick={onOpenSapBillingReconciler}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-blue-800 bg-blue-50 border border-blue-300 hover:bg-blue-100 rounded-md transition-colors whitespace-nowrap"
            >
              <FileSpreadsheet className="w-3.5 h-3.5" />
              Reconcile SAP VL06O
            </button>
          )}

          {onOpenBatchChallan && demandSummaries.length > 0 && (
            <button
              type="button"
              onClick={onOpenBatchChallan}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-blue-800 bg-blue-50 border border-blue-300 hover:bg-blue-100 rounded-md transition-colors whitespace-nowrap"
            >
              <Printer className="w-3.5 h-3.5" />
              Batch A5 Challans
            </button>
          )}

          <button
            type="button"
            onClick={onOpenBackupModal}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md transition-colors whitespace-nowrap"
          >
            <DatabaseBackup className="w-3.5 h-3.5" />
            Backups
          </button>
        </div>
      </div>

      {viewMode === 'demands' && onBulkMarkObd && selectedDemandIds.size > 0 && (
        <form
          onSubmit={handleApplyBulkObd}
          className="no-print bg-emerald-50 border border-emerald-200 rounded-lg px-4 py-2.5 flex flex-wrap items-center justify-between gap-3"
        >
          <div className="text-xs font-medium text-emerald-950">
            <strong className="font-mono-num">{selectedDemandIds.size}</strong> demand(s) selected
            for batch SAP OBD punch
          </div>
          <div className="flex flex-wrap items-center gap-2">
            <input
              type="text"
              value={bulkObdNo}
              onChange={(e) => setBulkObdNo(e.target.value)}
              placeholder="Optional Common SAP OBD / Batch Ref"
              className="px-2.5 py-1.5 text-xs font-mono-num border border-emerald-300 rounded-md bg-white w-56 focus:outline-none focus:ring-2 focus:ring-emerald-600"
            />
            <button
              type="submit"
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-emerald-700 hover:bg-emerald-800 rounded-md transition-colors whitespace-nowrap"
            >
              <CheckCircle2 className="w-3.5 h-3.5" />
              Mark Selected SAP Punched
            </button>
            <button
              type="button"
              onClick={() => setSelectedDemandIds(new Set())}
              className="px-2.5 py-1.5 text-xs font-medium text-slate-600 hover:text-slate-900"
            >
              Clear
            </button>
          </div>
        </form>
      )}

      {viewMode === 'demands' ? (
        <div className="print-bw bg-white border border-slate-200 rounded-lg overflow-x-auto">
          <table className="w-full border-collapse text-xs">
            <thead>
              <tr className="bg-[#1F4E78] text-white">
                {onBulkMarkObd && (
                  <th className="no-print px-2.5 py-2.5 text-center border-r border-white/15 w-9">
                    <input
                      type="checkbox"
                      aria-label="Select all visible demands"
                      checked={allVisibleSelected}
                      onChange={toggleSelectAllVisible}
                      className="w-3.5 h-3.5 rounded border-white/50 accent-emerald-500 cursor-pointer"
                    />
                  </th>
                )}
                <th className="px-3 py-2.5 text-left font-semibold border-r border-white/15 whitespace-nowrap">Colour Code</th>
                <th className="px-3 py-2.5 text-left font-semibold border-r border-white/15 min-w-[165px] whitespace-nowrap">Demand ID</th>
                <th className="px-3 py-2.5 text-left font-semibold border-r border-white/15 whitespace-nowrap">Date Time</th>
                <th className="px-3 py-2.5 text-left font-semibold border-r border-white/15 min-w-[115px] whitespace-nowrap">Vehicle No</th>
                <th className="px-3 py-2.5 text-center font-semibold border-r border-white/15 whitespace-nowrap">Route</th>
                <th className="px-3 py-2.5 text-left font-semibold border-r border-white/15 min-w-[130px] whitespace-nowrap">Channel / POS</th>
                <th className="px-3 py-2.5 text-right font-semibold border-r border-white/15 whitespace-nowrap">Total Qty</th>
                <th className="px-3 py-2.5 text-left font-semibold border-r border-white/15 whitespace-nowrap">Status</th>
                <th className="px-3 py-2.5 text-left font-semibold border-r border-white/15 min-w-[120px] whitespace-nowrap">SAP OBD / Billing No</th>
                <th className="no-print px-3 py-2.5 text-right font-semibold">Actions</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-200">
              {filteredSummaries.map((d) => {
                const theme = getDemandColorTheme(d.colorCode);
                const isSelected = selectedDemandIds.has(d.demandId);
                return (
                  <tr
                    key={d.demandId}
                    className={isSelected ? 'bg-emerald-50/60' : 'hover:bg-slate-50'}
                  >
                    {onBulkMarkObd && (
                      <td className="no-print px-2.5 py-2 text-center">
                        <input
                          type="checkbox"
                          aria-label={`Select demand ${d.demandId}`}
                          checked={isSelected}
                          onChange={() => toggleSelectDemand(d.demandId)}
                          className="w-3.5 h-3.5 rounded border-slate-300 accent-emerald-600 cursor-pointer"
                        />
                      </td>
                    )}
                    <td className="px-3 py-2 font-mono-num font-semibold whitespace-nowrap">
                      <span className="inline-flex items-center gap-2">
                        <span
                          className="w-3 h-3 rounded-xs border border-black/20 shrink-0"
                          style={{ backgroundColor: theme.rowFill }}
                        />
                        {d.colorCode}
                      </span>
                    </td>
                    <td className="px-3 py-2 font-mono-num font-medium text-slate-900 whitespace-nowrap">
                      <CopyableValue value={d.demandId} label="Demand ID" nowrap />
                    </td>
                    <td className="px-3 py-2 font-mono-num text-slate-600 whitespace-nowrap">
                      {formatDisplayDateTime(d.dateTime)}
                    </td>
                    <td className="px-3 py-2 font-mono-num font-semibold text-slate-900 whitespace-nowrap">
                      <CopyableValue value={d.vehicleNo} label="Vehicle No" nowrap />
                    </td>
                    <td className="px-3 py-2 text-center font-mono-num text-slate-700">
                      {d.route || 'ALL'}
                    </td>
                    <td className="px-3 py-2 text-slate-700 whitespace-nowrap text-[11px] font-medium">
                      {formatDispatchChannelLabel(d.planChannel, d.posCode)}
                    </td>
                    <td className="px-3 py-2 text-right font-mono-num font-bold text-slate-900">
                      {d.totalQty}
                    </td>
                    <td className="px-3 py-2 whitespace-nowrap">
                      <span
                        className={`font-medium ${
                          d.status.startsWith('SAP Punched')
                            ? 'text-emerald-700'
                            : d.status === 'DEDUCTED'
                            ? 'text-slate-500'
                            : d.status === 'SAP Punch Ready'
                            ? 'text-blue-700'
                            : 'text-amber-700'
                        }`}
                      >
                        {d.status}
                      </span>
                    </td>
                    <td className="px-3 py-2 font-mono-num text-slate-700 whitespace-nowrap">
                      <CopyableValue value={d.sapObdNo} label="SAP OBD" nowrap />
                    </td>
                    <td className="no-print px-3 py-2 text-right whitespace-nowrap">
                      <div className="inline-flex items-center gap-1.5">
                        <button
                          type="button"
                          onClick={() => onLoadDemand(d.demandId)}
                          className="inline-flex items-center gap-1 px-2 py-1 text-xs font-medium text-blue-700 hover:bg-blue-50 rounded transition-colors"
                          title="Open in editable Demand View"
                        >
                          <Eye className="w-3.5 h-3.5" />
                          Edit
                        </button>
                        <button
                          type="button"
                          onClick={() => onMarkObdForId(d.demandId)}
                          className="inline-flex items-center gap-1 px-2 py-1 text-xs font-medium text-emerald-700 hover:bg-emerald-50 rounded transition-colors"
                          title="Mark SAP OBD / Billing No"
                        >
                          <CheckCircle2 className="w-3.5 h-3.5" />
                          OBD
                        </button>
                        <button
                          type="button"
                          onClick={() => onDeleteDemandId(d.demandId)}
                          className="inline-flex items-center gap-1 px-2 py-1 text-xs font-medium text-red-700 hover:bg-red-50 rounded transition-colors"
                          title="Delete demand and sync sheets"
                        >
                          <Trash2 className="w-3.5 h-3.5" />
                        </button>
                      </div>
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      ) : (
        <div className="space-y-3">
        <div className="print-bw bg-white border border-slate-200 rounded-lg overflow-x-auto">
          <table className="w-full border-collapse text-xs">
            <thead>
              <tr className="bg-[#1F4E78] text-white">
                <th className="px-2.5 py-2.5 text-left font-semibold border-r border-white/15 whitespace-nowrap">Colour</th>
                <th className="px-2.5 py-2.5 text-left font-semibold border-r border-white/15 min-w-[160px] whitespace-nowrap">Demand ID</th>
                <th className="px-2.5 py-2.5 text-left font-semibold border-r border-white/15 whitespace-nowrap">Date Time</th>
                <th className="px-2.5 py-2.5 text-left font-semibold border-r border-white/15 min-w-[110px] whitespace-nowrap">Vehicle</th>
                <th className="px-2.5 py-2.5 text-center font-semibold border-r border-white/15 whitespace-nowrap">Route</th>
                <th className="px-2.5 py-2.5 text-center font-semibold border-r border-white/15 whitespace-nowrap">AG</th>
                <th className="px-2.5 py-2.5 text-left font-semibold border-r border-white/15 min-w-[105px] whitespace-nowrap">DR Code</th>
                <th className="px-2.5 py-2.5 text-left font-semibold border-r border-white/15 min-w-[125px] whitespace-nowrap">Sales Order</th>
                <th className="px-2.5 py-2.5 text-left font-semibold border-r border-white/15 min-w-[215px]">Party Name</th>
                <th className="px-2.5 py-2.5 text-left font-semibold border-r border-white/15 min-w-[115px] whitespace-nowrap">Material</th>
                <th className="px-2.5 py-2.5 text-left font-semibold border-r border-white/15 min-w-[195px]">Description</th>
                <th className="px-2.5 py-2.5 text-right font-semibold border-r border-white/15 whitespace-nowrap">Qty</th>
                <th className="px-2.5 py-2.5 text-left font-semibold border-r border-white/15 min-w-[125px] whitespace-nowrap">Channel / POS</th>
                <th className="px-2.5 py-2.5 text-left font-semibold border-r border-white/15 whitespace-nowrap">Status</th>
                <th className="px-2.5 py-2.5 text-left font-semibold min-w-[105px] whitespace-nowrap">SAP OBD</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-200">
              {renderedArchiveLines.map((rec) => {
                const theme = getDemandColorTheme(rec.colorCode);
                return (
                  <tr key={rec.id} className="hover:bg-slate-50">
                    <td className="px-2.5 py-1.5 font-mono-num whitespace-nowrap">
                      <span className="inline-flex items-center gap-1.5">
                        <span
                          className="w-2.5 h-2.5 rounded-xs border border-black/20 shrink-0"
                          style={{ backgroundColor: theme.rowFill }}
                        />
                        {rec.colorCode}
                      </span>
                    </td>
                    <td className="px-2.5 py-1.5 font-mono-num text-slate-700 whitespace-nowrap">
                      <CopyableValue value={rec.demandId} label="Demand ID" nowrap />
                    </td>
                    <td className="px-2.5 py-1.5 font-mono-num text-slate-500 whitespace-nowrap">
                      {formatDisplayDateTime(rec.dateTime)}
                    </td>
                    <td className="px-2.5 py-1.5 font-mono-num font-medium text-slate-900 whitespace-nowrap">
                      <CopyableValue value={rec.vehicleNo} label="Vehicle No" nowrap />
                    </td>
                    <td className="px-2.5 py-1.5 text-center font-mono-num">{rec.route || '—'}</td>
                    <td className="px-2.5 py-1.5 text-center font-mono-num font-semibold">
                      <CopyableValue value={rec.agNo} label="AG No" nowrap />
                    </td>
                    <td className="px-2.5 py-1.5 font-mono-num whitespace-nowrap">
                      <CopyableValue value={rec.drCode} label="DR Code" nowrap />
                    </td>
                    <td className="px-2.5 py-1.5 font-mono-num whitespace-nowrap">
                      <CopyableValue value={rec.salesOrder} label="Sales Order" iconAlwaysVisible nowrap className="font-semibold" />
                    </td>
                    <td className="px-2.5 py-1.5 text-slate-800">
                      <CopyableValue value={rec.partyName} label="Party Name" />
                    </td>
                    <td className="px-2.5 py-1.5 font-mono-num text-slate-600 whitespace-nowrap">
                      <CopyableValue value={rec.materialCode} label="Material Code" nowrap />
                    </td>
                    <td className="px-2.5 py-1.5 text-slate-800 whitespace-normal leading-snug">{rec.productDescription}</td>
                    <td className="px-2.5 py-1.5 text-right font-mono-num font-semibold">{rec.qty}</td>
                    <td className="px-2.5 py-1.5 whitespace-nowrap text-[11px] text-slate-700 font-medium">
                      <div className="inline-flex items-center gap-1">
                        <span>{formatDispatchChannelLabel(rec.channel, rec.posCode)}</span>
                        {rec.isManual && (
                          <span className="px-1 py-0.5 text-[10px] font-bold rounded bg-indigo-100 text-indigo-800">
                            Manual
                          </span>
                        )}
                      </div>
                    </td>
                    <td className="px-2.5 py-1.5 whitespace-nowrap text-slate-700">{rec.status}</td>
                    <td className="px-2.5 py-1.5 font-mono-num text-slate-700 whitespace-nowrap">
                      <CopyableValue value={rec.sapObdNo} label="SAP OBD" nowrap />
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
        {filteredLines.length > ARCHIVE_PAGE_SIZE && (
          <div className="no-print bg-white border border-slate-200 rounded-lg px-4 py-2 flex flex-wrap items-center justify-between gap-2 text-xs text-slate-600">
            <span>
              Showing{' '}
              <strong className="font-mono-num text-slate-900">
                {showAllArchiveLines
                  ? `1-${filteredLines.length}`
                  : `${(safeLinesPage - 1) * ARCHIVE_PAGE_SIZE + 1}-${Math.min(
                      safeLinesPage * ARCHIVE_PAGE_SIZE,
                      filteredLines.length
                    )}`}
              </strong>{' '}
              of <strong className="font-mono-num text-slate-900">{filteredLines.length}</strong> lines
            </span>
            <div className="flex items-center gap-1.5">
              {!showAllArchiveLines && (
                <>
                  <button
                    type="button"
                    disabled={safeLinesPage <= 1}
                    onClick={() => setLinesPage((p) => Math.max(1, p - 1))}
                    className="px-2.5 py-1 border border-slate-300 rounded bg-white hover:bg-slate-50 disabled:opacity-40"
                  >
                    Prev
                  </button>
                  <span className="px-2 font-mono-num">
                    Page {safeLinesPage} / {totalLinesPages}
                  </span>
                  <button
                    type="button"
                    disabled={safeLinesPage >= totalLinesPages}
                    onClick={() => setLinesPage((p) => Math.min(totalLinesPages, p + 1))}
                    className="px-2.5 py-1 border border-slate-300 rounded bg-white hover:bg-slate-50 disabled:opacity-40"
                  >
                    Next
                  </button>
                </>
              )}
              <button
                type="button"
                onClick={() => setShowAllArchiveLines((prev) => !prev)}
                className="px-2.5 py-1 border border-slate-300 rounded bg-slate-50 hover:bg-slate-100 font-medium text-slate-700"
              >
                {showAllArchiveLines ? 'Paginate (100/page)' : `Show All (${filteredLines.length})`}
              </button>
            </div>
          </div>
        )}
        </div>
      )}
    </div>
  );
};

/* =========================================================
   8. DAILY VEHICLE SUMMARY (Daily_Vehicle_Summary)
   ========================================================= */
interface DailySummaryViewProps {
  rows: VehicleSummaryRow[];
  onClearQuickInputAndGo: () => void;
  onExportWorkbook: () => void;
}

export const DailySummaryView: React.FC<DailySummaryViewProps> = ({
  rows,
  onClearQuickInputAndGo,
  onExportWorkbook,
}) => {
  const grandTotal = useMemo(() => rows.reduce((acc, r) => acc + r.totalQty, 0), [rows]);
  const grandMt = useMemo(() => rows.reduce((acc, r) => acc + (r.totalMt || 0), 0), [rows]);

  if (rows.length === 0) {
    return (
      <div className="bg-white border border-slate-200 rounded-lg p-12 text-center">
        <h2 className="text-lg font-semibold text-slate-900">No Vehicle Dispatches Recorded</h2>
        <p className="text-sm text-slate-500 mt-1.5">
          Generate at least one demand to populate the Daily Vehicle Summary.
        </p>
      </div>
    );
  }

  return (
    <div className="space-y-4">
      <div className="no-print bg-white border border-slate-200 rounded-lg px-4 py-3 flex flex-wrap items-center justify-between gap-3">
        <div>
          <h1 className="text-base font-semibold text-slate-900">Daily Vehicle Summary</h1>
          <p className="text-xs text-slate-500 mt-0.5">
            {rows.length} vehicles · Grand Total {grandTotal.toLocaleString()} units ·{' '}
            {grandMt.toFixed(2)} MT
          </p>
        </div>
        <div className="flex flex-wrap items-center gap-2">
          <button
            type="button"
            onClick={onClearQuickInputAndGo}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-white bg-blue-700 hover:bg-blue-800 rounded-md transition-colors whitespace-nowrap"
          >
            <RotateCcw className="w-3.5 h-3.5" />
            Clear Quick Input for Next Gaadi
          </button>
          <QuickCopyButton
            getText={() => {
              const hdr = ['SR', 'Vehicle No', 'Colour Codes', 'Demands Count', 'Routes', 'Total Qty', 'Est. Weight (MT)', 'Status', 'SAP OBD'].join('\t');
              const body = rows
                .map((r) =>
                  [r.sr, r.vehicleNo, r.colorCodes.join(', '), r.demandsCount, r.routes.join(', '), r.totalQty, (r.totalMt || 0).toFixed(2), r.status, r.sapObdNo].join('\t')
                )
                .join('\n');
              return `${hdr}\n${body}`;
            }}
            label="Copy Table"
            copiedLabel="Copied"
            toastLabel="Daily Vehicle Summary (TSV)"
          />
          <button
            type="button"
            onClick={() => window.print()}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md transition-colors whitespace-nowrap"
          >
            <Printer className="w-3.5 h-3.5" />
            Print B&amp;W
          </button>
          <button
            type="button"
            onClick={onExportWorkbook}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md transition-colors whitespace-nowrap"
          >
            <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-700" />
            Export .xlsx
          </button>
        </div>
      </div>

      <div className="print-bw bg-white border border-slate-200 rounded-lg overflow-x-auto">
        <table className="w-full border-collapse text-xs">
          <thead>
            <tr className="bg-[#1F4E78] text-white">
              <th className="px-3 py-2.5 text-center font-semibold border-r border-white/15">SR</th>
              <th className="px-3 py-2.5 text-left font-semibold border-r border-white/15">Vehicle No</th>
              <th className="px-3 py-2.5 text-left font-semibold border-r border-white/15">Colour Codes</th>
              <th className="px-3 py-2.5 text-right font-semibold border-r border-white/15">Demands Count</th>
              <th className="px-3 py-2.5 text-left font-semibold border-r border-white/15">Routes</th>
              <th className="px-3 py-2.5 text-right font-semibold border-r border-white/15">Total Qty</th>
              <th className="px-3 py-2.5 text-right font-semibold border-r border-white/15">Est. Weight (MT)</th>
              <th className="px-3 py-2.5 text-left font-semibold border-r border-white/15">Status</th>
              <th className="px-3 py-2.5 text-left font-semibold">SAP OBD / Billing No</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-200">
            {rows.map((r) => (
              <tr key={r.vehicleNo} className="hover:bg-slate-50">
                <td className="px-3 py-2 text-center font-mono-num text-slate-500">{r.sr}</td>
                <td className="px-3 py-2 font-mono-num font-semibold text-slate-900 whitespace-nowrap">
                  <CopyableValue value={r.vehicleNo} label="Vehicle No" />
                </td>
                <td className="px-3 py-2 font-mono-num text-slate-700">{r.colorCodes.join(', ')}</td>
                <td className="px-3 py-2 text-right font-mono-num text-slate-800">{r.demandsCount}</td>
                <td className="px-3 py-2 font-mono-num text-slate-700">{r.routes.join(', ')}</td>
                <td className="px-3 py-2 text-right font-mono-num font-bold text-slate-900">
                  {r.totalQty}
                </td>
                <td className="px-3 py-2 text-right font-mono-num font-semibold text-slate-800">
                  {(r.totalMt || 0).toFixed(2)} MT
                </td>
                <td className="px-3 py-2 text-slate-700">{r.status}</td>
                <td className="px-3 py-2 font-mono-num text-slate-700 whitespace-nowrap">
                  <CopyableValue value={r.sapObdNo} label="SAP OBD" />
                </td>
              </tr>
            ))}
            <tr className="bg-slate-50 font-bold border-t-2 border-slate-300">
              <td colSpan={5} className="px-3 py-2.5 text-right text-slate-800">
                GRAND TOTAL
              </td>
              <td className="px-3 py-2.5 text-right font-mono-num text-slate-900">{grandTotal}</td>
              <td className="px-3 py-2.5 text-right font-mono-num text-slate-900">
                {grandMt.toFixed(2)} MT
              </td>
              <td colSpan={2} />
            </tr>
          </tbody>
        </table>
      </div>
    </div>
  );
};

/* =========================================================
   PRODUCT-WISE GODOWN TALLY SHEET (Product_Tally)
   ========================================================= */
interface ProductTallyViewProps {
  rows: ProductTallyRow[];
  defaultBagWeightKg: number;
  onChangeDefaultBagWeightKg: (kg: number) => void;
  onExportTallyExcel: () => void;
  onExportWorkbook: () => void;
  onGoToQuickInput: () => void;
}

export const ProductTallyView: React.FC<ProductTallyViewProps> = ({
  rows,
  defaultBagWeightKg,
  onChangeDefaultBagWeightKg,
  onExportTallyExcel,
  onExportWorkbook,
  onGoToQuickInput,
}) => {
  const [search, setSearch] = useState('');
  const deferredSearch = useDeferredValue(search);
  const [copiedTally, setCopiedTally] = useState(false);

  const filtered = useMemo(() => {
    const q = deferredSearch.trim().toLowerCase();
    if (!q) return rows;
    return rows.filter(
      (r) =>
        r.materialCode.toLowerCase().includes(q) ||
        r.productDescription.toLowerCase().includes(q) ||
        r.vehicleBreakdown.some((v) => v.vehicleNo.toLowerCase().includes(q))
    );
  }, [rows, deferredSearch]);

  const grandQty = useMemo(() => filtered.reduce((acc, r) => acc + r.totalQty, 0), [filtered]);
  const grandMt = useMemo(() => filtered.reduce((acc, r) => acc + r.totalMt, 0), [filtered]);

  const handleCopyGodownText = async () => {
    const lines = [
      '*GODOWN MATERIAL-WISE LOADING TALLY*',
      '----------------------------------------',
      ...filtered.map(
        (r) =>
          `${r.sr}. ${r.productDescription} (${r.materialCode}) — *${r.totalQty}* (${r.totalMt.toFixed(
            2
          )} MT)\n   Gaadi: ${r.vehicleBreakdown.map((v) => `${v.vehicleNo}: ${v.qty}`).join(' | ')}`
      ),
      '----------------------------------------',
      `*TOTAL: ${grandQty} Units | ${grandMt.toFixed(2)} MT*`,
    ];
    const ok = await copyTextToClipboard(lines.join('\n'), 'Godown WhatsApp Tally');
    if (ok) {
      setCopiedTally(true);
      setTimeout(() => setCopiedTally(false), 1800);
    }
  };

  if (rows.length === 0) {
    return (
      <div className="bg-white border border-slate-200 rounded-lg p-12 text-center">
        <h2 className="text-lg font-semibold text-slate-900">Product Godown Tally Is Empty</h2>
        <p className="text-sm text-slate-500 mt-1.5 max-w-md mx-auto">
          Generate vehicle demands in Quick Input to automatically tally total stock required per
          Material across all trucks for Godown Supervisor loading.
        </p>
        <button
          type="button"
          onClick={onGoToQuickInput}
          className="mt-5 px-4 py-2 text-sm font-medium text-white bg-blue-700 hover:bg-blue-800 rounded-md transition-colors"
        >
          Go to Quick Input
        </button>
      </div>
    );
  }

  return (
    <div className="space-y-4">
      <div className="no-print bg-white border border-slate-200 rounded-lg px-4 py-3 flex flex-wrap items-center justify-between gap-3">
        <div>
          <h1 className="text-base font-semibold text-slate-900">
            Product-Wise Godown Tally (Product_Tally)
          </h1>
          <p className="text-xs text-slate-500 mt-0.5">
            {filtered.length} materials · {grandQty.toLocaleString()} total units ·{' '}
            {grandMt.toFixed(2)} MT across all dispatched vehicles
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <label className="inline-flex items-center gap-1.5 text-xs text-slate-600">
            <span>Default Pack:</span>
            <select
              aria-label="Default bag weight kg"
              value={defaultBagWeightKg}
              onChange={(e) => onChangeDefaultBagWeightKg(Number(e.target.value) || 50)}
              className="px-2 py-1.5 text-xs font-mono-num bg-white border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
            >
              {[10, 20, 25, 40, 45, 50, 100].map((kg) => (
                <option key={kg} value={kg}>
                  {kg} kg
                </option>
              ))}
            </select>
          </label>

          <div className="relative">
            <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
            <input
              type="text"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder="Search Material or Gaadi..."
              className="pl-8 pr-3 py-1.5 text-xs border border-slate-300 rounded-md w-48 focus:outline-none focus:ring-2 focus:ring-blue-600"
            />
          </div>

          <QuickCopyButton
            getText={() => {
              const hdr = ['SR', 'Material Code', 'Product Description', 'Pack Wt (Kg)', 'Total Qty', 'Est. Weight (MT)', 'Gaadis', 'Vehicle-Wise Breakup'].join('\t');
              const body = filtered
                .map((r) =>
                  [r.sr, r.materialCode, r.productDescription, r.unitWeightKg, r.totalQty, r.totalMt.toFixed(2), r.vehicleCount, r.vehicleBreakdown.map((v) => `${v.vehicleNo}: ${v.qty}`).join(', ')].join('\t')
                )
                .join('\n');
              return `${hdr}\n${body}`;
            }}
            label="Copy Table"
            copiedLabel="Copied"
            toastLabel="Product Tally Table (TSV)"
          />

          <button
            type="button"
            onClick={() => void handleCopyGodownText()}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md transition-colors whitespace-nowrap"
          >
            {copiedTally ? (
              <Check className="w-3.5 h-3.5 text-emerald-600" />
            ) : (
              <Copy className="w-3.5 h-3.5" />
            )}
            {copiedTally ? 'Tally Copied' : 'WhatsApp Tally'}
          </button>
          <button
            type="button"
            onClick={() => window.print()}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md transition-colors whitespace-nowrap"
          >
            <Printer className="w-3.5 h-3.5" />
            Print B&amp;W
          </button>
          <button
            type="button"
            onClick={onExportTallyExcel}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-white bg-rose-700 hover:bg-rose-800 rounded-md transition-colors whitespace-nowrap"
          >
            <FileSpreadsheet className="w-3.5 h-3.5" />
            Export Tally .xlsx
          </button>
          <button
            type="button"
            onClick={onExportWorkbook}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md transition-colors whitespace-nowrap"
          >
            <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-700" />
            Full Workbook
          </button>
        </div>
      </div>

      <div className="print-bw bg-white border border-slate-200 rounded-lg overflow-x-auto">
        <table className="w-full border-collapse text-xs">
          <thead>
            <tr className="bg-[#BE185D] text-white">
              <th className="px-3 py-2.5 text-center font-semibold border-r border-white/15 w-10">
                SR
              </th>
              <th className="px-3 py-2.5 text-left font-semibold border-r border-white/15 min-w-[120px] whitespace-nowrap">
                Material Code
              </th>
              <th className="px-3 py-2.5 text-left font-semibold border-r border-white/15 min-w-[215px]">
                Product Description
              </th>
              <th className="px-3 py-2.5 text-right font-semibold border-r border-white/15 whitespace-nowrap">
                Pack Wt (Kg)
              </th>
              <th className="px-3 py-2.5 text-right font-semibold border-r border-white/15 whitespace-nowrap">
                Total Qty
              </th>
              <th className="px-3 py-2.5 text-right font-semibold border-r border-white/15 whitespace-nowrap">
                Est. Weight (MT)
              </th>
              <th className="px-3 py-2.5 text-center font-semibold border-r border-white/15 whitespace-nowrap">
                Gaadis
              </th>
              <th className="px-3 py-2.5 text-left font-semibold min-w-[250px]">Vehicle-Wise Breakup</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-200">
            {filtered.map((row) => (
              <tr key={`${row.materialCode}_${row.productDescription}`} className="hover:bg-slate-50">
                <td className="px-3 py-2 text-center font-mono-num text-slate-500">{row.sr}</td>
                <td className="px-3 py-2 font-mono-num font-medium text-slate-900 whitespace-nowrap">
                  <CopyableValue value={row.materialCode} label="Material Code" iconAlwaysVisible />
                </td>
                <td className="px-3 py-2 font-medium text-slate-900">
                  <CopyableValue value={row.productDescription} label="Product Description" />
                </td>
                <td className="px-3 py-2 text-right font-mono-num text-slate-600 whitespace-nowrap">
                  {row.unitWeightKg} kg{!row.weightDetected ? '*' : ''}
                </td>
                <td className="px-3 py-2 text-right font-mono-num font-bold text-slate-900">
                  {row.totalQty}
                </td>
                <td className="px-3 py-2 text-right font-mono-num font-semibold text-rose-800 whitespace-nowrap">
                  {row.totalMt.toFixed(2)} MT
                </td>
                <td className="px-3 py-2 text-center font-mono-num text-slate-700">
                  {row.vehicleCount}
                </td>
                <td className="px-3 py-2 font-mono-num text-slate-700 leading-relaxed">
                  {row.vehicleBreakdown.map((v) => `${v.vehicleNo}: ${v.qty}`).join(', ')}
                </td>
              </tr>
            ))}
            <tr className="bg-rose-50/70 font-bold border-t-2 border-slate-300">
              <td colSpan={4} className="px-3 py-2.5 text-right text-slate-900">
                GRAND TOTAL
              </td>
              <td className="px-3 py-2.5 text-right font-mono-num text-slate-900">{grandQty}</td>
              <td className="px-3 py-2.5 text-right font-mono-num text-rose-900">
                {grandMt.toFixed(2)} MT
              </td>
              <td colSpan={2} />
            </tr>
          </tbody>
        </table>
      </div>
    </div>
  );
};

/* =========================================================
   10. REMAINING OPEN BALANCE (Remaining_Open_Balance)
   ========================================================= */
interface RemainingBalanceViewProps {
  rows: RemainingBalanceRow[];
  onDeductArchived: () => void;
}

export const RemainingBalanceView: React.FC<RemainingBalanceViewProps> = ({
  rows,
  onDeductArchived,
}) => {
  const [filterAlert, setFilterAlert] = useState<'ALL' | RemainingBalanceRow['alert']>('ALL');
  const [search, setSearch] = useState('');
  const deferredSearch = useDeferredValue(search);
  const [remPage, setRemPage] = useState(1);
  const [showAllRem, setShowAllRem] = useState(false);

  useEffect(() => {
    setRemPage(1);
  }, [filterAlert, deferredSearch]);

  const counts = useMemo(() => {
    let over = 0;
    let full = 0;
    let avail = 0;
    for (const r of rows) {
      if (r.alert === 'OVER PLANNED!') over += 1;
      else if (r.alert === 'FULLY PLANNED') full += 1;
      else avail += 1;
    }
    return { over, full, avail };
  }, [rows]);

  const filtered = useMemo(() => {
    const q = deferredSearch.trim().toLowerCase();
    return rows.filter((r) => {
      if (filterAlert !== 'ALL' && r.alert !== filterAlert) return false;
      if (!q) return true;
      return (
        r.drCode.toLowerCase().includes(q) ||
        r.salesOrder.toLowerCase().includes(q) ||
        r.partyName.toLowerCase().includes(q) ||
        r.materialCode.toLowerCase().includes(q) ||
        r.productDescription.toLowerCase().includes(q) ||
        r.route.toLowerCase().includes(q)
      );
    });
  }, [rows, filterAlert, deferredSearch]);

  const REM_PAGE_SIZE = 100;
  const totalRemPages = Math.max(1, Math.ceil(filtered.length / REM_PAGE_SIZE));
  const safeRemPage = Math.min(remPage, totalRemPages);
  const renderedFiltered = useMemo(
    () =>
      showAllRem || filtered.length <= REM_PAGE_SIZE
        ? filtered
        : filtered.slice((safeRemPage - 1) * REM_PAGE_SIZE, safeRemPage * REM_PAGE_SIZE),
    [filtered, showAllRem, safeRemPage]
  );

  return (
    <div className="space-y-4">
      <div className="no-print bg-white border border-slate-200 rounded-lg px-4 py-3 flex flex-wrap items-center justify-between gap-3">
        <div>
          <h1 className="text-base font-semibold text-slate-900">
            Remaining Open Balance (SAP Open vs Archived Planned)
          </h1>
          <p className="text-xs text-slate-500 mt-0.5">
            {rows.length} order lines · {counts.over} over-planned · {counts.avail} balance
            available · {counts.full} fully planned
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <div className="flex items-center gap-1 p-1 bg-slate-100 rounded-md">
            {(
              [
                ['ALL', `All (${rows.length})`],
                ['OVER PLANNED!', `Over (${counts.over})`],
                ['BALANCE AVAILABLE', `Available (${counts.avail})`],
                ['FULLY PLANNED', `Full (${counts.full})`],
              ] as const
            ).map(([val, lbl]) => (
              <button
                key={val}
                type="button"
                onClick={() => setFilterAlert(val)}
                className={`px-2.5 py-1 text-xs font-medium rounded transition-colors whitespace-nowrap ${
                  filterAlert === val
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                {lbl}
              </button>
            ))}
          </div>

          <div className="relative">
            <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
            <input
              type="text"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder="Search DR, SO, Party..."
              className="pl-8 pr-3 py-1.5 text-xs border border-slate-300 rounded-md w-44 focus:outline-none focus:ring-2 focus:ring-blue-600"
            />
          </div>

          <QuickCopyButton
            getText={() => uniqueNonEmpty(filtered.map((r) => r.salesOrder)).join('\n')}
            label={`Copy SOs (${uniqueNonEmpty(filtered.map((r) => r.salesOrder)).length})`}
            copiedLabel="SOs Copied"
            toastLabel="Remaining Balance Sales Orders"
            disabled={filtered.length === 0}
            tone="amber"
          />

          <QuickCopyButton
            getText={() => {
              const hdr = ['SR', 'Route', 'DR Code', 'Sales Order', 'Party Name', 'Material', 'Product Description', 'SAP Open Qty', 'Archived Planned', 'Remaining', 'Alert'].join('\t');
              const body = filtered
                .map((r) =>
                  [r.sr, r.route, r.drCode, r.salesOrder, r.partyName, r.materialCode, r.productDescription, r.sapOpenQty, r.archivedPlannedQty, r.remainingBalance, r.alert].join('\t')
                )
                .join('\n');
              return `${hdr}\n${body}`;
            }}
            label="Copy Table"
            copiedLabel="Copied"
            toastLabel="Remaining Balance Table (TSV)"
            disabled={filtered.length === 0}
          />

          <button
            type="button"
            onClick={onDeductArchived}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md transition-colors whitespace-nowrap"
          >
            <MinusCircle className="w-3.5 h-3.5" />
            6. Deduct Archived Qty
          </button>
        </div>
      </div>

      <div className="print-bw bg-white border border-slate-200 rounded-lg overflow-x-auto">
        <table className="w-full border-collapse text-xs">
          <thead>
            <tr className="bg-[#1F4E78] text-white">
              <th className="px-2.5 py-2.5 text-center font-semibold border-r border-white/15 whitespace-nowrap">SR</th>
              <th className="px-2.5 py-2.5 text-center font-semibold border-r border-white/15 whitespace-nowrap">Route</th>
              <th className="px-2.5 py-2.5 text-left font-semibold border-r border-white/15 min-w-[105px] whitespace-nowrap">DR Code</th>
              <th className="px-2.5 py-2.5 text-left font-semibold border-r border-white/15 min-w-[125px] whitespace-nowrap">Sales Order</th>
              <th className="px-2.5 py-2.5 text-left font-semibold border-r border-white/15 min-w-[215px]">Party Name</th>
              <th className="px-2.5 py-2.5 text-left font-semibold border-r border-white/15 min-w-[115px] whitespace-nowrap">Material</th>
              <th className="px-2.5 py-2.5 text-left font-semibold border-r border-white/15 min-w-[195px]">Product Description</th>
              <th className="px-2.5 py-2.5 text-right font-semibold border-r border-white/15 whitespace-nowrap">SAP Open Qty</th>
              <th className="px-2.5 py-2.5 text-right font-semibold border-r border-white/15 whitespace-nowrap">Archived Planned</th>
              <th className="px-2.5 py-2.5 text-right font-semibold border-r border-white/15 whitespace-nowrap">Remaining</th>
              <th className="px-2.5 py-2.5 text-left font-semibold min-w-[140px]">Alert</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-200">
            {renderedFiltered.map((row) => {
              const isOver = row.alert === 'OVER PLANNED!';
              return (
                <tr
                  key={`${row.drCode}_${row.salesOrder}_${row.materialCode}_${row.sr}`}
                  className={isOver ? 'bg-red-100/80 text-red-950' : 'hover:bg-slate-50'}
                >
                  <td className="px-2.5 py-2 text-center font-mono-num">{row.sr}</td>
                  <td className="px-2.5 py-2 text-center font-mono-num">{row.route || '—'}</td>
                  <td className="px-2.5 py-2 font-mono-num font-medium whitespace-nowrap">
                    <CopyableValue value={row.drCode} label="DR Code" nowrap />
                  </td>
                  <td className="px-2.5 py-2 font-mono-num whitespace-nowrap">
                    <CopyableValue value={row.salesOrder} label="Sales Order" iconAlwaysVisible nowrap className="font-semibold" />
                  </td>
                  <td className="px-2.5 py-2">
                    <CopyableValue value={row.partyName} label="Party Name" />
                  </td>
                  <td className="px-2.5 py-2 font-mono-num whitespace-nowrap">
                    <CopyableValue value={row.materialCode} label="Material Code" nowrap />
                  </td>
                  <td className="px-2.5 py-2 whitespace-normal leading-snug">{row.productDescription}</td>
                  <td className="px-2.5 py-2 text-right font-mono-num">{row.sapOpenQty}</td>
                  <td className="px-2.5 py-2 text-right font-mono-num">{row.archivedPlannedQty}</td>
                  <td
                    className={`px-2.5 py-2 text-right font-mono-num font-bold ${
                      isOver ? 'text-red-800' : 'text-slate-900'
                    }`}
                  >
                    {row.remainingBalance}
                  </td>
                  <td
                    className={`px-2.5 py-2 font-semibold whitespace-nowrap ${
                      isOver
                        ? 'text-red-800'
                        : row.alert === 'FULLY PLANNED'
                        ? 'text-emerald-700'
                        : 'text-slate-600'
                    }`}
                  >
                    {row.alert}
                  </td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>
      {filtered.length > REM_PAGE_SIZE && (
        <div className="no-print bg-white border border-slate-200 rounded-lg px-4 py-2 flex flex-wrap items-center justify-between gap-2 text-xs text-slate-600">
          <span>
            Showing{' '}
            <strong className="font-mono-num text-slate-900">
              {showAllRem
                ? `1-${filtered.length}`
                : `${(safeRemPage - 1) * REM_PAGE_SIZE + 1}-${Math.min(
                    safeRemPage * REM_PAGE_SIZE,
                    filtered.length
                  )}`}
            </strong>{' '}
            of <strong className="font-mono-num text-slate-900">{filtered.length}</strong> lines
          </span>
          <div className="flex items-center gap-1.5">
            {!showAllRem && (
              <>
                <button
                  type="button"
                  disabled={safeRemPage <= 1}
                  onClick={() => setRemPage((p) => Math.max(1, p - 1))}
                  className="px-2.5 py-1 border border-slate-300 rounded bg-white hover:bg-slate-50 disabled:opacity-40"
                >
                  Prev
                </button>
                <span className="px-2 font-mono-num">
                  Page {safeRemPage} / {totalRemPages}
                </span>
                <button
                  type="button"
                  disabled={safeRemPage >= totalRemPages}
                  onClick={() => setRemPage((p) => Math.min(totalRemPages, p + 1))}
                  className="px-2.5 py-1 border border-slate-300 rounded bg-white hover:bg-slate-50 disabled:opacity-40"
                >
                  Next
                </button>
              </>
            )}
            <button
              type="button"
              onClick={() => setShowAllRem((prev) => !prev)}
              className="px-2.5 py-1 border border-slate-300 rounded bg-slate-50 hover:bg-slate-100 font-medium text-slate-700"
            >
              {showAllRem ? 'Paginate (100/page)' : `Show All (${filtered.length})`}
            </button>
          </div>
        </div>
      )}
    </div>
  );
};

/* =========================================================
   CLEANED DATA / PENDING ORDERS (Cleaned_Data)
   ========================================================= */
interface CleanedDataViewProps {
  rows: CleanedOrderRow[];
  isDemoData: boolean;
  onTriggerImport: () => void;
  onDownloadTemplate: () => void;
  onLoadSampleData: () => void;
  onClearCleanedData: () => void;
  onDeductArchived: () => void;
}

export const CleanedDataView: React.FC<CleanedDataViewProps> = ({
  rows,
  isDemoData,
  onTriggerImport,
  onDownloadTemplate,
  onLoadSampleData,
  onClearCleanedData,
  onDeductArchived,
}) => {
  const [search, setSearch] = useState('');
  const deferredSearch = useDeferredValue(search);
  const [routeSelected, setRouteSelected] = useState('ALL');
  const [cleanPage, setCleanPage] = useState(1);
  const [showAllClean, setShowAllClean] = useState(false);

  useEffect(() => {
    setCleanPage(1);
  }, [routeSelected, deferredSearch]);

  const routes = useMemo(() => {
    const s = new Set<string>();
    rows.forEach((r) => {
      if (r.route.trim()) s.add(r.route.trim());
    });
    return Array.from(s).sort();
  }, [rows]);

  const filtered = useMemo(() => {
    const q = deferredSearch.trim().toLowerCase();
    return rows.filter((r) => {
      if (routeSelected !== 'ALL' && r.route.trim() !== routeSelected) return false;
      if (!q) return true;
      return (
        r.salesOrder.toLowerCase().includes(q) ||
        r.drCode.toLowerCase().includes(q) ||
        r.agency.toLowerCase().includes(q) ||
        r.partyName.toLowerCase().includes(q) ||
        r.productCode.toLowerCase().includes(q) ||
        r.productDescription.toLowerCase().includes(q) ||
        (r.posCode || '').toLowerCase().includes(q) ||
        (r.channel || '').toLowerCase().includes(q)
      );
    });
  }, [rows, deferredSearch, routeSelected]);

  const CLEAN_PAGE_SIZE = 100;
  const totalCleanPages = Math.max(1, Math.ceil(filtered.length / CLEAN_PAGE_SIZE));
  const safeCleanPage = Math.min(cleanPage, totalCleanPages);
  const renderedCleanRows = useMemo(
    () =>
      showAllClean || filtered.length <= CLEAN_PAGE_SIZE
        ? filtered
        : filtered.slice((safeCleanPage - 1) * CLEAN_PAGE_SIZE, safeCleanPage * CLEAN_PAGE_SIZE),
    [filtered, showAllClean, safeCleanPage]
  );

  const totalOpen = useMemo(
    () => filtered.reduce((acc, r) => acc + (Number(r.openQuantity) || 0), 0),
    [filtered]
  );

  return (
    <div className="space-y-4">
      <div className="no-print bg-white border border-slate-200 rounded-lg px-4 py-3 flex flex-wrap items-center justify-between gap-3">
        <div>
          <h1 className="text-base font-semibold text-slate-900">
            Cleaned Data — SAP Pending Orders
          </h1>
          <p className="text-xs text-slate-500 mt-0.5">
            {filtered.length} rows shown · Open Quantity total: {totalOpen.toLocaleString()}
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <select
            aria-label="Filter by route"
            value={routeSelected}
            onChange={(e) => setRouteSelected(e.target.value)}
            className="px-2.5 py-1.5 text-xs border border-slate-300 rounded-md bg-white text-slate-700 focus:outline-none focus:ring-2 focus:ring-blue-600"
          >
            <option value="ALL">All Routes</option>
            {routes.map((rt) => (
              <option key={rt} value={rt}>
                {rt}
              </option>
            ))}
          </select>

          <div className="relative">
            <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
            <input
              type="text"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder="Search AG, DR, SO, Party..."
              className="pl-8 pr-3 py-1.5 text-xs border border-slate-300 rounded-md w-48 focus:outline-none focus:ring-2 focus:ring-blue-600"
            />
          </div>

          <QuickCopyButton
            getText={() => uniqueNonEmpty(filtered.map((r) => r.salesOrder)).join('\n')}
            label={`Copy SOs (${uniqueNonEmpty(filtered.map((r) => r.salesOrder)).length})`}
            copiedLabel="SOs Copied"
            toastLabel="Pending Sales Orders"
            disabled={filtered.length === 0}
            tone="amber"
          />

          <QuickCopyButton
            getText={() => {
              const hdr = ['Sales Order', 'Sold-to Party (DR)', 'Sold to Party Name', 'Route', 'Agency', 'Product', 'Product Description', 'Open Quantity', 'Channel / POS'].join('\t');
              const body = filtered
                .map((r) =>
                  [r.salesOrder, r.drCode, r.partyName, r.route, r.agency, r.productCode, r.productDescription, r.openQuantity, formatDispatchChannelLabel(r.channel, r.posCode)].join('\t')
                )
                .join('\n');
              return `${hdr}\n${body}`;
            }}
            label="Copy Table"
            copiedLabel="Copied"
            toastLabel="Pending Orders Table (TSV)"
            disabled={filtered.length === 0}
          />

          <button
            type="button"
            onClick={onDownloadTemplate}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md transition-colors whitespace-nowrap"
          >
            <Download className="w-3.5 h-3.5" />
            Template
          </button>

          <button
            type="button"
            onClick={onLoadSampleData}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md transition-colors whitespace-nowrap"
          >
            Load Sample
          </button>

          {rows.length > 0 && (
            <button
              type="button"
              onClick={onClearCleanedData}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-red-700 bg-white border border-red-300 hover:bg-red-50 rounded-md transition-colors whitespace-nowrap"
            >
              <Trash2 className="w-3.5 h-3.5" />
              {isDemoData ? 'Remove Demo Data' : 'Clear Pending Data'}
            </button>
          )}

          <button
            type="button"
            onClick={onDeductArchived}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md transition-colors whitespace-nowrap"
          >
            <MinusCircle className="w-3.5 h-3.5" />
            Deduct Archived
          </button>

          <button
            type="button"
            onClick={onTriggerImport}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md transition-colors whitespace-nowrap"
          >
            <Upload className="w-3.5 h-3.5" />
            11. Import File
          </button>
        </div>
      </div>

      {rows.length === 0 ? (
        <div className="bg-white border border-slate-200 rounded-lg p-12 text-center">
          <h2 className="text-base font-semibold text-slate-900">Pending Orders List is Empty</h2>
          <p className="text-xs text-slate-500 mt-1.5 max-w-md mx-auto">
            Import your SAP pending order file (.xlsx / .xls / .csv) to start planning real vehicle
            demands, or load sample data anytime to test.
          </p>
          <div className="mt-5 flex flex-wrap items-center justify-center gap-2">
            <button
              type="button"
              onClick={onTriggerImport}
              className="inline-flex items-center gap-1.5 px-4 py-2 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md transition-colors whitespace-nowrap"
            >
              <Upload className="w-3.5 h-3.5" />
              11. Import Pending File
            </button>
            <button
              type="button"
              onClick={onLoadSampleData}
              className="inline-flex items-center gap-1.5 px-4 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md transition-colors whitespace-nowrap"
            >
              Load Sample Data
            </button>
          </div>
        </div>
      ) : (
        <>
        <div className="print-bw bg-white border border-slate-200 rounded-lg overflow-x-auto">
          <table className="w-full border-collapse text-xs">
            <thead>
              <tr className="bg-[#1F4E78] text-white">
                <th className="px-3 py-2.5 text-center font-semibold border-r border-white/15 whitespace-nowrap">#</th>
                <th className="px-3 py-2.5 text-left font-semibold border-r border-white/15 min-w-[125px] whitespace-nowrap">Sales Order</th>
                <th className="px-3 py-2.5 text-left font-semibold border-r border-white/15 min-w-[110px] whitespace-nowrap">Sold-to Party (DR)</th>
                <th className="px-3 py-2.5 text-left font-semibold border-r border-white/15 min-w-[215px]">Sold to Party Name</th>
                <th className="px-3 py-2.5 text-center font-semibold border-r border-white/15 whitespace-nowrap">Route</th>
                <th className="px-3 py-2.5 text-center font-semibold border-r border-white/15 whitespace-nowrap">Agency</th>
                <th className="px-3 py-2.5 text-left font-semibold border-r border-white/15 min-w-[115px] whitespace-nowrap">Product</th>
                <th className="px-3 py-2.5 text-left font-semibold border-r border-white/15 min-w-[195px]">Product Description</th>
                <th className="px-3 py-2.5 text-right font-semibold border-r border-white/15 whitespace-nowrap">Open Quantity</th>
                <th className="px-3 py-2.5 text-left font-semibold min-w-[125px] whitespace-nowrap">Channel / POS</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-200">
              {renderedCleanRows.map((row, idx) => {
                const rowNumber = showAllClean
                  ? idx + 1
                  : (safeCleanPage - 1) * CLEAN_PAGE_SIZE + idx + 1;
                return (
                <tr
                  key={row.id}
                  className={row.openQuantity <= 0 ? 'bg-slate-50 text-slate-400' : 'hover:bg-slate-50'}
                >
                  <td className="px-3 py-2 text-center font-mono-num text-slate-400">{rowNumber}</td>
                  <td className="px-3 py-2 font-mono-num font-medium whitespace-nowrap">
                    <CopyableValue value={row.salesOrder} label="Sales Order" iconAlwaysVisible nowrap className="font-semibold" />
                  </td>
                  <td className="px-3 py-2 font-mono-num whitespace-nowrap">
                    <CopyableValue value={row.drCode} label="DR Code" nowrap />
                  </td>
                  <td className="px-3 py-2 font-medium text-slate-800">
                    <CopyableValue value={row.partyName} label="Party Name" />
                  </td>
                  <td className="px-3 py-2 text-center font-mono-num">{row.route || '—'}</td>
                  <td className="px-3 py-2 text-center font-mono-num font-semibold">
                    <CopyableValue value={row.agency} label="Agency" nowrap />
                  </td>
                  <td className="px-3 py-2 font-mono-num whitespace-nowrap">
                    <CopyableValue value={row.productCode} label="Material Code" nowrap />
                  </td>
                  <td className="px-3 py-2 whitespace-normal leading-snug">{row.productDescription}</td>
                  <td className="px-3 py-2 text-right font-mono-num font-bold text-slate-900">
                    {row.openQuantity}
                  </td>
                  <td className="px-3 py-2 whitespace-nowrap text-[11px] text-slate-700">
                    {row.channel || row.posCode
                      ? formatDispatchChannelLabel(row.channel, row.posCode)
                      : '—'}
                  </td>
                </tr>
                );
              })}
            </tbody>
          </table>
        </div>
        {filtered.length > CLEAN_PAGE_SIZE && (
          <div className="no-print bg-white border border-slate-200 rounded-lg px-4 py-2 flex flex-wrap items-center justify-between gap-2 text-xs text-slate-600">
            <span>
              Showing{' '}
              <strong className="font-mono-num text-slate-900">
                {showAllClean
                  ? `1-${filtered.length}`
                  : `${(safeCleanPage - 1) * CLEAN_PAGE_SIZE + 1}-${Math.min(
                      safeCleanPage * CLEAN_PAGE_SIZE,
                      filtered.length
                    )}`}
              </strong>{' '}
              of <strong className="font-mono-num text-slate-900">{filtered.length}</strong> pending lines
            </span>
            <div className="flex items-center gap-1.5">
              {!showAllClean && (
                <>
                  <button
                    type="button"
                    disabled={safeCleanPage <= 1}
                    onClick={() => setCleanPage((p) => Math.max(1, p - 1))}
                    className="px-2.5 py-1 border border-slate-300 rounded bg-white hover:bg-slate-50 disabled:opacity-40"
                  >
                    Prev
                  </button>
                  <span className="px-2 font-mono-num">
                    Page {safeCleanPage} / {totalCleanPages}
                  </span>
                  <button
                    type="button"
                    disabled={safeCleanPage >= totalCleanPages}
                    onClick={() => setCleanPage((p) => Math.min(totalCleanPages, p + 1))}
                    className="px-2.5 py-1 border border-slate-300 rounded bg-white hover:bg-slate-50 disabled:opacity-40"
                  >
                    Next
                  </button>
                </>
              )}
              <button
                type="button"
                onClick={() => setShowAllClean((prev) => !prev)}
                className="px-2.5 py-1 border border-slate-300 rounded bg-slate-50 hover:bg-slate-100 font-medium text-slate-700"
              >
                {showAllClean ? 'Paginate (100/page)' : `Show All (${filtered.length})`}
              </button>
            </div>
          </div>
        )}
        </>
      )}
    </div>
  );
};
