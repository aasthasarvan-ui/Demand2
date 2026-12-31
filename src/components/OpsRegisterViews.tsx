import React, { useDeferredValue, useEffect, useMemo, useState } from 'react';
import {
  AlertTriangle,
  BarChart3,
  CheckCircle2,
  ClipboardList,
  Clock,
  ExternalLink,
  FileSpreadsheet,
  MessageSquareText,
  Printer,
  Search,
  Table2,
  Truck,
} from 'lucide-react';
import {
  AgeingBucketId,
  ArchiveRecord,
  CleanedOrderRow,
  DemandLogisticsMeta,
  DispatchRegisterDetailRow,
  DispatchRegisterResult,
  DispatchRegisterSummaryRow,
  PartialMaterialRow,
  PartialMaterialSummary,
  RegisterLineStatus,
} from '../types/demand';
import { copyTextToClipboard, uniqueNonEmpty } from '../utils/clipboard';
import { getDemandColorTheme } from '../utils/colorEngine';
import {
  buildDailyDispatchRegister,
  buildPartialReducedMaterialRows,
  formatDisplayDateTime,
  getDemandMetaEntry,
  parseUnitWeightKg,
} from '../utils/demandEngine';
import {
  buildBatchBackorderSummaryText,
  buildDealerPartialAlertText,
  buildWhatsAppShareUrl,
  computeRouteStarvationList,
} from '../utils/opsEngine';
import { CopyableValue, QuickCopyButton } from './CopyableValue';

/* =========================================================
   PARTIAL / REDUCED MATERIAL DETAILS SHEET
   ========================================================= */
interface PartialMaterialsViewProps {
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  onLoadDemand: (demandId: string) => void;
  onUpdateShortageReason?: (recordId: string, nextReason: string) => void;
  onExportPartialExcel: (
    rows: PartialMaterialRow[],
    summaries: PartialMaterialSummary[]
  ) => void;
  onExportWorkbook: () => void;
}

const SHORTAGE_REASON_PRESETS = [
  'FG Stock Short',
  'Credit / Billing Hold',
  'Truck Capacity Full',
  'Party Cancelled',
  'Mill Batch Pending',
  'Manual Quantity Cut',
];

export const PartialMaterialsView: React.FC<PartialMaterialsViewProps> = React.memo(({
  cleanedData,
  archive,
  onLoadDemand,
  onUpdateShortageReason,
  onExportPartialExcel,
  onExportWorkbook,
}) => {
  const [search, setSearch] = useState('');
  const deferredSearch = useDeferredValue(search);
  const [routeFilter, setRouteFilter] = useState('ALL');
  const [reasonFilter, setReasonFilter] = useState('ALL');
  const [materialFilter, setMaterialFilter] = useState('ALL');
  const [showMatSummary, setShowMatSummary] = useState(true);
  const [partialPage, setPartialPage] = useState(1);
  const [showAllPartial, setShowAllPartial] = useState(false);

  useEffect(() => {
    setPartialPage(1);
  }, [routeFilter, reasonFilter, materialFilter, deferredSearch]);

  const partialData = useMemo(
    () => buildPartialReducedMaterialRows(cleanedData, archive),
    [cleanedData, archive]
  );

  const routes = useMemo(() => {
    const s = new Set<string>();
    partialData.rows.forEach((r) => {
      if (r.route) s.add(r.route);
    });
    return Array.from(s).sort();
  }, [partialData.rows]);

  const reasons = useMemo(() => {
    const s = new Set<string>();
    partialData.rows.forEach((r) => {
      if (r.reason) s.add(r.reason);
    });
    return Array.from(s).sort();
  }, [partialData.rows]);

  const reasonBreakdown = useMemo(() => {
    const map = new Map<string, { reason: string; lines: number; reducedQty: number }>();
    for (const r of partialData.rows) {
      const key = r.reason || 'Manual Quantity Cut';
      const cur = map.get(key) || { reason: key, lines: 0, reducedQty: 0 };
      cur.lines += 1;
      cur.reducedQty += r.reducedQty;
      map.set(key, cur);
    }
    return Array.from(map.values()).sort((a, b) => b.reducedQty - a.reducedQty);
  }, [partialData.rows]);

  const filteredRows = useMemo(() => {
    const q = deferredSearch.trim().toLowerCase();
    return partialData.rows.filter((r) => {
      if (routeFilter !== 'ALL' && r.route !== routeFilter) return false;
      if (reasonFilter !== 'ALL' && r.reason !== reasonFilter) return false;
      if (
        materialFilter !== 'ALL' &&
        r.materialCode.toUpperCase() !== materialFilter.toUpperCase()
      ) {
        return false;
      }
      if (!q) return true;
      return (
        r.demandId.toLowerCase().includes(q) ||
        r.colorCode.toLowerCase().includes(q) ||
        r.vehicleNo.toLowerCase().includes(q) ||
        r.partyName.toLowerCase().includes(q) ||
        r.drCode.toLowerCase().includes(q) ||
        r.agNo.toLowerCase().includes(q) ||
        r.salesOrder.toLowerCase().includes(q) ||
        r.materialCode.toLowerCase().includes(q) ||
        r.productDescription.toLowerCase().includes(q) ||
        r.reason.toLowerCase().includes(q)
      );
    });
  }, [partialData.rows, routeFilter, reasonFilter, materialFilter, deferredSearch]);

  const PARTIAL_PAGE_SIZE = 100;
  const totalPartialPages = Math.max(1, Math.ceil(filteredRows.length / PARTIAL_PAGE_SIZE));
  const safePartialPage = Math.min(partialPage, totalPartialPages);
  const renderedPartialRows = useMemo(
    () =>
      showAllPartial || filteredRows.length <= PARTIAL_PAGE_SIZE
        ? filteredRows
        : filteredRows.slice(
            (safePartialPage - 1) * PARTIAL_PAGE_SIZE,
            safePartialPage * PARTIAL_PAGE_SIZE
          ),
    [filteredRows, showAllPartial, safePartialPage]
  );

  const filteredTotals = useMemo(() => {
    let orig = 0;
    let plan = 0;
    let red = 0;
    for (const r of filteredRows) {
      orig += r.originalPendingQty;
      plan += r.plannedQty;
      red += r.reducedQty;
    }
    return { orig, plan, red };
  }, [filteredRows]);

  const uniqueDrCodes = useMemo(
    () => uniqueNonEmpty(filteredRows.map((r) => r.drCode)),
    [filteredRows]
  );
  const uniqueSalesOrders = useMemo(
    () => uniqueNonEmpty(filteredRows.map((r) => r.salesOrder)),
    [filteredRows]
  );

  if (partialData.rows.length === 0) {
    return (
      <div className="bg-white border border-slate-200 rounded-lg p-10 text-center space-y-2">
        <div className="inline-flex items-center justify-center w-10 h-10 rounded-full bg-emerald-50 text-emerald-700 mx-auto">
          <CheckCircle2 className="w-5 h-5" />
        </div>
        <h2 className="text-base font-semibold text-slate-900">
          No Partial / Reduced Materials Recorded
        </h2>
        <p className="text-xs text-slate-500 max-w-lg mx-auto">
          Whenever any order material qty is reduced below SAP Open Quantity (during Route FG Stock
          allocation or manual qty editing in Demand View), every cut item and reduced qty appears
          automatically in this sheet.
        </p>
      </div>
    );
  }

  return (
    <div className="space-y-4">
      {/* Header & Controls */}
      <div className="no-print bg-white border border-slate-200 rounded-lg px-4 py-3 space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div>
            <h1 className="text-base font-semibold text-slate-900 flex items-center gap-2">
              <AlertTriangle className="w-4 h-4 text-amber-600" />
              Partial / Reduced Material Details (Partial_Reduced_Materials)
            </h1>
            <p className="text-xs text-slate-500 mt-0.5">
              Tracks every material line planned/dispatched with less than Original SAP Pending Qty.
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <QuickCopyButton
              getText={() => uniqueDrCodes.join('\n')}
              label={`Copy DRs (${uniqueDrCodes.length})`}
              copiedLabel="DRs Copied"
              toastLabel="Partial Material DR Codes"
              disabled={uniqueDrCodes.length === 0}
              tone="blue"
            />
            <QuickCopyButton
              getText={() => uniqueSalesOrders.join('\n')}
              label={`Copy SOs (${uniqueSalesOrders.length})`}
              copiedLabel="SOs Copied"
              toastLabel="Partial Material Sales Orders"
              disabled={uniqueSalesOrders.length === 0}
              tone="amber"
            />
            <QuickCopyButton
              getText={() => buildBatchBackorderSummaryText(filteredRows)}
              label="Copy All Backorder Notices"
              copiedLabel="Notices Copied"
              toastLabel="All Dealer Backorder Notices"
              disabled={filteredRows.length === 0}
              tone="blue"
            />
            <QuickCopyButton
              getText={() => {
                const hdr = [
                  'SR',
                  'Colour Code',
                  'Demand ID',
                  'Date Time',
                  'Vehicle No',
                  'Route',
                  'AG No',
                  'DR Code',
                  'Sales Order',
                  'Party Name',
                  'Material Code',
                  'Product Description',
                  'Original Pending Qty',
                  'Planned Qty',
                  'Reduced Qty',
                  'Short %',
                  'Reason',
                  'Status',
                ].join('\t');
                const body = filteredRows
                  .map((r, i) =>
                    [
                      i + 1,
                      r.colorCode,
                      r.demandId,
                      formatDisplayDateTime(r.dateTime),
                      r.vehicleNo,
                      r.route,
                      r.agNo,
                      r.drCode,
                      r.salesOrder,
                      r.partyName,
                      r.materialCode,
                      r.productDescription,
                      r.originalPendingQty,
                      r.plannedQty,
                      r.reducedQty,
                      `${r.shortagePct}%`,
                      r.reason,
                      r.status,
                    ].join('\t')
                  )
                  .join('\n');
                return `${hdr}\n${body}`;
              }}
              label="Copy TSV"
              copiedLabel="Copied TSV"
              toastLabel="Partial Material Sheet (TSV)"
            />
            <button
              type="button"
              onClick={() => window.print()}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md whitespace-nowrap"
            >
              <Printer className="w-3.5 h-3.5" />
              Print B&amp;W
            </button>
            <button
              type="button"
              onClick={() =>
                onExportPartialExcel(filteredRows, partialData.materialSummaries)
              }
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-amber-600 hover:bg-amber-700 rounded-md whitespace-nowrap"
            >
              <FileSpreadsheet className="w-3.5 h-3.5" />
              Partial Materials .xlsx
            </button>
            <button
              type="button"
              onClick={onExportWorkbook}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md whitespace-nowrap"
            >
              <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-700" />
              Full Workbook
            </button>
          </div>
        </div>

        {/* Clean Unboxed KPI Strip */}
        <div className="grid grid-cols-2 sm:grid-cols-4 divide-x divide-slate-200 bg-slate-50 border border-slate-200 rounded-md py-2.5">
          <div className="px-4">
            <div className="text-[11px] font-medium text-slate-500">Affected Material Lines</div>
            <div className="text-lg font-bold font-mono-num text-slate-900">
              {filteredRows.length}
            </div>
          </div>
          <div className="px-4">
            <div className="text-[11px] font-medium text-slate-500">Original Pending Qty</div>
            <div className="text-lg font-bold font-mono-num text-slate-900">
              {filteredTotals.orig.toLocaleString()}
            </div>
          </div>
          <div className="px-4">
            <div className="text-[11px] font-medium text-slate-500">Planned / Loaded Qty</div>
            <div className="text-lg font-bold font-mono-num text-blue-700">
              {filteredTotals.plan.toLocaleString()}
            </div>
          </div>
          <div className="px-4">
            <div className="text-[11px] font-medium text-slate-500">Total Reduced / Short Qty</div>
            <div className="text-lg font-bold font-mono-num text-red-700">
              {filteredTotals.red.toLocaleString()}
            </div>
          </div>
        </div>

        {/* Reason Breakdown Clickable Pills */}
        {reasonBreakdown.length > 0 && (
          <div className="flex flex-wrap items-center gap-1.5 text-[11px]">
            <span className="text-slate-500 font-medium mr-1">Reason Breakdown:</span>
            {reasonBreakdown.map((rb) => {
              const active = reasonFilter === rb.reason;
              return (
                <button
                  key={rb.reason}
                  type="button"
                  onClick={() => setReasonFilter(active ? 'ALL' : rb.reason)}
                  className={`px-2 py-0.5 rounded border font-medium transition-colors ${
                    active
                      ? 'bg-amber-700 text-white border-amber-700'
                      : 'bg-amber-50 text-amber-900 border-amber-200 hover:bg-amber-100'
                  }`}
                >
                  {rb.reason}: <span className="font-mono-num font-bold">-{rb.reducedQty}</span> ({rb.lines})
                </button>
              );
            })}
          </div>
        )}

        {/* Filters */}
        <div className="flex flex-wrap items-center gap-2 pt-1">
          <div className="relative flex-1 min-w-[200px] max-w-sm">
            <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
            <input
              type="text"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder="Search Demand, Gaadi, DR, SO, Party, Material..."
              className="w-full pl-8 pr-3 py-1.5 text-xs border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
            />
          </div>

          <select
            aria-label="Filter by route"
            value={routeFilter}
            onChange={(e) => setRouteFilter(e.target.value)}
            className="px-2.5 py-1.5 text-xs border border-slate-300 rounded-md bg-white text-slate-700"
          >
            <option value="ALL">All Routes ({routes.length})</option>
            {routes.map((rt) => (
              <option key={rt} value={rt}>
                Route {rt}
              </option>
            ))}
          </select>

          <select
            aria-label="Filter by reason"
            value={reasonFilter}
            onChange={(e) => setReasonFilter(e.target.value)}
            className="px-2.5 py-1.5 text-xs border border-slate-300 rounded-md bg-white text-slate-700"
          >
            <option value="ALL">All Reduction Reasons</option>
            {reasons.map((rs) => (
              <option key={rs} value={rs}>
                {rs}
              </option>
            ))}
          </select>

          {materialFilter !== 'ALL' && (
            <button
              type="button"
              onClick={() => setMaterialFilter('ALL')}
              className="px-2.5 py-1.5 text-xs font-medium text-blue-700 bg-blue-50 border border-blue-200 rounded-md hover:bg-blue-100"
            >
              SKU: {materialFilter} ×
            </button>
          )}

          <button
            type="button"
            onClick={() => setShowMatSummary((prev) => !prev)}
            className="ml-auto px-2.5 py-1.5 text-xs font-medium text-slate-700 bg-slate-100 hover:bg-slate-200 rounded-md"
          >
            {showMatSummary ? 'Hide Material Summary' : 'Show Material Summary'}
          </button>
        </div>
      </div>

      {/* Material-Wise Reduced Summary */}
      {showMatSummary && partialData.materialSummaries.length > 0 && (
        <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
          <div className="px-4 py-2.5 bg-slate-50 border-b border-slate-200 flex items-center justify-between">
            <h2 className="text-xs font-semibold uppercase tracking-wide text-slate-700">
              Material-Wise Reduced Summary ({partialData.materialSummaries.length} SKUs · Click SKU to filter)
            </h2>
          </div>
          <div className="overflow-x-auto">
            <table className="w-full border-collapse text-xs">
              <thead>
                <tr className="bg-slate-100 text-slate-700 border-b border-slate-200">
                  <th className="px-3 py-2 text-left font-semibold">Material Code</th>
                  <th className="px-3 py-2 text-left font-semibold">Product Description</th>
                  <th className="px-3 py-2 text-right font-semibold">Lines</th>
                  <th className="px-3 py-2 text-right font-semibold">Original Pending</th>
                  <th className="px-3 py-2 text-right font-semibold">Planned Qty</th>
                  <th className="px-3 py-2 text-right font-semibold text-red-700">Reduced Qty</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200">
                {partialData.materialSummaries.map((m) => {
                  const active = materialFilter.toUpperCase() === m.materialCode.toUpperCase();
                  return (
                    <tr
                      key={`${m.materialCode}_${m.productDescription}`}
                      onClick={() =>
                        setMaterialFilter(active ? 'ALL' : m.materialCode)
                      }
                      className={`cursor-pointer transition-colors ${
                        active ? 'bg-amber-50' : 'hover:bg-slate-50'
                      }`}
                    >
                      <td className="px-3 py-2 font-mono-num font-semibold text-slate-900">
                        {m.materialCode}
                      </td>
                      <td className="px-3 py-2 text-slate-800">{m.productDescription}</td>
                      <td className="px-3 py-2 text-right font-mono-num text-slate-600">
                        {m.affectedLines}
                      </td>
                      <td className="px-3 py-2 text-right font-mono-num">
                        {m.totalOriginalQty.toLocaleString()}
                      </td>
                      <td className="px-3 py-2 text-right font-mono-num text-blue-700 font-semibold">
                        {m.totalPlannedQty.toLocaleString()}
                      </td>
                      <td className="px-3 py-2 text-right font-mono-num font-bold text-red-700">
                        -{m.totalReducedQty.toLocaleString()}
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* Line-by-Line Details Table */}
      <div className="print-bw bg-white border border-slate-200 rounded-lg overflow-x-auto">
        <table className="w-full border-collapse text-xs">
          <thead>
            <tr className="bg-[#92400E] text-white">
              <th className="px-2.5 py-2.5 text-center font-semibold border-r border-white/15">SR</th>
              <th className="px-2.5 py-2.5 text-left font-semibold border-r border-white/15 whitespace-nowrap">
                Colour
              </th>
              <th className="px-2.5 py-2.5 text-left font-semibold border-r border-white/15 whitespace-nowrap">
                Demand ID
              </th>
              <th className="px-2.5 py-2.5 text-left font-semibold border-r border-white/15 whitespace-nowrap">
                Vehicle No
              </th>
              <th className="px-2 py-2.5 text-center font-semibold border-r border-white/15">
                Route
              </th>
              <th className="px-2 py-2.5 text-center font-semibold border-r border-white/15">
                AG
              </th>
              <th className="px-2.5 py-2.5 text-left font-semibold border-r border-white/15 whitespace-nowrap">
                DR Code
              </th>
              <th className="px-2.5 py-2.5 text-left font-semibold border-r border-white/15 whitespace-nowrap">
                Sales Order
              </th>
              <th className="px-2.5 py-2.5 text-left font-semibold border-r border-white/15 min-w-[180px]">
                Party Name
              </th>
              <th className="px-2.5 py-2.5 text-left font-semibold border-r border-white/15 whitespace-nowrap">
                Material
              </th>
              <th className="px-2.5 py-2.5 text-left font-semibold border-r border-white/15 min-w-[180px]">
                Description
              </th>
              <th className="px-2.5 py-2.5 text-right font-semibold border-r border-white/15 whitespace-nowrap">
                Orig Open
              </th>
              <th className="px-2.5 py-2.5 text-right font-semibold border-r border-white/15 whitespace-nowrap">
                Planned
              </th>
              <th className="px-2.5 py-2.5 text-right font-semibold border-r border-white/15 whitespace-nowrap bg-red-900/40">
                Reduced
              </th>
              <th className="px-2.5 py-2.5 text-right font-semibold border-r border-white/15 whitespace-nowrap">
                Cut %
              </th>
              <th className="px-2.5 py-2.5 text-left font-semibold border-r border-white/15 min-w-[175px]">
                Reduction Reason
              </th>
              <th className="no-print px-2.5 py-2.5 text-center font-semibold whitespace-nowrap">
                Dealer Alert
              </th>
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-200">
            {renderedPartialRows.map((r, idx) => {
              const rowNumber = showAllPartial
                ? idx + 1
                : (safePartialPage - 1) * PARTIAL_PAGE_SIZE + idx + 1;
              const theme = getDemandColorTheme(r.colorCode || 'CLR-001');
              return (
                <tr key={`${r.demandId}_${r.salesOrder}_${r.materialCode}_${rowNumber}`} className="hover:bg-slate-50">
                  <td className="px-2.5 py-1.5 text-center font-mono-num text-slate-500 border-r border-slate-200">
                    {rowNumber}
                  </td>
                  <td className="px-2.5 py-1.5 font-mono-num font-semibold border-r border-slate-200 whitespace-nowrap">
                    <span className="inline-flex items-center gap-1.5">
                      <span
                        className="w-2.5 h-2.5 rounded-xs border border-black/20 shrink-0"
                        style={{ backgroundColor: theme.rowFill }}
                      />
                      {r.colorCode}
                    </span>
                  </td>
                  <td className="px-2.5 py-1.5 font-mono-num border-r border-slate-200 whitespace-nowrap">
                    <button
                      type="button"
                      onClick={() => onLoadDemand(r.demandId)}
                      title="Open in Demand View to inspect/adjust"
                      className="text-blue-700 hover:underline font-medium"
                    >
                      {r.demandId}
                    </button>
                  </td>
                  <td className="px-2.5 py-1.5 font-mono-num font-semibold text-slate-900 border-r border-slate-200 whitespace-nowrap">
                    {r.vehicleNo}
                  </td>
                  <td className="px-2 py-1.5 text-center font-mono-num border-r border-slate-200">
                    {r.route || '—'}
                  </td>
                  <td className="px-2 py-1.5 text-center font-mono-num font-semibold border-r border-slate-200">
                    {r.agNo || '—'}
                  </td>
                  <td className="px-2.5 py-1.5 font-mono-num border-r border-slate-200 whitespace-nowrap">
                    <CopyableValue value={r.drCode} label="DR Code" nowrap />
                  </td>
                  <td className="px-2.5 py-1.5 font-mono-num border-r border-slate-200 whitespace-nowrap">
                    <CopyableValue value={r.salesOrder} label="Sales Order" nowrap />
                  </td>
                  <td className="px-2.5 py-1.5 text-slate-800 border-r border-slate-200">
                    {r.partyName}
                  </td>
                  <td className="px-2.5 py-1.5 font-mono-num text-slate-600 border-r border-slate-200 whitespace-nowrap">
                    {r.materialCode}
                  </td>
                  <td className="px-2.5 py-1.5 text-slate-800 border-r border-slate-200 whitespace-normal leading-snug">
                    {r.productDescription}
                  </td>
                  <td className="px-2.5 py-1.5 text-right font-mono-num border-r border-slate-200 text-slate-700">
                    {r.originalPendingQty}
                  </td>
                  <td className="px-2.5 py-1.5 text-right font-mono-num border-r border-slate-200 font-semibold text-blue-700">
                    {r.plannedQty}
                  </td>
                  <td className="px-2.5 py-1.5 text-right font-mono-num border-r border-slate-200 font-bold text-red-700 bg-red-50/70">
                    -{r.reducedQty}
                  </td>
                  <td className="px-2.5 py-1.5 text-right font-mono-num border-r border-slate-200 text-slate-600">
                    {r.shortagePct}%
                  </td>
                  <td className="px-2.5 py-1.5 text-slate-700 border-r border-slate-200 whitespace-normal space-y-1">
                    <div>{r.reason}</div>
                    {r.recordId && onUpdateShortageReason && (
                      <select
                        aria-label={`Change reduction reason for ${r.salesOrder}`}
                        value={
                          SHORTAGE_REASON_PRESETS.includes(r.reason) ? r.reason : '__CUSTOM__'
                        }
                        onChange={(e) => {
                          if (e.target.value !== '__CUSTOM__' && r.recordId) {
                            onUpdateShortageReason(r.recordId, e.target.value);
                          }
                        }}
                        className="no-print w-full px-1.5 py-0.5 text-[10px] border border-slate-300 rounded bg-white text-slate-700"
                      >
                        {!SHORTAGE_REASON_PRESETS.includes(r.reason) && (
                          <option value="__CUSTOM__">Auto: {r.reason}</option>
                        )}
                        {SHORTAGE_REASON_PRESETS.map((preset) => (
                          <option key={preset} value={preset}>
                            Tag: {preset}
                          </option>
                        ))}
                      </select>
                    )}
                  </td>
                  <td className="no-print px-2.5 py-1.5 text-center whitespace-nowrap">
                    {(() => {
                      const alertText = buildDealerPartialAlertText({
                        partyName: r.partyName,
                        drCode: r.drCode,
                        salesOrder: r.salesOrder,
                        vehicleNo: r.vehicleNo,
                        materialDescription: r.productDescription,
                        plannedQty: r.plannedQty,
                        originalQty: r.originalPendingQty,
                        reducedQty: r.reducedQty,
                        reason: r.reason,
                      });
                      const waUrl = buildWhatsAppShareUrl('', alertText);
                      return (
                        <div className="inline-flex items-center gap-1">
                          <button
                            type="button"
                            onClick={() =>
                              void copyTextToClipboard(alertText, 'Dealer Partial Alert')
                            }
                            title="Copy WhatsApp partial dispatch alert for this dealer"
                            className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold text-emerald-800 bg-emerald-50 border border-emerald-200 hover:bg-emerald-100 rounded"
                          >
                            <MessageSquareText className="w-3 h-3" />
                            Copy
                          </button>
                          <a
                            href={waUrl}
                            target="_blank"
                            rel="noopener noreferrer"
                            title="Open WhatsApp with backorder notice pre-filled"
                            className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold text-white bg-emerald-700 hover:bg-emerald-800 rounded"
                          >
                            <ExternalLink className="w-3 h-3" />
                            WA
                          </a>
                        </div>
                      );
                    })()}
                  </td>
                </tr>
              );
            })}
            <tr className="bg-slate-100 font-bold border-t-2 border-slate-300 text-slate-900">
              <td colSpan={11} className="px-3 py-2 text-right uppercase tracking-wide border-r border-slate-200">
                TOTALS
              </td>
              <td className="px-2.5 py-2 text-right font-mono-num border-r border-slate-200">
                {filteredTotals.orig}
              </td>
              <td className="px-2.5 py-2 text-right font-mono-num text-blue-700 border-r border-slate-200">
                {filteredTotals.plan}
              </td>
              <td className="px-2.5 py-2 text-right font-mono-num text-red-700 border-r border-slate-200">
                -{filteredTotals.red}
              </td>
              <td colSpan={3} className="px-2.5 py-2" />
            </tr>
          </tbody>
        </table>
      </div>
      {filteredRows.length > PARTIAL_PAGE_SIZE && (
        <div className="no-print bg-white border border-slate-200 rounded-lg px-4 py-2 flex flex-wrap items-center justify-between gap-2 text-xs text-slate-600">
          <span>
            Showing{' '}
            <strong className="font-mono-num text-slate-900">
              {showAllPartial
                ? `1-${filteredRows.length}`
                : `${(safePartialPage - 1) * PARTIAL_PAGE_SIZE + 1}-${Math.min(
                    safePartialPage * PARTIAL_PAGE_SIZE,
                    filteredRows.length
                  )}`}
            </strong>{' '}
            of <strong className="font-mono-num text-slate-900">{filteredRows.length}</strong> lines
          </span>
          <div className="flex items-center gap-1.5">
            {!showAllPartial && (
              <>
                <button
                  type="button"
                  disabled={safePartialPage <= 1}
                  onClick={() => setPartialPage((p) => Math.max(1, p - 1))}
                  className="px-2.5 py-1 border border-slate-300 rounded bg-white hover:bg-slate-50 disabled:opacity-40"
                >
                  Prev
                </button>
                <span className="px-2 font-mono-num">
                  Page {safePartialPage} / {totalPartialPages}
                </span>
                <button
                  type="button"
                  disabled={safePartialPage >= totalPartialPages}
                  onClick={() => setPartialPage((p) => Math.min(totalPartialPages, p + 1))}
                  className="px-2.5 py-1 border border-slate-300 rounded bg-white hover:bg-slate-50 disabled:opacity-40"
                >
                  Next
                </button>
              </>
            )}
            <button
              type="button"
              onClick={() => setShowAllPartial((prev) => !prev)}
              className="px-2.5 py-1 border border-slate-300 rounded bg-slate-50 hover:bg-slate-100 font-medium text-slate-700"
            >
              {showAllPartial ? 'Paginate (100/page)' : `Show All (${filteredRows.length})`}
            </button>
          </div>
        </div>
      )}
    </div>
  );
});

/* =========================================================
   DAILY DISPATCH REGISTER (DASHBOARD + SUMMARY + DETAILS)
   ========================================================= */
interface DispatchRegisterViewProps {
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  defaultBagWeightKg: number;
  demandMeta?: Record<string, DemandLogisticsMeta>;
  hasLastSapReco?: boolean;
  lastSapRecoMismatches?: number;
  onOpenLastSapReco?: (subTab?: 'matches' | 'mismatches' | 'unmatched' | 'date_summary') => void;
  onPlanRoute?: (route: string) => void;
  onLoadDemand: (demandId: string) => void;
  onExportRegisterExcel: (
    register: DispatchRegisterResult,
    filteredDetails?: DispatchRegisterDetailRow[]
  ) => void;
  onExportWorkbook: () => void;
}

type RegisterSubTab = 'dashboard' | 'summary' | 'details';

const SummaryGroupTable: React.FC<{
  title: string;
  showRouteCol?: boolean;
  showDistCol?: boolean;
  rows: DispatchRegisterSummaryRow[];
}> = ({ title, showRouteCol = true, showDistCol = true, rows }) => {
  return (
    <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
      <div className="px-4 py-2.5 bg-slate-50 border-b border-slate-200 flex items-center justify-between">
        <h2 className="text-xs font-semibold uppercase tracking-wide text-slate-800">
          {title} ({rows.length})
        </h2>
      </div>
      <div className="overflow-x-auto">
        <table className="w-full border-collapse text-xs">
          <thead>
            <tr className="bg-[#0F766E] text-white">
              {showRouteCol && (
                <th className="px-3 py-2 text-left font-semibold border-r border-white/15">Route</th>
              )}
              {showDistCol && (
                <th className="px-3 py-2 text-left font-semibold border-r border-white/15">
                  Distribution Channel
                </th>
              )}
              <th className="px-3 py-2 text-right font-semibold border-r border-white/15">Lines</th>
              <th className="px-3 py-2 text-right font-semibold border-r border-white/15">Demands</th>
              <th className="px-3 py-2 text-right font-semibold border-r border-white/15">Gaadis</th>
              <th className="px-3 py-2 text-right font-semibold border-r border-white/15">
                Order Qty
              </th>
              <th className="px-3 py-2 text-right font-semibold border-r border-white/15">
                Dispatched
              </th>
              <th className="px-3 py-2 text-right font-semibold border-r border-white/15">
                Pending
              </th>
              <th className="px-3 py-2 text-right font-semibold border-r border-white/15">
                Dispatched MT
              </th>
              <th className="px-3 py-2 text-right font-semibold border-r border-white/15">
                Fill %
              </th>
              <th className="px-3 py-2 text-right font-semibold">Avg TAT (d)</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-200">
            {rows.map((r) => (
              <tr key={r.groupKey} className="hover:bg-slate-50">
                {showRouteCol && (
                  <td className="px-3 py-2 font-mono-num font-semibold text-slate-900 border-r border-slate-200">
                    {r.route}
                  </td>
                )}
                {showDistCol && (
                  <td className="px-3 py-2 font-medium text-slate-800 border-r border-slate-200">
                    {r.distributionLabel}
                  </td>
                )}
                <td className="px-3 py-2 text-right font-mono-num text-slate-600 border-r border-slate-200">
                  {r.orderLineCount}
                </td>
                <td className="px-3 py-2 text-right font-mono-num text-slate-600 border-r border-slate-200">
                  {r.demandCount}
                </td>
                <td className="px-3 py-2 text-right font-mono-num text-slate-600 border-r border-slate-200">
                  {r.vehicleCount}
                </td>
                <td className="px-3 py-2 text-right font-mono-num font-semibold text-slate-900 border-r border-slate-200">
                  {r.totalOrderQty.toLocaleString()}
                </td>
                <td className="px-3 py-2 text-right font-mono-num font-bold text-emerald-700 border-r border-slate-200">
                  {r.dispatchedQty.toLocaleString()}
                </td>
                <td
                  className={`px-3 py-2 text-right font-mono-num font-bold border-r border-slate-200 ${
                    r.pendingQty > 0 ? 'text-amber-700' : 'text-slate-400'
                  }`}
                >
                  {r.pendingQty.toLocaleString()}
                </td>
                <td className="px-3 py-2 text-right font-mono-num text-slate-700 border-r border-slate-200">
                  {r.dispatchedMt.toFixed(2)}
                </td>
                <td className="px-3 py-2 text-right font-mono-num font-semibold text-slate-800 border-r border-slate-200">
                  {r.dispatchPct}%
                </td>
                <td className="px-3 py-2 text-right font-mono-num text-slate-600">
                  {r.avgTatDays !== null ? `${r.avgTatDays}d` : '—'}
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </div>
  );
};

export const DispatchRegisterView: React.FC<DispatchRegisterViewProps> = React.memo(({
  cleanedData,
  archive,
  defaultBagWeightKg,
  demandMeta = {},
  hasLastSapReco = false,
  lastSapRecoMismatches = 0,
  onOpenLastSapReco,
  onPlanRoute,
  onLoadDemand,
  onExportRegisterExcel,
  onExportWorkbook,
}) => {
  const [subTab, setSubTab] = useState<RegisterSubTab>('dashboard');
  const [search, setSearch] = useState('');
  const deferredSearch = useDeferredValue(search);
  const [routeFilter, setRouteFilter] = useState('ALL');
  const [distFilter, setDistFilter] = useState('ALL');
  const [statusFilter, setStatusFilter] = useState<'ALL' | RegisterLineStatus>('ALL');
  const [ageingFilter, setAgeingFilter] = useState<'ALL' | AgeingBucketId>('ALL');
  const [fromDate, setFromDate] = useState('');
  const [toDate, setToDate] = useState('');
  const [detailsPage, setDetailsPage] = useState(1);
  const [showAllDetails, setShowAllDetails] = useState(false);

  useEffect(() => {
    setDetailsPage(1);
  }, [routeFilter, distFilter, statusFilter, ageingFilter, fromDate, toDate, deferredSearch]);

  const register = useMemo(
    () => buildDailyDispatchRegister(cleanedData, archive, defaultBagWeightKg),
    [cleanedData, archive, defaultBagWeightKg]
  );

  const vehicleFreightRows = useMemo(() => {
    const map = new Map<
      string,
      {
        demandId: string;
        dateTime: string;
        vehicleNo: string;
        colorCode: string;
        route: string;
        sapObdNo: string;
        bags: number;
        kg: number;
      }
    >();
    for (const r of archive) {
      const did = (r.demandId || '').trim();
      if (!did) continue;
      const q = Math.max(0, Number(r.qty) || 0);
      const { kg } = parseUnitWeightKg(r.productDescription || r.materialCode, defaultBagWeightKg || 50);
      let b = map.get(did);
      if (!b) {
        b = {
          demandId: did,
          dateTime: r.dateTime,
          vehicleNo: (r.vehicleNo || '').trim().toUpperCase(),
          colorCode: (r.colorCode || '').trim().toUpperCase(),
          route: (r.route || '').trim() || 'ALL',
          sapObdNo: (r.sapObdNo || '').trim(),
          bags: 0,
          kg: 0,
        };
        map.set(did, b);
      }
      b.bags += q;
      b.kg += q * kg;
      if (r.sapObdNo && !b.sapObdNo) b.sapObdNo = r.sapObdNo.trim();
      if (r.route && b.route !== 'MULTI' && b.route !== r.route.trim()) {
        b.route = b.route === 'ALL' ? r.route.trim() : 'MULTI';
      }
    }

    return Array.from(map.values())
      .map((b) => {
        const mt = Math.round((b.kg / 1000) * 100) / 100;
        const meta = getDemandMetaEntry(demandMeta, b.demandId);
        const mode = meta?.freightMode;
        const rate = Number(meta?.freightRate) || 0;
        const amt =
          Number(meta?.freightAmount) > 0
            ? Math.round(Number(meta?.freightAmount))
            : rate > 0
            ? mode === 'PER_BAG'
              ? Math.round(rate * 20 * mt)
              : mode === 'PER_MT'
              ? Math.round(rate * mt)
              : Math.round(rate)
            : 0;
        const rateLabel =
          rate > 0
            ? mode === 'PER_BAG'
              ? `₹${rate}/Bag`
              : mode === 'PER_MT'
              ? `₹${rate}/MT`
              : `₹${rate.toLocaleString()} Fixed`
            : amt > 0
            ? `₹${amt.toLocaleString()} Fixed`
            : '—';
        return {
          ...b,
          mt,
          transporterName: meta?.transporterName || '',
          freightAmount: amt,
          rateLabel,
        };
      })
      .reverse();
  }, [archive, demandMeta, defaultBagWeightKg]);

  const freightSummary = useMemo(() => {
    let totalFreight = 0;
    let truckCount = 0;
    for (const r of vehicleFreightRows) {
      if (r.freightAmount > 0) {
        totalFreight += r.freightAmount;
        truckCount += 1;
      }
    }
    return { totalFreight, truckCount };
  }, [vehicleFreightRows]);

  const starvationRows = useMemo(
    () =>
      subTab === 'dashboard'
        ? computeRouteStarvationList({ cleanedData, archive, defaultBagWeightKg })
        : [],
    [subTab, cleanedData, archive, defaultBagWeightKg]
  );

  const routes = useMemo(
    () => Array.from(new Set(register.details.map((d) => d.route).filter(Boolean))).sort(),
    [register.details]
  );
  const distributions = useMemo(
    () =>
      Array.from(
        new Set(register.details.map((d) => d.distributionLabel).filter(Boolean))
      ).sort(),
    [register.details]
  );

  const matchesAgeingBucket = (d: DispatchRegisterDetailRow, bucket: AgeingBucketId): boolean => {
    if (d.registerStatus !== 'PENDING' || d.pendingQty <= 0) return false;
    if (bucket === 'NO_DATE') return d.tatDays === null || Number.isNaN(d.tatDays);
    if (d.tatDays === null || Number.isNaN(d.tatDays)) return false;
    if (bucket === '0_1') return d.tatDays <= 1;
    if (bucket === '2_3') return d.tatDays >= 2 && d.tatDays <= 3;
    if (bucket === '4_7') return d.tatDays >= 4 && d.tatDays <= 7;
    return d.tatDays > 7;
  };

  const filteredDetails = useMemo(() => {
    const q = deferredSearch.trim().toLowerCase();
    return register.details.filter((d) => {
      if (routeFilter !== 'ALL' && d.route !== routeFilter) return false;
      if (distFilter !== 'ALL' && d.distributionLabel !== distFilter) return false;
      if (statusFilter !== 'ALL' && d.registerStatus !== statusFilter) return false;
      if (ageingFilter !== 'ALL' && !matchesAgeingBucket(d, ageingFilter)) return false;

      const refDate = d.dispatchDate || d.orderDate;
      if (fromDate && (!refDate || refDate < fromDate)) return false;
      if (toDate && (!refDate || refDate > toDate)) return false;

      if (!q) return true;
      return (
        d.route.toLowerCase().includes(q) ||
        d.distributionLabel.toLowerCase().includes(q) ||
        d.vehicleNo.toLowerCase().includes(q) ||
        d.demandId.toLowerCase().includes(q) ||
        d.colorCode.toLowerCase().includes(q) ||
        d.sapObdNo.toLowerCase().includes(q) ||
        d.drCode.toLowerCase().includes(q) ||
        d.agNo.toLowerCase().includes(q) ||
        d.salesOrder.toLowerCase().includes(q) ||
        d.partyName.toLowerCase().includes(q) ||
        d.materialCode.toLowerCase().includes(q) ||
        d.productDescription.toLowerCase().includes(q)
      );
    });
  }, [
    register.details,
    routeFilter,
    distFilter,
    statusFilter,
    ageingFilter,
    fromDate,
    toDate,
    deferredSearch,
  ]);

  const DETAILS_PAGE_SIZE = 100;
  const totalDetailsPages = Math.max(1, Math.ceil(filteredDetails.length / DETAILS_PAGE_SIZE));
  const safeDetailsPage = Math.min(detailsPage, totalDetailsPages);
  const renderedDetails = useMemo(
    () =>
      showAllDetails || filteredDetails.length <= DETAILS_PAGE_SIZE
        ? filteredDetails
        : filteredDetails.slice(
            (safeDetailsPage - 1) * DETAILS_PAGE_SIZE,
            safeDetailsPage * DETAILS_PAGE_SIZE
          ),
    [filteredDetails, showAllDetails, safeDetailsPage]
  );

  const filteredTotals = useMemo(() => {
    let ord = 0;
    let disp = 0;
    let pend = 0;
    for (const d of filteredDetails) {
      ord += d.orderQty;
      disp += d.dispatchedQty;
      pend += d.pendingQty;
    }
    return { ord, disp, pend };
  }, [filteredDetails]);

  const uniqueDrCodes = useMemo(
    () => uniqueNonEmpty(filteredDetails.map((d) => d.drCode)),
    [filteredDetails]
  );
  const uniqueSalesOrders = useMemo(
    () => uniqueNonEmpty(filteredDetails.map((d) => d.salesOrder)),
    [filteredDetails]
  );

  if (register.details.length === 0) {
    return (
      <div className="bg-white border border-slate-200 rounded-lg p-12 text-center space-y-2">
        <Truck className="w-8 h-8 text-slate-400 mx-auto" />
        <h2 className="text-base font-semibold text-slate-900">
          Daily Dispatch Register Has No Records
        </h2>
        <p className="text-xs text-slate-500 max-w-md mx-auto">
          Import pending orders or plan vehicle demands to track Route-wise, Distribution-wise,
          and Actual Order Date vs Dispatch Date metrics.
        </p>
      </div>
    );
  }

  return (
    <div className="space-y-4">
      {/* Header & Sub-Navigation */}
      <div className="no-print bg-white border border-slate-200 rounded-lg px-4 py-3 flex flex-wrap items-center justify-between gap-3">
        <div>
          <h1 className="text-base font-semibold text-slate-900 flex items-center gap-2">
            <BarChart3 className="w-4 h-4 text-teal-700" />
            Daily Dispatch Register — Dashboard, Summary &amp; Details
          </h1>
          <p className="text-xs text-slate-500 mt-0.5">
            Route-wise · Distribution-wise · Actual Order Date vs Dispatch Date TAT &amp; Pending
            Orders
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <div className="flex items-center gap-1 p-1 bg-slate-100 rounded-md">
            {(
              [
                ['dashboard', 'Dashboard', BarChart3],
                ['summary', 'Route & Dist Summary', Table2],
                ['details', `Details (${register.details.length})`, ClipboardList],
              ] as const
            ).map(([id, label, Icon]) => (
              <button
                key={id}
                type="button"
                onClick={() => setSubTab(id)}
                className={`gd-subtab-btn inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium rounded transition-colors whitespace-nowrap ${
                  subTab === id
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                <Icon className="w-3.5 h-3.5" />
                {label}
              </button>
            ))}
          </div>

          {onOpenLastSapReco && (
            <button
              type="button"
              onClick={() =>
                onOpenLastSapReco(
                  hasLastSapReco && lastSapRecoMismatches > 0 ? 'mismatches' : 'date_summary'
                )
              }
              title="Saved / Background VL06O Match Result kholein (bina dobara Excel upload kiye)"
              className={`gd-ui-btn inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold border rounded-md whitespace-nowrap ${
                hasLastSapReco
                  ? 'text-emerald-950 bg-emerald-50 border-emerald-300 hover:bg-emerald-100'
                  : 'text-blue-800 bg-blue-50 border-blue-300 hover:bg-blue-100'
              }`}
            >
              <FileSpreadsheet className="w-3.5 h-3.5" />
              {hasLastSapReco
                ? lastSapRecoMismatches > 0
                  ? `VL06O Match (${lastSapRecoMismatches} Diff)`
                  : 'VL06O Match Result'
                : 'VL06O Reconciler'}
            </button>
          )}

          <button
            type="button"
            onClick={() => window.print()}
            className="gd-ui-btn inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md whitespace-nowrap"
          >
            <Printer className="w-3.5 h-3.5" />
            Print
          </button>

          <button
            type="button"
            onClick={() => onExportRegisterExcel(register, filteredDetails)}
            className="gd-ui-btn inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-teal-700 hover:bg-teal-800 rounded-md whitespace-nowrap"
          >
            <FileSpreadsheet className="w-3.5 h-3.5" />
            Export Register .xlsx
          </button>

          <button
            type="button"
            onClick={onExportWorkbook}
            className="gd-ui-btn inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md whitespace-nowrap"
          >
            <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-700" />
            Full Workbook
          </button>
        </div>
      </div>

      {/* Top Executive KPI Bar (always visible on Dashboard & Summary) */}
      {subTab !== 'details' && (
        <div className="gd-kpi-strip bg-white border border-slate-200 rounded-lg grid grid-cols-2 sm:grid-cols-4 lg:grid-cols-8 divide-y sm:divide-y-0 sm:divide-x divide-slate-200">
          <div className="gd-kpi-card px-4 py-3">
            <div className="gd-kpi-label text-[11px] font-medium text-slate-500">Total Order Qty</div>
            <div className="gd-kpi-val text-lg font-bold font-mono-num text-slate-900">
              {register.totalOrderQty.toLocaleString()}
            </div>
            <div className="text-[11px] font-mono-num text-slate-400">
              {register.totalOrderMt.toFixed(1)} MT
            </div>
          </div>
          <div className="gd-kpi-card px-4 py-3">
            <div className="gd-kpi-label text-[11px] font-medium text-slate-500">Dispatched / Planned</div>
            <div className="gd-kpi-val text-lg font-bold font-mono-num text-emerald-700">
              {register.totalDispatchedQty.toLocaleString()}
            </div>
            <div className="text-[11px] font-mono-num text-emerald-600">
              {register.totalDispatchedMt.toFixed(1)} MT
            </div>
          </div>
          <div className="gd-kpi-card px-4 py-3">
            <div className="gd-kpi-label text-[11px] font-medium text-slate-500">Pending Order Bal</div>
            <div className="gd-kpi-val text-lg font-bold font-mono-num text-amber-700">
              {register.totalPendingQty.toLocaleString()}
            </div>
            <div className="text-[11px] font-mono-num text-amber-600">
              {register.totalPendingMt.toFixed(1)} MT
            </div>
          </div>
          <div className="gd-kpi-card px-4 py-3">
            <div className="gd-kpi-label text-[11px] font-medium text-slate-500">Dispatch Fill Rate</div>
            <div className="gd-kpi-val text-lg font-bold font-mono-num text-blue-700">
              {register.overallDispatchPct}%
            </div>
            <div className="w-full h-1.5 bg-slate-100 rounded-full mt-1.5 overflow-hidden">
              <div
                className="h-full bg-blue-700"
                style={{ width: `${Math.min(100, register.overallDispatchPct)}%` }}
              />
            </div>
          </div>
          <div className="gd-kpi-card px-4 py-3">
            <div className="gd-kpi-label text-[11px] font-medium text-slate-500">Active Vehicles</div>
            <div className="gd-kpi-val text-lg font-bold font-mono-num text-slate-900">
              {register.totalVehicles}
            </div>
            <div className="text-[11px] text-slate-400">
              {register.totalDemands} Demands
            </div>
          </div>
          <div className="gd-kpi-card px-4 py-3">
            <div className="gd-kpi-label text-[11px] font-medium text-slate-500">Avg Order-to-Dispatch TAT</div>
            <div className="gd-kpi-val text-lg font-bold font-mono-num text-slate-900 flex items-center gap-1">
              <Clock className="w-4 h-4 text-slate-400" />
              {register.avgTatDays !== null ? `${register.avgTatDays}d` : '—'}
            </div>
            <div className="text-[11px] text-slate-400">Order vs Dispatch Date</div>
          </div>
          <div className="gd-kpi-card px-4 py-3">
            <div className="gd-kpi-label text-[11px] font-medium text-slate-500">Routes Covered</div>
            <div className="gd-kpi-val text-lg font-bold font-mono-num text-slate-900">
              {register.routeSummary.length}
            </div>
            <div className="text-[11px] text-slate-400">
              {register.distributionSummary.length} Channels
            </div>
          </div>
          <div className="gd-kpi-card px-4 py-3">
            <div className="gd-kpi-label text-[11px] font-medium text-slate-500">Freight Est. (Rs)</div>
            <div className="gd-kpi-val text-lg font-bold font-mono-num text-slate-900">
              {freightSummary.totalFreight > 0
                ? `₹${freightSummary.totalFreight.toLocaleString()}`
                : '—'}
            </div>
            <div className="text-[11px] text-slate-400">
              {freightSummary.truckCount > 0
                ? `${freightSummary.truckCount} billed truck(s)`
                : 'Set in Driver/Vehicle Master'}
            </div>
          </div>
        </div>
      )}

      {/* SUB-TAB 1: DASHBOARD */}
      {subTab === 'dashboard' && (
        <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
          {/* Route-Wise Dispatch vs Pending Progress */}
          <div className="min-w-0 bg-white border border-slate-200 rounded-lg p-4 space-y-3">
            <div className="flex items-center justify-between border-b border-slate-200 pb-2">
              <h2 className="text-xs font-semibold uppercase tracking-wide text-slate-800">
                Route-Wise Dispatched vs Pending Progress
              </h2>
              <button
                type="button"
                onClick={() => setSubTab('summary')}
                className="text-[11px] font-medium text-blue-700 hover:underline"
              >
                Full Table →
              </button>
            </div>
            <div className="space-y-2.5 max-h-[340px] overflow-y-auto pr-1">
              {register.routeSummary.map((r) => (
                <div key={r.groupKey} className="space-y-1">
                  <div className="flex items-center justify-between text-xs">
                    <span className="font-mono-num font-semibold text-slate-900">
                      Route {r.route}{' '}
                      <span className="font-normal text-slate-500">
                        ({r.vehicleCount} Gaadi · {r.demandCount} Demands)
                      </span>
                    </span>
                    <span className="font-mono-num text-slate-700">
                      <strong className="text-emerald-700">
                        {r.dispatchedQty.toLocaleString()}
                      </strong>{' '}
                      /{' '}
                      <span>{r.totalOrderQty.toLocaleString()}</span>{' '}
                      <span className="text-amber-700 font-semibold">
                        (Pend: {r.pendingQty.toLocaleString()})
                      </span>{' '}
                      · <strong>{r.dispatchPct}%</strong>
                    </span>
                  </div>
                  <div className="w-full h-2 bg-amber-100 rounded-full overflow-hidden">
                    <div
                      className="h-full bg-emerald-600 transition-all"
                      style={{ width: `${Math.min(100, r.dispatchPct)}%` }}
                    />
                  </div>
                </div>
              ))}
            </div>
          </div>

          {/* Distribution Channel-Wise Split */}
          <div className="min-w-0 bg-white border border-slate-200 rounded-lg p-4 space-y-3">
            <div className="flex items-center justify-between border-b border-slate-200 pb-2">
              <h2 className="text-xs font-semibold uppercase tracking-wide text-slate-800">
                Distribution Channel-Wise Dispatch vs Pending
              </h2>
              <button
                type="button"
                onClick={() => setSubTab('details')}
                className="text-[11px] font-medium text-blue-700 hover:underline"
              >
                View Line Details →
              </button>
            </div>
            <div className="space-y-2.5 max-h-[340px] overflow-y-auto pr-1">
              {register.distributionSummary.map((d) => (
                <div key={d.groupKey} className="space-y-1">
                  <div className="flex items-center justify-between text-xs">
                    <span className="font-semibold text-slate-900">
                      {d.distributionLabel}{' '}
                      <span className="font-normal text-slate-500 font-mono-num">
                        ({d.orderLineCount} lines ·{' '}
                        {d.avgTatDays !== null ? `Avg ${d.avgTatDays}d TAT` : 'TAT —'})
                      </span>
                    </span>
                    <span className="font-mono-num text-slate-700">
                      <strong className="text-emerald-700">
                        {d.dispatchedQty.toLocaleString()}
                      </strong>{' '}
                      /{' '}
                      <span>{d.totalOrderQty.toLocaleString()}</span>{' '}
                      <span className="text-amber-700 font-semibold">
                        (Pend: {d.pendingQty.toLocaleString()})
                      </span>{' '}
                      · <strong>{d.dispatchPct}%</strong>
                    </span>
                  </div>
                  <div className="w-full h-2 bg-amber-100 rounded-full overflow-hidden">
                    <div
                      className="h-full bg-teal-700 transition-all"
                      style={{ width: `${Math.min(100, d.dispatchPct)}%` }}
                    />
                  </div>
                </div>
              ))}
            </div>
          </div>

          {/* Pending Order Ageing Buckets */}
          {register.totalPendingQty > 0 && (
            <div className="lg:col-span-2 bg-white border border-slate-200 rounded-lg p-4 space-y-3">
              <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-200 pb-2">
                <div>
                  <h2 className="text-xs font-semibold uppercase tracking-wide text-slate-800">
                    Pending Order Ageing Buckets (Click bucket to inspect overdue orders)
                  </h2>
                </div>
                <span className="text-[11px] font-mono-num text-amber-700 font-semibold">
                  Total Pending: {register.totalPendingQty.toLocaleString()} ({register.totalPendingMt.toFixed(1)} MT)
                </span>
              </div>
              <div className="grid grid-cols-2 sm:grid-cols-5 gap-2.5">
                {register.ageingSummary.map((b) => {
                  const isOverdue = b.bucketId === '7_PLUS' && b.pendingQty > 0;
                  const isMid = b.bucketId === '4_7' && b.pendingQty > 0;
                  return (
                    <button
                      key={b.bucketId}
                      type="button"
                      disabled={b.pendingQty <= 0}
                      onClick={() => {
                        setStatusFilter('PENDING');
                        setAgeingFilter(b.bucketId);
                        setSubTab('details');
                      }}
                      className={`text-left border rounded-md px-3 py-2.5 transition-colors disabled:opacity-50 disabled:cursor-default ${
                        isOverdue
                          ? 'border-red-200 bg-red-50/70 hover:bg-red-50'
                          : isMid
                          ? 'border-amber-200 bg-amber-50/70 hover:bg-amber-50'
                          : 'border-slate-200 bg-slate-50/70 hover:bg-slate-100'
                      }`}
                    >
                      <div className="text-[11px] font-semibold text-slate-700">{b.label}</div>
                      <div
                        className={`text-base font-bold font-mono-num mt-0.5 ${
                          isOverdue
                            ? 'text-red-700'
                            : isMid
                            ? 'text-amber-700'
                            : 'text-slate-900'
                        }`}
                      >
                        {b.pendingQty.toLocaleString()}
                      </div>
                      <div className="text-[11px] font-mono-num text-slate-500 mt-0.5">
                        {b.pendingMt.toFixed(1)} MT · {b.orderCount} SOs
                      </div>
                    </button>
                  );
                })}
              </div>
            </div>
          )}

          {/* Route Starvation Detector */}
          {starvationRows.length > 0 && (
            <div className="lg:col-span-2 bg-white border border-slate-200 rounded-lg p-4 space-y-3">
              <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-200 pb-2">
                <h2 className="text-xs font-semibold uppercase tracking-wide text-slate-800 flex items-center gap-1.5">
                  <AlertTriangle className="w-3.5 h-3.5 text-amber-600" />
                  Route Starvation Detector (Sabse Zyada Din Se Pending Routes)
                </h2>
                <span className="text-[11px] text-slate-500">
                  {starvationRows.length} route(s) awaiting truck dispatch
                </span>
              </div>
              <div className="overflow-x-auto max-h-[260px]">
                <table className="w-full border-collapse text-xs">
                  <thead className="sticky top-0 bg-slate-100 text-slate-700 border-b border-slate-200">
                    <tr>
                      <th className="px-3 py-2 text-left font-semibold">Route</th>
                      <th className="px-3 py-2 text-right font-semibold">Pending Bags</th>
                      <th className="px-3 py-2 text-right font-semibold">Pending MT</th>
                      <th className="px-3 py-2 text-right font-semibold">Dealers</th>
                      <th className="px-3 py-2 text-left font-semibold">Last Dispatch</th>
                      <th className="px-3 py-2 text-right font-semibold">Action</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-200">
                    {starvationRows.slice(0, 12).map((row) => {
                      const urgent = row.daysSinceDispatch === null || row.daysSinceDispatch >= 4;
                      return (
                        <tr key={row.route} className={urgent ? 'bg-amber-50/40' : 'hover:bg-slate-50'}>
                          <td className="px-3 py-2 font-mono-num font-bold text-slate-900">
                            {row.route}
                          </td>
                          <td className="px-3 py-2 text-right font-mono-num font-semibold text-amber-800">
                            {row.pendingQty.toLocaleString()}
                          </td>
                          <td className="px-3 py-2 text-right font-mono-num font-semibold text-slate-800">
                            {row.pendingMt.toFixed(2)} MT
                          </td>
                          <td className="px-3 py-2 text-right font-mono-num text-slate-600">
                            {row.partyCount}
                          </td>
                          <td className="px-3 py-2 font-mono-num">
                            {row.daysSinceDispatch === null ? (
                              <span className="text-red-700 font-semibold">Never Dispatched</span>
                            ) : (
                              <span className={urgent ? 'text-amber-800 font-semibold' : 'text-slate-600'}>
                                {row.daysSinceDispatch}d ago ({row.lastDispatchIso})
                              </span>
                            )}
                          </td>
                          <td className="px-3 py-2 text-right">
                            <button
                              type="button"
                              onClick={() => {
                                if (onPlanRoute) {
                                  onPlanRoute(row.route);
                                } else {
                                  setRouteFilter(row.route);
                                  setStatusFilter('PENDING');
                                  setSubTab('details');
                                }
                              }}
                              className="px-2.5 py-1 text-[11px] font-semibold text-blue-700 bg-blue-50 border border-blue-200 hover:bg-blue-100 rounded"
                            >
                              Plan Route →
                            </button>
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            </div>
          )}

          {/* Actual Order Date vs Dispatch Date Trend */}
          <div className="lg:col-span-2 bg-white border border-slate-200 rounded-lg overflow-hidden">
            <div className="px-4 py-2.5 bg-slate-50 border-b border-slate-200">
              <h2 className="text-xs font-semibold uppercase tracking-wide text-slate-800">
                Daily Order Date vs Dispatch Date Comparison ({register.dateTrends.length} Dates)
              </h2>
            </div>
            <div className="overflow-x-auto">
              <table className="w-full border-collapse text-xs">
                <thead>
                  <tr className="bg-slate-100 text-slate-700 border-b border-slate-200">
                    <th className="px-3 py-2 text-left font-semibold">Date (YYYY-MM-DD)</th>
                    <th className="px-3 py-2 text-right font-semibold">
                      Orders Created (By Order Date)
                    </th>
                    <th className="px-3 py-2 text-right font-semibold text-emerald-700">
                      Dispatched / Planned Qty (By Dispatch Date)
                    </th>
                    <th className="px-3 py-2 text-right font-semibold">Dispatched MT</th>
                    <th className="px-3 py-2 text-right font-semibold">Vehicles Dispatched</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-200">
                  {register.dateTrends.map((t) => (
                    <tr key={t.date} className="hover:bg-slate-50">
                      <td className="px-3 py-2 font-mono-num font-semibold text-slate-900">
                        {t.date}
                      </td>
                      <td className="px-3 py-2 text-right font-mono-num text-slate-700">
                        {t.ordersCreatedQty.toLocaleString()}
                      </td>
                      <td className="px-3 py-2 text-right font-mono-num font-bold text-emerald-700">
                        {t.dispatchedQty.toLocaleString()}
                      </td>
                      <td className="px-3 py-2 text-right font-mono-num text-slate-700">
                        {t.dispatchedMt.toFixed(2)}
                      </td>
                      <td className="px-3 py-2 text-right font-mono-num text-slate-700">
                        {t.vehicleCount}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>

          {/* Vehicle-Wise Freight Rate & Dispatch Cost Register */}
          {vehicleFreightRows.length > 0 && (
            <div className="lg:col-span-2 bg-white border border-slate-200 rounded-lg overflow-hidden">
              <div className="px-4 py-2.5 bg-slate-50 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2">
                <h2 className="text-xs font-semibold uppercase tracking-wide text-slate-800">
                  Gaadi-Wise Dispatch &amp; Freight Rate Breakdown ({vehicleFreightRows.length} Demands)
                </h2>
                <span className="text-xs font-mono-num font-semibold text-emerald-800">
                  Total Billed Freight: ₹{freightSummary.totalFreight.toLocaleString()}
                </span>
              </div>
              <div className="overflow-x-auto max-h-[290px]">
                <table className="w-full border-collapse text-xs">
                  <thead className="sticky top-0 bg-slate-100 text-slate-700 border-b border-slate-200">
                    <tr>
                      <th className="px-3 py-2 text-left font-semibold">Demand / Date</th>
                      <th className="px-3 py-2 text-left font-semibold">Gaadi No · Colour</th>
                      <th className="px-3 py-2 text-left font-semibold">Route</th>
                      <th className="px-3 py-2 text-left font-semibold">Transporter</th>
                      <th className="px-3 py-2 text-right font-semibold">Bags</th>
                      <th className="px-3 py-2 text-right font-semibold">Est. MT</th>
                      <th className="px-3 py-2 text-right font-semibold">Rate Entered</th>
                      <th className="px-3 py-2 text-right font-semibold">Freight ₹</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-200">
                    {vehicleFreightRows.map((vr) => (
                      <tr key={vr.demandId} className="hover:bg-slate-50">
                        <td className="px-3 py-2 font-mono-num whitespace-nowrap">
                          <button
                            type="button"
                            onClick={() => onLoadDemand(vr.demandId)}
                            className="font-semibold text-blue-700 hover:underline"
                          >
                            {vr.demandId}
                          </button>
                          <span className="text-[10px] text-slate-500 ml-1.5">
                            {formatDisplayDateTime(vr.dateTime)}
                          </span>
                        </td>
                        <td className="px-3 py-2 font-mono-num font-semibold text-slate-900 whitespace-nowrap">
                          {vr.vehicleNo}{' '}
                          <span className="text-slate-500 font-normal">({vr.colorCode})</span>
                        </td>
                        <td className="px-3 py-2 font-mono-num text-slate-700">{vr.route}</td>
                        <td className="px-3 py-2 text-slate-700">{vr.transporterName || '—'}</td>
                        <td className="px-3 py-2 text-right font-mono-num font-semibold">
                          {vr.bags.toLocaleString()}
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num">{vr.mt.toFixed(2)}</td>
                        <td className="px-3 py-2 text-right font-mono-num text-indigo-800 font-semibold whitespace-nowrap">
                          {vr.rateLabel}
                        </td>
                        <td className="px-3 py-2 text-right font-mono-num font-bold text-emerald-800 whitespace-nowrap">
                          {vr.freightAmount > 0 ? `₹${vr.freightAmount.toLocaleString()}` : '—'}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          )}
        </div>
      )}

      {/* SUB-TAB 2: ROUTE & DISTRIBUTION SUMMARY TABLES */}
      {subTab === 'summary' && (
        <div className="space-y-4">
          <SummaryGroupTable
            title="1. Route-Wise Dispatch vs Pending Summary"
            showRouteCol
            showDistCol={false}
            rows={register.routeSummary}
          />
          <SummaryGroupTable
            title="2. Distribution Channel-Wise Dispatch vs Pending Summary"
            showRouteCol={false}
            showDistCol
            rows={register.distributionSummary}
          />
          <SummaryGroupTable
            title="3. Route × Distribution Breakdown"
            showRouteCol
            showDistCol
            rows={register.routeDistributionSummary}
          />
        </div>
      )}

      {/* SUB-TAB 3: DETAILS SHEET (PENDING VS DISPATCHED + ORDER DATE VS DISPATCH DATE) */}
      {subTab === 'details' && (
        <div className="space-y-3">
          <div className="no-print bg-white border border-slate-200 rounded-lg px-4 py-3 space-y-2.5">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="text-xs text-slate-600">
                Showing <strong className="font-mono-num text-slate-900">{filteredDetails.length}</strong> lines ·{' '}
                Order Qty: <strong className="font-mono-num text-slate-900">{filteredTotals.ord.toLocaleString()}</strong> ·{' '}
                Dispatched: <strong className="font-mono-num text-emerald-700">{filteredTotals.disp.toLocaleString()}</strong> ·{' '}
                Pending: <strong className="font-mono-num text-amber-700">{filteredTotals.pend.toLocaleString()}</strong>
              </div>
              <div className="flex flex-wrap items-center gap-2">
                <QuickCopyButton
                  getText={() => uniqueDrCodes.join('\n')}
                  label={`Copy DRs (${uniqueDrCodes.length})`}
                  copiedLabel="DRs Copied"
                  toastLabel="Register DR Codes"
                  disabled={uniqueDrCodes.length === 0}
                  tone="blue"
                />
                <QuickCopyButton
                  getText={() => uniqueSalesOrders.join('\n')}
                  label={`Copy SOs (${uniqueSalesOrders.length})`}
                  copiedLabel="SOs Copied"
                  toastLabel="Register Sales Orders"
                  disabled={uniqueSalesOrders.length === 0}
                  tone="amber"
                />
                <QuickCopyButton
                  getText={() => {
                    const hdr = [
                      'SR',
                      'Status',
                      'Route',
                      'Distribution',
                      'Order Date',
                      'Dispatch Date',
                      'TAT Days',
                      'Vehicle No',
                      'Colour',
                      'Demand ID',
                      'SAP OBD',
                      'DR Code',
                      'AG No',
                      'Sales Order',
                      'Party Name',
                      'Material',
                      'Description',
                      'Order Qty',
                      'Dispatched Qty',
                      'Pending Qty',
                    ].join('\t');
                    const body = filteredDetails
                      .map((d, i) =>
                        [
                          i + 1,
                          d.registerStatus,
                          d.route,
                          d.distributionLabel,
                          d.orderDate || '-',
                          d.dispatchDate || '-',
                          d.tatDays !== null ? d.tatDays : '-',
                          d.vehicleNo,
                          d.colorCode,
                          d.demandId,
                          d.sapObdNo,
                          d.drCode,
                          d.agNo,
                          d.salesOrder,
                          d.partyName,
                          d.materialCode,
                          d.productDescription,
                          d.orderQty,
                          d.dispatchedQty,
                          d.pendingQty,
                        ].join('\t')
                      )
                      .join('\n');
                    return `${hdr}\n${body}`;
                  }}
                  label="Copy TSV"
                  copiedLabel="Copied TSV"
                  toastLabel="Dispatch Register Details (TSV)"
                />
              </div>
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <div className="relative flex-1 min-w-[200px] max-w-xs">
                <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
                <input
                  type="text"
                  value={search}
                  onChange={(e) => setSearch(e.target.value)}
                  placeholder="Search Gaadi, DR, SO, Party, OBD..."
                  className="w-full pl-8 pr-3 py-1.5 text-xs border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
                />
              </div>

              <select
                aria-label="Filter status"
                value={statusFilter}
                onChange={(e) => {
                  const next = e.target.value as 'ALL' | RegisterLineStatus;
                  setStatusFilter(next);
                  if (next !== 'PENDING' && next !== 'ALL') setAgeingFilter('ALL');
                }}
                className="px-2.5 py-1.5 text-xs border border-slate-300 rounded-md bg-white text-slate-700"
              >
                <option value="ALL">All Statuses</option>
                <option value="PENDING">Pending Orders Only</option>
                <option value="PLANNED">Planned Only</option>
                <option value="DISPATCHED">Dispatched / Punched Only</option>
              </select>

              <select
                aria-label="Filter pending ageing"
                value={ageingFilter}
                onChange={(e) => {
                  const next = e.target.value as 'ALL' | AgeingBucketId;
                  setAgeingFilter(next);
                  if (next !== 'ALL') setStatusFilter('PENDING');
                }}
                className="px-2.5 py-1.5 text-xs border border-slate-300 rounded-md bg-white text-slate-700"
              >
                <option value="ALL">All Ages</option>
                <option value="0_1">Pending: 0-1 Days</option>
                <option value="2_3">Pending: 2-3 Days</option>
                <option value="4_7">Pending: 4-7 Days</option>
                <option value="7_PLUS">Pending: 7+ Days Overdue</option>
                <option value="NO_DATE">Pending: No Order Date</option>
              </select>

              <select
                aria-label="Filter route"
                value={routeFilter}
                onChange={(e) => setRouteFilter(e.target.value)}
                className="px-2.5 py-1.5 text-xs border border-slate-300 rounded-md bg-white text-slate-700"
              >
                <option value="ALL">All Routes ({routes.length})</option>
                {routes.map((rt) => (
                  <option key={rt} value={rt}>
                    Route {rt}
                  </option>
                ))}
              </select>

              <select
                aria-label="Filter distribution"
                value={distFilter}
                onChange={(e) => setDistFilter(e.target.value)}
                className="px-2.5 py-1.5 text-xs border border-slate-300 rounded-md bg-white text-slate-700"
              >
                <option value="ALL">All Distributions</option>
                {distributions.map((dist) => (
                  <option key={dist} value={dist}>
                    {dist}
                  </option>
                ))}
              </select>

              <div className="inline-flex items-center gap-1.5 text-xs text-slate-600">
                <span>From:</span>
                <input
                  type="date"
                  value={fromDate}
                  onChange={(e) => setFromDate(e.target.value)}
                  className="px-2 py-1 text-xs border border-slate-300 rounded-md bg-white font-mono-num"
                />
                <span>To:</span>
                <input
                  type="date"
                  value={toDate}
                  onChange={(e) => setToDate(e.target.value)}
                  className="px-2 py-1 text-xs border border-slate-300 rounded-md bg-white font-mono-num"
                />
              </div>
            </div>
          </div>

          <div className="print-bw bg-white border border-slate-200 rounded-lg overflow-x-auto">
            <table className="w-full border-collapse text-xs">
              <thead>
                <tr className="bg-[#0F766E] text-white">
                  <th className="px-2.5 py-2.5 text-center font-semibold border-r border-white/15">SR</th>
                  <th className="px-2.5 py-2.5 text-left font-semibold border-r border-white/15 whitespace-nowrap">
                    Status
                  </th>
                  <th className="px-2 py-2.5 text-center font-semibold border-r border-white/15">Route</th>
                  <th className="px-2.5 py-2.5 text-left font-semibold border-r border-white/15 whitespace-nowrap">
                    Distribution
                  </th>
                  <th className="px-2.5 py-2.5 text-left font-semibold border-r border-white/15 whitespace-nowrap">
                    Order Date
                  </th>
                  <th className="px-2.5 py-2.5 text-left font-semibold border-r border-white/15 whitespace-nowrap">
                    Dispatch Date
                  </th>
                  <th className="px-2 py-2.5 text-right font-semibold border-r border-white/15 whitespace-nowrap">
                    TAT / Age
                  </th>
                  <th className="px-2.5 py-2.5 text-left font-semibold border-r border-white/15 whitespace-nowrap">
                    Vehicle No
                  </th>
                  <th className="px-2.5 py-2.5 text-left font-semibold border-r border-white/15 whitespace-nowrap">
                    Demand / CLR
                  </th>
                  <th className="px-2.5 py-2.5 text-left font-semibold border-r border-white/15 whitespace-nowrap">
                    SAP OBD
                  </th>
                  <th className="px-2.5 py-2.5 text-left font-semibold border-r border-white/15 whitespace-nowrap">
                    DR Code
                  </th>
                  <th className="px-2 py-2.5 text-center font-semibold border-r border-white/15">AG</th>
                  <th className="px-2.5 py-2.5 text-left font-semibold border-r border-white/15 whitespace-nowrap">
                    Sales Order
                  </th>
                  <th className="px-2.5 py-2.5 text-left font-semibold border-r border-white/15 min-w-[180px]">
                    Party Name
                  </th>
                  <th className="px-2.5 py-2.5 text-left font-semibold border-r border-white/15 whitespace-nowrap">
                    Material
                  </th>
                  <th className="px-2.5 py-2.5 text-left font-semibold border-r border-white/15 min-w-[175px]">
                    Description
                  </th>
                  <th className="px-2.5 py-2.5 text-right font-semibold border-r border-white/15 whitespace-nowrap">
                    Order Qty
                  </th>
                  <th className="px-2.5 py-2.5 text-right font-semibold border-r border-white/15 whitespace-nowrap">
                    Dispatched
                  </th>
                  <th className="px-2.5 py-2.5 text-right font-semibold whitespace-nowrap">
                    Pending
                  </th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200">
                {renderedDetails.map((d, idx) => {
                  const rowNumber = showAllDetails
                    ? idx + 1
                    : (safeDetailsPage - 1) * DETAILS_PAGE_SIZE + idx + 1;
                  return (
                  <tr
                    key={`${d.registerStatus}_${d.demandId}_${d.salesOrder}_${d.materialCode}_${rowNumber}`}
                    className={
                      d.registerStatus === 'PENDING'
                        ? 'bg-amber-50/40 hover:bg-amber-50/70'
                        : 'hover:bg-slate-50'
                    }
                  >
                    <td className="px-2.5 py-1.5 text-center font-mono-num text-slate-500 border-r border-slate-200">
                      {rowNumber}
                    </td>
                    <td className="px-2.5 py-1.5 whitespace-nowrap font-semibold border-r border-slate-200">
                      <span
                        className={
                          d.registerStatus === 'DISPATCHED'
                            ? 'text-emerald-700'
                            : d.registerStatus === 'PLANNED'
                            ? 'text-blue-700'
                            : 'text-amber-700'
                        }
                      >
                        {d.registerStatus}
                      </span>
                    </td>
                    <td className="px-2 py-1.5 text-center font-mono-num font-medium border-r border-slate-200">
                      {d.route}
                    </td>
                    <td className="px-2.5 py-1.5 whitespace-nowrap text-slate-700 border-r border-slate-200">
                      {d.distributionLabel}
                    </td>
                    <td className="px-2.5 py-1.5 font-mono-num text-slate-600 border-r border-slate-200 whitespace-nowrap">
                      {d.orderDate || '—'}
                    </td>
                    <td className="px-2.5 py-1.5 font-mono-num text-slate-800 border-r border-slate-200 whitespace-nowrap">
                      {d.dispatchDate || '—'}
                    </td>
                    <td className="px-2 py-1.5 text-right font-mono-num border-r border-slate-200 whitespace-nowrap">
                      {d.tatDays !== null ? `${d.tatDays}d` : '—'}
                    </td>
                    <td className="px-2.5 py-1.5 font-mono-num font-semibold text-slate-900 border-r border-slate-200 whitespace-nowrap">
                      {d.vehicleNo}
                    </td>
                    <td className="px-2.5 py-1.5 font-mono-num border-r border-slate-200 whitespace-nowrap">
                      {d.demandId ? (
                        <button
                          type="button"
                          onClick={() => onLoadDemand(d.demandId)}
                          className="text-blue-700 hover:underline font-medium"
                        >
                          {d.colorCode} · {d.demandId}
                        </button>
                      ) : (
                        '—'
                      )}
                    </td>
                    <td className="px-2.5 py-1.5 font-mono-num border-r border-slate-200 whitespace-nowrap">
                      <CopyableValue value={d.sapObdNo} label="SAP OBD" nowrap />
                    </td>
                    <td className="px-2.5 py-1.5 font-mono-num border-r border-slate-200 whitespace-nowrap">
                      <CopyableValue value={d.drCode} label="DR Code" nowrap />
                    </td>
                    <td className="px-2 py-1.5 text-center font-mono-num font-semibold border-r border-slate-200">
                      {d.agNo || '—'}
                    </td>
                    <td className="px-2.5 py-1.5 font-mono-num border-r border-slate-200 whitespace-nowrap">
                      <CopyableValue value={d.salesOrder} label="Sales Order" nowrap />
                    </td>
                    <td className="px-2.5 py-1.5 text-slate-800 border-r border-slate-200">
                      {d.partyName}
                    </td>
                    <td className="px-2.5 py-1.5 font-mono-num text-slate-600 border-r border-slate-200 whitespace-nowrap">
                      {d.materialCode}
                    </td>
                    <td className="px-2.5 py-1.5 text-slate-800 border-r border-slate-200 whitespace-normal leading-snug">
                      {d.productDescription}
                    </td>
                    <td className="px-2.5 py-1.5 text-right font-mono-num border-r border-slate-200 font-semibold">
                      {d.orderQty}
                    </td>
                    <td className="px-2.5 py-1.5 text-right font-mono-num border-r border-slate-200 font-bold text-emerald-700">
                      {d.dispatchedQty}
                    </td>
                    <td
                      className={`px-2.5 py-1.5 text-right font-mono-num font-bold ${
                        d.pendingQty > 0 ? 'text-amber-700' : 'text-slate-400'
                      }`}
                    >
                      {d.pendingQty}
                    </td>
                  </tr>
                  );
                })}
                <tr className="bg-slate-100 font-bold border-t-2 border-slate-300 text-slate-900">
                  <td colSpan={16} className="px-3 py-2 text-right uppercase tracking-wide border-r border-slate-200">
                    FILTERED TOTALS
                  </td>
                  <td className="px-2.5 py-2 text-right font-mono-num border-r border-slate-200">
                    {filteredTotals.ord}
                  </td>
                  <td className="px-2.5 py-2 text-right font-mono-num text-emerald-700 border-r border-slate-200">
                    {filteredTotals.disp}
                  </td>
                  <td className="px-2.5 py-2 text-right font-mono-num text-amber-700">
                    {filteredTotals.pend}
                  </td>
                </tr>
              </tbody>
            </table>
          </div>
          {filteredDetails.length > DETAILS_PAGE_SIZE && (
            <div className="no-print bg-white border border-slate-200 rounded-lg px-4 py-2 flex flex-wrap items-center justify-between gap-2 text-xs text-slate-600">
              <span>
                Showing{' '}
                <strong className="font-mono-num text-slate-900">
                  {showAllDetails
                    ? `1-${filteredDetails.length}`
                    : `${(safeDetailsPage - 1) * DETAILS_PAGE_SIZE + 1}-${Math.min(
                        safeDetailsPage * DETAILS_PAGE_SIZE,
                        filteredDetails.length
                      )}`}
                </strong>{' '}
                of <strong className="font-mono-num text-slate-900">{filteredDetails.length}</strong> lines
              </span>
              <div className="flex items-center gap-1.5">
                {!showAllDetails && (
                  <>
                    <button
                      type="button"
                      disabled={safeDetailsPage <= 1}
                      onClick={() => setDetailsPage((p) => Math.max(1, p - 1))}
                      className="px-2.5 py-1 border border-slate-300 rounded bg-white hover:bg-slate-50 disabled:opacity-40"
                    >
                      Prev
                    </button>
                    <span className="px-2 font-mono-num">
                      Page {safeDetailsPage} / {totalDetailsPages}
                    </span>
                    <button
                      type="button"
                      disabled={safeDetailsPage >= totalDetailsPages}
                      onClick={() => setDetailsPage((p) => Math.min(totalDetailsPages, p + 1))}
                      className="px-2.5 py-1 border border-slate-300 rounded bg-white hover:bg-slate-50 disabled:opacity-40"
                    >
                      Next
                    </button>
                  </>
                )}
                <button
                  type="button"
                  onClick={() => setShowAllDetails((prev) => !prev)}
                  className="px-2.5 py-1 border border-slate-300 rounded bg-slate-50 hover:bg-slate-100 font-medium text-slate-700"
                >
                  {showAllDetails ? 'Paginate (100/page)' : `Show All (${filteredDetails.length})`}
                </button>
              </div>
            </div>
          )}
        </div>
      )}
    </div>
  );
});
