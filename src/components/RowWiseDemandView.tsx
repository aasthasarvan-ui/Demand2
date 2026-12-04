import React, { useDeferredValue, useEffect, useMemo, useState } from 'react';
import {
  Check,
  Copy,
  FileSpreadsheet,
  MessageSquareText,
  Printer,
  Search,
} from 'lucide-react';
import { ArchiveRecord, DemandMatrixData, RowWiseDemandLine } from '../types/demand';
import { copyTextToClipboard, uniqueNonEmpty } from '../utils/clipboard';
import { getDemandColorTheme } from '../utils/colorEngine';
import {
  buildRowWiseLinesFromArchive,
  buildRowWiseLinesFromMatrix,
  formatDispatchChannelLabel,
  formatDisplayDateTime,
} from '../utils/demandEngine';
import { CopyableValue, QuickCopyButton } from './CopyableValue';

interface RowWiseDemandViewProps {
  currentMatrix: DemandMatrixData | null;
  archive: ArchiveRecord[];
  onExportRowWiseExcel: (lines: RowWiseDemandLine[], label: string) => void;
  onExportWorkbook: () => void;
  onLoadDemand: (demandId: string) => void;
  onGoToQuickInput: () => void;
}

export const RowWiseDemandView: React.FC<RowWiseDemandViewProps> = ({
  currentMatrix,
  archive,
  onExportRowWiseExcel,
  onExportWorkbook,
  onLoadDemand,
  onGoToQuickInput,
}) => {
  const [scope, setScope] = useState<'current' | 'all'>(() =>
    currentMatrix ? 'current' : 'all'
  );
  const [vehicleFilter, setVehicleFilter] = useState('ALL');
  const [routeFilter, setRouteFilter] = useState('ALL');
  const [search, setSearch] = useState('');
  const deferredSearch = useDeferredValue(search);
  const [page, setPage] = useState(1);
  const [showAllRows, setShowAllRows] = useState(false);
  const [copiedTsv, setCopiedTsv] = useState(false);
  const [copiedSlip, setCopiedSlip] = useState(false);

  useEffect(() => {
    setPage(1);
  }, [scope, vehicleFilter, routeFilter, deferredSearch]);

  const currentLines = useMemo(
    () => buildRowWiseLinesFromMatrix(currentMatrix, archive),
    [currentMatrix, archive]
  );
  const allLines = useMemo(() => buildRowWiseLinesFromArchive(archive), [archive]);

  const effectiveScope = scope === 'current' && currentLines.length === 0 && allLines.length > 0 ? 'all' : scope;
  const baseLines = effectiveScope === 'current' ? currentLines : allLines;

  const vehicles = useMemo(() => {
    const s = new Set<string>();
    baseLines.forEach((l) => {
      if (l.vehicleNo) s.add(l.vehicleNo);
    });
    return Array.from(s).sort();
  }, [baseLines]);

  const routes = useMemo(() => {
    const s = new Set<string>();
    baseLines.forEach((l) => {
      if (l.route) s.add(l.route);
    });
    return Array.from(s).sort();
  }, [baseLines]);

  const filtered = useMemo(() => {
    const q = deferredSearch.trim().toLowerCase();
    return baseLines.filter((l) => {
      if (vehicleFilter !== 'ALL' && l.vehicleNo !== vehicleFilter) return false;
      if (routeFilter !== 'ALL' && l.route !== routeFilter) return false;
      if (!q) return true;
      return (
        l.demandId.toLowerCase().includes(q) ||
        l.colorCode.toLowerCase().includes(q) ||
        l.vehicleNo.toLowerCase().includes(q) ||
        l.agNo.toLowerCase().includes(q) ||
        l.drCode.toLowerCase().includes(q) ||
        l.salesOrder.toLowerCase().includes(q) ||
        l.partyName.toLowerCase().includes(q) ||
        l.materialCode.toLowerCase().includes(q) ||
        l.productDescription.toLowerCase().includes(q) ||
        (l.posCode || '').toLowerCase().includes(q) ||
        (l.channel || '').toLowerCase().includes(q) ||
        l.sapObdNo.toLowerCase().includes(q)
      );
    });
  }, [baseLines, vehicleFilter, routeFilter, deferredSearch]);

  const PAGE_SIZE = 100;
  const totalPages = Math.max(1, Math.ceil(filtered.length / PAGE_SIZE));
  const safePage = Math.min(page, totalPages);
  const renderedLines = useMemo(
    () =>
      showAllRows || filtered.length <= PAGE_SIZE
        ? filtered
        : filtered.slice((safePage - 1) * PAGE_SIZE, safePage * PAGE_SIZE),
    [filtered, showAllRows, safePage]
  );

  const { totalQty, materialSummary } = useMemo(() => {
    let sum = 0;
    const matMap = new Map<string, { code: string; desc: string; qty: number }>();
    for (const l of filtered) {
      sum += l.qty;
      const k = `${l.materialCode}||${l.productDescription}`;
      const prev = matMap.get(k);
      if (prev) prev.qty += l.qty;
      else matMap.set(k, { code: l.materialCode, desc: l.productDescription, qty: l.qty });
    }
    return {
      totalQty: sum,
      materialSummary: Array.from(matMap.values()).sort((a, b) => b.qty - a.qty),
    };
  }, [filtered]);

  const uniqueSalesOrders = useMemo(
    () => uniqueNonEmpty(filtered.map((l) => l.salesOrder)),
    [filtered]
  );

  const uniqueDrCodes = useMemo(
    () => uniqueNonEmpty(filtered.map((l) => l.drCode)),
    [filtered]
  );

  const handleCopyTsv = async () => {
    const header = [
      'SR',
      'Colour Code',
      'Demand ID',
      'Date Time',
      'Vehicle No',
      'Route',
      'AG No',
      'DR Code',
      'Sales Order',
      'Farmer / Party Name',
      'Material Code',
      'Product Description',
      'Dispatch Qty',
      'Status',
      'Channel / Market',
      'POS Code',
      'SAP OBD',
    ].join('\t');
    const body = filtered
      .map((l, idx) =>
        [
          idx + 1,
          l.colorCode,
          l.demandId,
          formatDisplayDateTime(l.dateTime),
          l.vehicleNo,
          l.route,
          l.agNo,
          l.drCode,
          l.salesOrder,
          l.partyName,
          l.materialCode,
          l.productDescription,
          l.qty,
          l.isManual ? `${l.status} (Manual)` : l.status,
          formatDispatchChannelLabel(l.channel, l.posCode),
          l.posCode || '',
          l.sapObdNo,
        ].join('\t')
      )
      .join('\n');
    const ok = await copyTextToClipboard(`${header}\n${body}`, 'Row-Wise Table (TSV)');
    if (ok) {
      setCopiedTsv(true);
      setTimeout(() => setCopiedTsv(false), 1800);
    }
  };

  const handleCopySlip = async () => {
    const headerTitle =
      effectiveScope === 'current' && currentMatrix
        ? `*ROW-WISE DISPATCH SLIP — ${currentMatrix.vehicleNo} (${currentMatrix.colorCode})*`
        : `*ROW-WISE DISPATCH SUMMARY (${filtered.length} Lines)*`;
    const linesOut = [headerTitle, '----------------------------------------'];
    filtered.forEach((l, idx) => {
      const agTag = l.agNo ? `AG ${l.agNo}` : l.drCode;
      const chanTag =
        (l.channel && l.channel !== 'STANDARD') || l.posCode
          ? ` [${formatDispatchChannelLabel(l.channel, l.posCode)}]`
          : '';
      linesOut.push(
        `${idx + 1}. [${l.vehicleNo}]${chanTag} ${agTag} ${l.partyName} | SO ${l.salesOrder} | ${l.productDescription} (${l.materialCode}) — Qty: ${l.qty}`
      );
    });
    linesOut.push('----------------------------------------');
    linesOut.push('*MATERIAL TOTALS:*');
    materialSummary.forEach((m) => {
      linesOut.push(`• ${m.desc} (${m.code}): ${m.qty}`);
    });
    linesOut.push(`*GRAND TOTAL QTY: ${totalQty}*`);
    const ok = await copyTextToClipboard(linesOut.join('\n'), 'Row-Wise WhatsApp Slip');
    if (ok) {
      setCopiedSlip(true);
      setTimeout(() => setCopiedSlip(false), 1800);
    }
  };

  if (currentLines.length === 0 && allLines.length === 0) {
    return (
      <div className="bg-white border border-slate-200 rounded-lg p-12 text-center">
        <h2 className="text-lg font-semibold text-slate-900">Row-Wise Demand Sheet Is Empty</h2>
        <p className="text-sm text-slate-500 mt-1.5 max-w-md mx-auto">
          Generate a vehicle demand in Quick Input to automatically populate both the Matrix view
          and this colour-coded Row-Wise Demand sheet.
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
      {/* Header & Controls Bar */}
      <div className="no-print bg-white border border-slate-200 rounded-lg px-4 py-3 space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div>
            <h1 className="text-base font-semibold text-slate-900">
              Row-Wise Demand (Demand_Row_Wise)
            </h1>
            <p className="text-xs text-slate-500 mt-0.5">
              {filtered.length} row-wise lines shown · Total Dispatch Qty:{' '}
              <strong className="font-mono-num text-slate-800">{totalQty.toLocaleString()}</strong>
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            {/* Scope Toggle: Current Demand vs All Demands */}
            <div className="flex items-center gap-1 p-1 bg-slate-100 rounded-md">
              <button
                type="button"
                disabled={currentLines.length === 0}
                onClick={() => {
                  setScope('current');
                  setVehicleFilter('ALL');
                  setRouteFilter('ALL');
                }}
                className={`px-2.5 py-1 text-xs font-medium rounded transition-colors whitespace-nowrap disabled:opacity-40 ${
                  effectiveScope === 'current'
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Current Demand ({currentLines.length})
              </button>
              <button
                type="button"
                disabled={allLines.length === 0}
                onClick={() => {
                  setScope('all');
                  setVehicleFilter('ALL');
                  setRouteFilter('ALL');
                }}
                className={`px-2.5 py-1 text-xs font-medium rounded transition-colors whitespace-nowrap disabled:opacity-40 ${
                  effectiveScope === 'all'
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                All Demands ({allLines.length})
              </button>
            </div>

            <QuickCopyButton
              getText={() => uniqueSalesOrders.join('\n')}
              label={`Copy SOs (${uniqueSalesOrders.length})`}
              copiedLabel={`Copied ${uniqueSalesOrders.length} SOs`}
              toastLabel={`Sales Orders (${uniqueSalesOrders.length})`}
              title="Copy all filtered unique Sales Orders (1 per line for SAP VL10B)"
              disabled={uniqueSalesOrders.length === 0}
              tone="amber"
            />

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
              onClick={handleCopyTsv}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md transition-colors whitespace-nowrap"
            >
              {copiedTsv ? (
                <Check className="w-3.5 h-3.5 text-emerald-600" />
              ) : (
                <Copy className="w-3.5 h-3.5" />
              )}
              {copiedTsv ? 'Copied TSV' : 'Copy Rows'}
            </button>

            <button
              type="button"
              onClick={handleCopySlip}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md transition-colors whitespace-nowrap"
            >
              {copiedSlip ? (
                <Check className="w-3.5 h-3.5 text-emerald-600" />
              ) : (
                <MessageSquareText className="w-3.5 h-3.5 text-emerald-700" />
              )}
              {copiedSlip ? 'Slip Copied' : 'WhatsApp Slip'}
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
              onClick={() =>
                onExportRowWiseExcel(
                  filtered,
                  effectiveScope === 'current' && currentMatrix
                    ? currentMatrix.demandId
                    : 'All_Demands'
                )
              }
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-teal-700 hover:bg-teal-800 rounded-md transition-colors whitespace-nowrap"
            >
              <FileSpreadsheet className="w-3.5 h-3.5" />
              Row-Wise .xlsx
            </button>

            <button
              type="button"
              onClick={onExportWorkbook}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md transition-colors whitespace-nowrap"
            >
              <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-700" />
              Full Workbook .xlsx
            </button>
          </div>
        </div>

        {/* Filter Row */}
        <div className="flex flex-wrap items-center gap-2 pt-2 border-t border-slate-100">
          <div className="relative flex-1 min-w-[200px] max-w-sm">
            <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
            <input
              type="text"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder="Filter AG, DR, SO, Party, Material, CLR, OBD..."
              className="w-full pl-8 pr-3 py-1.5 text-xs border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
            />
          </div>

          {vehicles.length > 1 && (
            <select
              aria-label="Filter by vehicle"
              value={vehicleFilter}
              onChange={(e) => setVehicleFilter(e.target.value)}
              className="px-2.5 py-1.5 text-xs border border-slate-300 rounded-md bg-white text-slate-700 focus:outline-none focus:ring-2 focus:ring-blue-600"
            >
              <option value="ALL">All Vehicles ({vehicles.length})</option>
              {vehicles.map((v) => (
                <option key={v} value={v}>
                  {v}
                </option>
              ))}
            </select>
          )}

          {routes.length > 1 && (
            <select
              aria-label="Filter by route"
              value={routeFilter}
              onChange={(e) => setRouteFilter(e.target.value)}
              className="px-2.5 py-1.5 text-xs border border-slate-300 rounded-md bg-white text-slate-700 focus:outline-none focus:ring-2 focus:ring-blue-600"
            >
              <option value="ALL">All Routes ({routes.length})</option>
              {routes.map((rt) => (
                <option key={rt} value={rt}>
                  {rt}
                </option>
              ))}
            </select>
          )}
        </div>
      </div>

      {/* Material-Wise Godown Pick Summary Strip */}
      {materialSummary.length > 0 && (
        <div className="bg-white border border-slate-200 rounded-lg px-4 py-2.5">
          <div className="text-[11px] font-semibold uppercase tracking-wide text-slate-500 mb-1.5">
            Material-Wise Load Summary (Godown Pick Totals)
          </div>
          <div className="flex flex-wrap items-center gap-x-5 gap-y-1.5 text-xs">
            {materialSummary.map((m) => (
              <div key={`${m.code}_${m.desc}`} className="inline-flex items-baseline gap-1.5">
                <span className="text-slate-700 font-medium">{m.desc}</span>
                <span className="font-mono-num text-[11px] text-slate-400">({m.code})</span>
                <span className="font-mono-num font-bold text-slate-900">{m.qty}</span>
              </div>
            ))}
          </div>
        </div>
      )}

      {/* High-Density Colour-Coded Row-Wise Table */}
      <div className="print-bw gd-demand-matrix-print bg-white border border-slate-200 rounded-lg overflow-x-auto">
        <table className="w-full border-collapse text-xs">
          <thead>
            <tr className="bg-[#0F766E] text-white">
              <th className="gd-col-sr px-2.5 py-2.5 text-center font-semibold border-r border-white/15">SR</th>
              <th className="px-2.5 py-2.5 text-left font-semibold border-r border-white/15 whitespace-nowrap">
                Colour
              </th>
              <th className="px-2.5 py-2.5 text-left font-semibold border-r border-white/15 whitespace-nowrap">
                Demand ID
              </th>
              <th className="gd-col-veh px-2.5 py-2.5 text-left font-semibold border-r border-white/15 whitespace-nowrap">
                Vehicle No
              </th>
              <th className="gd-col-route px-2 py-2.5 text-center font-semibold border-r border-white/15">
                Route
              </th>
              <th className="gd-col-ag px-2 py-2.5 text-center font-semibold border-r border-white/15">
                AG No
              </th>
              <th className="gd-col-dr px-2.5 py-2.5 text-left font-semibold border-r border-white/15 whitespace-nowrap">
                DR Code
              </th>
              <th className="gd-col-so px-2.5 py-2.5 text-left font-semibold border-r border-white/15 whitespace-nowrap">
                Sales Order
              </th>
              <th className="gd-col-party px-2.5 py-2.5 text-left font-semibold border-r border-white/15 min-w-[215px]">
                Farmer / Party Name
              </th>
              <th className="gd-col-sku-code px-2.5 py-2.5 text-left font-semibold border-r border-white/15 min-w-[120px] whitespace-nowrap">
                Material Code
              </th>
              <th className="gd-col-sku-desc px-2.5 py-2.5 text-left font-semibold border-r border-white/15 min-w-[195px]">
                Product Description
              </th>
              <th className="gd-col-total px-2.5 py-2.5 text-right font-semibold border-r border-white/15 whitespace-nowrap">
                Qty
              </th>
              <th className="px-2.5 py-2.5 text-left font-semibold border-r border-white/15 min-w-[125px] whitespace-nowrap">
                Channel / POS
              </th>
              <th className="px-2.5 py-2.5 text-left font-semibold border-r border-white/15 whitespace-nowrap">
                Status
              </th>
              <th className="px-2.5 py-2.5 text-left font-semibold min-w-[110px] whitespace-nowrap">
                SAP OBD
              </th>
            </tr>
          </thead>
          <tbody>
            {renderedLines.map((line, idx) => {
              const rowNumber = showAllRows ? idx + 1 : (safePage - 1) * PAGE_SIZE + idx + 1;
              const theme = getDemandColorTheme(line.colorCode || 'CLR-001');
              return (
                <tr
                  key={`${line.demandId}_${line.salesOrder}_${line.materialCode}_${rowNumber}`}
                  data-demand-row="true"
                  style={{ backgroundColor: theme.rowFill, color: theme.rowFont }}
                  className="border-b border-slate-300/70"
                >
                  <td className="px-2.5 py-1.5 text-center font-mono-num border-r border-slate-300/70">
                    {rowNumber}
                  </td>
                  <td className="px-2.5 py-1.5 font-mono-num font-semibold border-r border-slate-300/70 whitespace-nowrap">
                    {line.colorCode}
                  </td>
                  <td className="px-2.5 py-1.5 font-mono-num border-r border-slate-300/70 whitespace-nowrap">
                    <button
                      type="button"
                      onClick={() => onLoadDemand(line.demandId)}
                      title="Open this demand in editable Matrix view"
                      className="hover:underline text-left font-medium"
                    >
                      {line.demandId}
                    </button>
                  </td>
                  <td className="px-2.5 py-1.5 font-mono-num font-semibold border-r border-slate-300/70 whitespace-nowrap">
                    <CopyableValue value={line.vehicleNo} label="Vehicle No" nowrap />
                  </td>
                  <td className="px-2 py-1.5 text-center font-mono-num border-r border-slate-300/70">
                    {line.route || '—'}
                  </td>
                  <td className="px-2 py-1.5 text-center font-mono-num font-semibold border-r border-slate-300/70">
                    <CopyableValue value={line.agNo} label="AG No" nowrap />
                  </td>
                  <td className="px-2.5 py-1.5 font-mono-num border-r border-slate-300/70 whitespace-nowrap">
                    <CopyableValue value={line.drCode} label="DR Code" nowrap />
                  </td>
                  <td className="px-2.5 py-1.5 font-mono-num border-r border-slate-300/70 whitespace-nowrap">
                    <CopyableValue
                      value={line.salesOrder}
                      label="Sales Order"
                      iconAlwaysVisible
                      nowrap
                      className="font-mono-num font-semibold"
                    />
                  </td>
                  <td className="px-2.5 py-1.5 font-medium border-r border-slate-300/70">
                    <CopyableValue value={line.partyName} label="Party Name" />
                  </td>
                  <td className="px-2.5 py-1.5 font-mono-num border-r border-slate-300/70 whitespace-nowrap">
                    <CopyableValue value={line.materialCode} label="Material Code" nowrap />
                  </td>
                  <td className="px-2.5 py-1.5 border-r border-slate-300/70 whitespace-normal leading-snug">
                    {line.productDescription}
                  </td>
                  <td className="px-2.5 py-1.5 text-right font-mono-num font-bold border-r border-slate-300/70">
                    {line.qty}
                  </td>
                  <td className="px-2.5 py-1.5 border-r border-slate-300/70 whitespace-nowrap text-[11px] font-medium">
                    <div className="inline-flex items-center gap-1.5">
                      <span>{formatDispatchChannelLabel(line.channel, line.posCode)}</span>
                      {line.isManual && (
                        <span className="px-1 py-0.5 text-[10px] font-bold rounded bg-indigo-100 text-indigo-800">
                          Manual
                        </span>
                      )}
                    </div>
                  </td>
                  <td className="px-2.5 py-1.5 border-r border-slate-300/70 whitespace-nowrap">
                    {line.status}
                  </td>
                  <td className="px-2.5 py-1.5 font-mono-num whitespace-nowrap">
                    <CopyableValue value={line.sapObdNo} label="SAP OBD" nowrap />
                  </td>
                </tr>
              );
            })}
            <tr className="bg-slate-100 font-bold border-t-2 border-slate-400 text-slate-900">
              <td colSpan={11} className="px-3 py-2.5 text-right uppercase tracking-wide border-r border-slate-300">
                TOTAL QTY
              </td>
              <td className="px-2.5 py-2.5 text-right font-mono-num border-r border-slate-300">
                {totalQty}
              </td>
              <td colSpan={3} className="px-2.5 py-2.5" />
            </tr>
          </tbody>
        </table>
      </div>
      {filtered.length > PAGE_SIZE && (
        <div className="no-print bg-white border border-slate-200 rounded-lg px-4 py-2 flex flex-wrap items-center justify-between gap-2 text-xs text-slate-600">
          <span>
            Showing{' '}
            <strong className="font-mono-num text-slate-900">
              {showAllRows
                ? `1-${filtered.length}`
                : `${(safePage - 1) * PAGE_SIZE + 1}-${Math.min(
                    safePage * PAGE_SIZE,
                    filtered.length
                  )}`}
            </strong>{' '}
            of <strong className="font-mono-num text-slate-900">{filtered.length}</strong> lines
          </span>
          <div className="flex items-center gap-1.5">
            {!showAllRows && (
              <>
                <button
                  type="button"
                  disabled={safePage <= 1}
                  onClick={() => setPage((p) => Math.max(1, p - 1))}
                  className="px-2.5 py-1 border border-slate-300 rounded bg-white hover:bg-slate-50 disabled:opacity-40"
                >
                  Prev
                </button>
                <span className="px-2 font-mono-num">
                  Page {safePage} / {totalPages}
                </span>
                <button
                  type="button"
                  disabled={safePage >= totalPages}
                  onClick={() => setPage((p) => Math.min(totalPages, p + 1))}
                  className="px-2.5 py-1 border border-slate-300 rounded bg-white hover:bg-slate-50 disabled:opacity-40"
                >
                  Next
                </button>
              </>
            )}
            <button
              type="button"
              onClick={() => setShowAllRows((prev) => !prev)}
              className="px-2.5 py-1 border border-slate-300 rounded bg-slate-50 hover:bg-slate-100 font-medium text-slate-700"
            >
              {showAllRows ? 'Paginate (100/page)' : `Show All (${filtered.length})`}
            </button>
          </div>
        </div>
      )}
    </div>
  );
};
