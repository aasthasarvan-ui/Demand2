import React, { useDeferredValue, useEffect, useMemo, useState } from 'react';
import {
  Check,
  Copy,
  FileSpreadsheet,
  MessageSquareText,
  Pencil,
  Printer,
  RotateCcw,
  Search,
  Zap,
} from 'lucide-react';
import {
  ArchiveRecord,
  CleanedOrderRow,
  DemandMatrixData,
  PartyRouteMasterEntry,
  RowWiseDemandLine,
} from '../types/demand';
import { copyTextToClipboard, uniqueNonEmpty } from '../utils/clipboard';
import {
  buildDemandDistChannelStyleMap,
  buildDemandPlantStyleMap,
  getDemandColorTheme,
  normalizeBadgePlantCode,
  normalizeDistChannelCode,
} from '../utils/colorEngine';
import {
  buildRowWiseLinesFromArchive,
  buildRowWiseLinesFromMatrix,
  formatDispatchChannelLabel,
  formatDisplayDate,
  formatDisplayDateTime,
} from '../utils/demandEngine';
import {
  getSoCopyProgress,
  normalizeSalesOrderKey,
  useCopiedSalesOrders,
} from '../utils/soCopyTracker';
import { CopyableValue, QuickCopyButton } from './CopyableValue';
import { EditRowWiseLineModal, RowWiseLineEditPayload } from './EditDemandLineModal';

interface RowWiseDemandViewProps {
  currentMatrix: DemandMatrixData | null;
  cleanedData?: CleanedOrderRow[];
  archive: ArchiveRecord[];
  partyRouteMaster?: PartyRouteMasterEntry[];
  onExportRowWiseExcel: (lines: RowWiseDemandLine[], label: string) => void;
  onExportWorkbook: () => void;
  onLoadDemand: (demandId: string) => void;
  onEditLine?: (originalLine: RowWiseDemandLine, payload: RowWiseLineEditPayload) => void;
  onRunBackToBack?: (demandIds: string[], salesOrders: string[]) => void;
  onGoToQuickInput: () => void;
}

export const RowWiseDemandView: React.FC<RowWiseDemandViewProps> = React.memo(({
  currentMatrix,
  cleanedData = [],
  archive,
  partyRouteMaster = [],
  onExportRowWiseExcel,
  onExportWorkbook,
  onLoadDemand,
  onEditLine,
  onRunBackToBack,
  onGoToQuickInput,
}) => {
  const [scope, setScope] = useState<'current' | 'all'>(() =>
    currentMatrix ? 'current' : 'all'
  );
  const [vehicleFilter, setVehicleFilter] = useState('ALL');
  const [routeFilter, setRouteFilter] = useState('ALL');
  const [plantFilter, setPlantFilter] = useState('ALL');
  const [distFilter, setDistFilter] = useState('ALL');
  const [search, setSearch] = useState('');
  const deferredSearch = useDeferredValue(search);
  const [page, setPage] = useState(1);
  const [showAllRows, setShowAllRows] = useState(false);
  const [copiedTsv, setCopiedTsv] = useState(false);
  const [copiedSlip, setCopiedSlip] = useState(false);
  const [editingLine, setEditingLine] = useState<RowWiseDemandLine | null>(null);
  const { copiedSos, markCopied, markManyCopied, resetCopied } = useCopiedSalesOrders();

  useEffect(() => {
    setPage(1);
  }, [scope, vehicleFilter, routeFilter, plantFilter, distFilter, deferredSearch]);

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

  const plantStyleMap = useMemo(() => buildDemandPlantStyleMap(baseLines), [baseLines]);
  const distStyleMap = useMemo(() => buildDemandDistChannelStyleMap(baseLines), [baseLines]);

  const plants = useMemo(
    () => Array.from(plantStyleMap.keys()),
    [plantStyleMap]
  );

  const distChannels = useMemo(
    () => Array.from(distStyleMap.keys()),
    [distStyleMap]
  );

  const filtered = useMemo(() => {
    const q = deferredSearch.trim().toLowerCase();
    return baseLines.filter((l) => {
      if (vehicleFilter !== 'ALL' && l.vehicleNo !== vehicleFilter) return false;
      if (routeFilter !== 'ALL' && l.route !== routeFilter) return false;
      if (plantFilter !== 'ALL' && normalizeBadgePlantCode(l.plantCode) !== plantFilter) return false;
      if (distFilter !== 'ALL' && normalizeDistChannelCode(l.distributionChannel) !== distFilter) {
        return false;
      }
      if (!q) return true;
      return (
        l.demandId.toLowerCase().includes(q) ||
        l.colorCode.toLowerCase().includes(q) ||
        l.vehicleNo.toLowerCase().includes(q) ||
        l.agNo.toLowerCase().includes(q) ||
        l.drCode.toLowerCase().includes(q) ||
        l.salesOrder.toLowerCase().includes(q) ||
        (l.orderDate || '').toLowerCase().includes(q) ||
        formatDisplayDate(l.orderDate || '').toLowerCase().includes(q) ||
        l.partyName.toLowerCase().includes(q) ||
        l.materialCode.toLowerCase().includes(q) ||
        l.productDescription.toLowerCase().includes(q) ||
        (l.lineItemNo || '').toLowerCase().includes(q) ||
        (l.distributionChannel || '').toLowerCase().includes(q) ||
        (l.plantCode || '').toLowerCase().includes(q) ||
        (l.posCode || '').toLowerCase().includes(q) ||
        (l.channel || '').toLowerCase().includes(q) ||
        l.sapObdNo.toLowerCase().includes(q)
      );
    });
  }, [baseLines, vehicleFilter, routeFilter, plantFilter, distFilter, deferredSearch]);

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

  const soCopyProgress = useMemo(
    () => getSoCopyProgress(uniqueSalesOrders, copiedSos),
    [uniqueSalesOrders, copiedSos]
  );

  const handleCopyNextSo = async () => {
    if (!soCopyProgress.nextSo) return;
    const ok = await copyTextToClipboard(
      soCopyProgress.nextSo,
      `Next Sales Order (${soCopyProgress.copiedCount + 1}/${soCopyProgress.totalCount})`
    );
    if (ok) {
      markCopied(soCopyProgress.nextSo);
    }
  };

  const uniqueDrCodes = useMemo(
    () => uniqueNonEmpty(filtered.map((l) => l.drCode)),
    [filtered]
  );

  const rowWiseObdStats = useMemo(() => {
    const pendingDemandIds = new Set<string>();
    const pendingSos = new Set<string>();
    const punchedSos = new Set<string>();
    let punchedLines = 0;
    for (const l of filtered) {
      const hasObd = Boolean((l.sapObdNo || '').trim());
      if (hasObd) punchedLines += 1;
      const soNorm = normalizeSalesOrderKey(l.salesOrder);
      if (soNorm) {
        if (hasObd) punchedSos.add(soNorm);
        else {
          pendingSos.add(soNorm);
          if (l.demandId) pendingDemandIds.add(l.demandId);
        }
      }
    }
    return {
      pendingDemandIds: Array.from(pendingDemandIds),
      pendingSalesOrders: Array.from(pendingSos),
      pendingSoCount: pendingSos.size,
      punchedSoCount: punchedSos.size,
      punchedLines,
      totalLines: filtered.length,
    };
  }, [filtered]);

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
      'SO Date',
      'Dist. Chl',
      'Plant',
      'Farmer / Party Name',
      'Material Code',
      'Item #',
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
          l.orderDate ? formatDisplayDate(l.orderDate) : '',
          l.distributionChannel || '',
          l.plantCode || '',
          l.partyName,
          l.materialCode,
          l.lineItemNo || '',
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
                className={`gd-subtab-btn px-2.5 py-1 text-xs font-medium rounded transition-colors whitespace-nowrap disabled:opacity-40 ${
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
                className={`gd-subtab-btn px-2.5 py-1 text-xs font-medium rounded transition-colors whitespace-nowrap disabled:opacity-40 ${
                  effectiveScope === 'all'
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                All Demands ({allLines.length})
              </button>
            </div>

            {onRunBackToBack && (
              <button
                type="button"
                disabled={rowWiseObdStats.pendingSoCount === 0}
                onClick={() =>
                  onRunBackToBack(
                    rowWiseObdStats.pendingDemandIds,
                    rowWiseObdStats.pendingSalesOrders
                  )
                }
                title={
                  rowWiseObdStats.pendingSoCount > 0
                    ? `Filtered Row-Wise sheet ke ${rowWiseObdStats.pendingSoCount} pending SO (${rowWiseObdStats.pendingDemandIds.length} vehicle/demand) par continue back-to-back OBD chalayein (OBD number row sheet me auto-add honge)`
                    : 'Sabhi filtered lines par SAP OBD ban chuka hai'
                }
                className="gd-ui-btn inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-bold text-white bg-indigo-700 hover:bg-indigo-800 disabled:bg-slate-300 disabled:text-slate-600 rounded-md shadow-xs transition-colors whitespace-nowrap"
              >
                <Zap className="w-3.5 h-3.5" />
                <span>
                  {rowWiseObdStats.pendingSoCount > 0
                    ? `Back-to-Back OBD (${rowWiseObdStats.pendingSoCount} SO)`
                    : `All OBD Done (${rowWiseObdStats.punchedLines}/${rowWiseObdStats.totalLines})`}
                </span>
              </button>
            )}

            <QuickCopyButton
              getText={() => uniqueSalesOrders.join('\n')}
              label={`Copy SOs (${uniqueSalesOrders.length})`}
              copiedLabel={`Copied ${uniqueSalesOrders.length} SOs`}
              toastLabel={`Sales Orders (${uniqueSalesOrders.length})`}
              title="Copy all filtered unique Sales Orders (1 per line for SAP VL10B) [Alt+C]"
              disabled={uniqueSalesOrders.length === 0}
              tone="amber"
              shortcutHint="Alt+C"
              onCopied={() => markManyCopied(uniqueSalesOrders)}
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
              title="Copy Rows as Excel TSV [Ctrl+Alt+C]"
              className="gd-ui-btn inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md transition-colors whitespace-nowrap"
            >
              {copiedTsv ? (
                <Check className="w-3.5 h-3.5 text-emerald-600" />
              ) : (
                <Copy className="w-3.5 h-3.5" />
              )}
              <span>{copiedTsv ? 'Copied TSV' : 'Copy Rows'}</span>
            </button>

            <button
              type="button"
              onClick={handleCopySlip}
              className="gd-ui-btn inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md transition-colors whitespace-nowrap"
            >
              {copiedSlip ? (
                <Check className="w-3.5 h-3.5 text-emerald-600" />
              ) : (
                <MessageSquareText className="w-3.5 h-3.5 text-emerald-700" />
              )}
              <span>{copiedSlip ? 'Slip Copied' : 'WhatsApp Slip'}</span>
            </button>

            <button
              type="button"
              onClick={() => window.print()}
              title="Print B&W [Ctrl+P]"
              className="gd-ui-btn inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md transition-colors whitespace-nowrap"
            >
              <Printer className="w-3.5 h-3.5" />
              <span>Print B&amp;W</span>
              <kbd className="hidden sm:inline-block px-1 text-[10px] font-mono-num opacity-70 bg-slate-100 border border-slate-300 rounded">
                Ctrl+P
              </kbd>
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
              title="Export Row-Wise Excel [Ctrl+Alt+E]"
              className="gd-ui-btn inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-teal-700 hover:bg-teal-800 rounded-md transition-colors whitespace-nowrap"
            >
              <FileSpreadsheet className="w-3.5 h-3.5" />
              <span>Row-Wise .xlsx</span>
              <kbd className="hidden sm:inline-block px-1 text-[10px] font-mono-num bg-teal-800 text-teal-100 border border-teal-500 rounded">
                Ctrl+Alt+E
              </kbd>
            </button>

            <button
              type="button"
              onClick={onExportWorkbook}
              title="Export Full Workbook (.xlsx) [Alt+E]"
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md transition-colors whitespace-nowrap"
            >
              <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-700" />
              <span>Full Workbook .xlsx</span>
              <kbd className="hidden sm:inline-block px-1 text-[10px] font-mono-num opacity-70 bg-slate-100 border border-slate-300 rounded">
                Alt+E
              </kbd>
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

          {plants.length > 1 && (
            <select
              aria-label="Filter by plant"
              value={plantFilter}
              onChange={(e) => setPlantFilter(e.target.value)}
              className="px-2.5 py-1.5 text-xs border border-slate-300 rounded-md bg-white text-slate-700 focus:outline-none focus:ring-2 focus:ring-blue-600"
            >
              <option value="ALL">All Plants ({plants.length})</option>
              {plants.map((p) => {
                const st = plantStyleMap.get(p);
                return (
                  <option key={p} value={p}>
                    {st ? `${st.shortCode} · ${p}` : p}
                  </option>
                );
              })}
            </select>
          )}

          {distChannels.length > 1 && (
            <select
              aria-label="Filter by distribution channel"
              value={distFilter}
              onChange={(e) => setDistFilter(e.target.value)}
              className="px-2.5 py-1.5 text-xs border border-slate-300 rounded-md bg-white text-slate-700 focus:outline-none focus:ring-2 focus:ring-blue-600"
            >
              <option value="ALL">All Dist. Chl ({distChannels.length})</option>
              {distChannels.map((dc) => (
                <option key={dc} value={dc}>
                  DC {dc}
                </option>
              ))}
            </select>
          )}
        </div>

        {/* Sales Order Copy Progress & Next-SO Highlight Tracker */}
        {uniqueSalesOrders.length > 0 && (
          <div className="pt-2 border-t border-slate-100 flex flex-wrap items-center justify-between gap-2 text-xs">
            <div className="flex flex-wrap items-center gap-2.5">
              <span className="font-semibold text-slate-700">
                SO Copy Tracker:{' '}
                <strong className="font-mono-num text-emerald-700">
                  {soCopyProgress.copiedCount} / {soCopyProgress.totalCount}
                </strong>{' '}
                copied
              </span>
              {soCopyProgress.nextSo ? (
                <span className="inline-flex items-center gap-1.5 px-2 py-0.5 rounded bg-amber-100 border border-amber-400 text-amber-950 font-semibold">
                  <span>Next to Copy:</span>
                  <strong className="font-mono-num">{soCopyProgress.nextSo}</strong>
                </span>
              ) : (
                <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-emerald-100 border border-emerald-400 text-emerald-900 font-semibold">
                  <Check className="w-3.5 h-3.5" />
                  All {soCopyProgress.totalCount} Sales Orders Copied
                </span>
              )}
            </div>
            <div className="flex items-center gap-2">
              {soCopyProgress.nextSo && (
                <button
                  type="button"
                  onClick={() => void handleCopyNextSo()}
                  title="Copy next uncopied Sales Order & move highlight [Alt+N]"
                  className="inline-flex items-center gap-1.5 px-2.5 py-1 text-xs font-semibold text-amber-950 bg-amber-200 hover:bg-amber-300 border border-amber-500 rounded-md transition-colors whitespace-nowrap"
                >
                  <Copy className="w-3.5 h-3.5" />
                  <span>Copy Next SO ({soCopyProgress.nextSo})</span>
                  <kbd className="px-1 text-[10px] font-mono-num bg-white/70 border border-amber-500/50 rounded">
                    Alt+N
                  </kbd>
                </button>
              )}
              {soCopyProgress.copiedCount > 0 && (
                <button
                  type="button"
                  onClick={() => resetCopied(uniqueSalesOrders)}
                  title="Reset copied SO highlights for this view"
                  className="inline-flex items-center gap-1 px-2 py-1 text-xs font-medium text-slate-600 hover:text-slate-900 bg-white border border-slate-300 hover:bg-slate-50 rounded-md whitespace-nowrap"
                >
                  <RotateCcw className="w-3 h-3" />
                  Reset SO Marks
                </button>
              )}
            </div>
          </div>
        )}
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
      <div className="print-bw gd-demand-matrix-print gd-rowwise-print bg-white border border-slate-200 rounded-lg overflow-x-auto">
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
              <th className="gd-col-so-date px-2.5 py-2.5 text-center font-semibold border-r border-white/15 whitespace-nowrap">
                SO Date
              </th>
              <th className="gd-col-dist-ch px-2.5 py-2.5 text-center font-semibold border-r border-white/15 whitespace-nowrap">
                Dist. Chl
              </th>
              <th className="gd-col-plant px-2.5 py-2.5 text-center font-semibold border-r border-white/15 whitespace-nowrap">
                Plant
              </th>
              <th className="gd-col-party px-2.5 py-2.5 text-left font-semibold border-r border-white/15 min-w-[215px]">
                Farmer / Party Name
              </th>
              <th className="gd-col-sku-code px-2.5 py-2.5 text-left font-semibold border-r border-white/15 min-w-[120px] whitespace-nowrap">
                Material Code
              </th>
              <th className="px-2 py-2.5 text-center font-semibold border-r border-white/15 whitespace-nowrap">
                Item #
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
              <th className="px-2.5 py-2.5 text-left font-semibold border-r border-white/15 min-w-[110px] whitespace-nowrap">
                SAP OBD
              </th>
              {onEditLine && (
                <th className="no-print px-2.5 py-2.5 text-center font-semibold whitespace-nowrap">
                  Edit
                </th>
              )}
            </tr>
          </thead>
          <tbody>
            {renderedLines.map((line, idx) => {
              const rowNumber = showAllRows ? idx + 1 : (safePage - 1) * PAGE_SIZE + idx + 1;
              const theme = getDemandColorTheme(line.colorCode || 'CLR-001');
              const normSo = normalizeSalesOrderKey(line.salesOrder);
              const soStatus: 'copied' | 'next' | null = !normSo
                ? null
                : copiedSos.has(normSo)
                ? 'copied'
                : soCopyProgress.nextSo === normSo
                ? 'next'
                : null;
              return (
                <tr
                  key={`${line.demandId}_${line.salesOrder}_${line.materialCode}_${rowNumber}`}
                  data-demand-row="true"
                  style={{ backgroundColor: theme.rowFill, color: theme.rowFont }}
                  className={`border-b border-slate-300/70 ${
                    soStatus === 'next' ? 'ring-1 ring-inset ring-amber-500/80' : ''
                  }`}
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
                  <td
                    className={`px-2.5 py-1.5 font-mono-num border-r border-slate-300/70 whitespace-nowrap ${
                      soStatus === 'next'
                        ? 'border-l-4 border-l-amber-500'
                        : soStatus === 'copied'
                        ? 'border-l-4 border-l-emerald-500'
                        : ''
                    }`}
                  >
                    <CopyableValue
                      value={line.salesOrder}
                      label="Sales Order"
                      iconAlwaysVisible
                      nowrap
                      soStatus={soStatus}
                      className="font-mono-num font-semibold"
                    />
                  </td>
                  <td className="gd-col-so-date px-2.5 py-1.5 text-center font-mono-num border-r border-slate-300/70 whitespace-nowrap">
                    {line.orderDate ? formatDisplayDate(line.orderDate) : '—'}
                  </td>
                  <td className="px-2.5 py-1.5 text-center font-mono-num border-r border-slate-300/70 whitespace-nowrap">
                    {(() => {
                      const dKey = normalizeDistChannelCode(line.distributionChannel);
                      const dStyle = dKey ? distStyleMap.get(dKey) : undefined;
                      if (!line.distributionChannel) return <span className="opacity-50">—</span>;
                      return dStyle ? (
                        <span
                          style={{
                            backgroundColor: dStyle.bgCss,
                            color: dStyle.textCss,
                            borderColor: dStyle.borderCss,
                          }}
                          className="inline-flex items-center gap-1 px-1.5 py-0.5 rounded border text-[11px] font-bold leading-none"
                        >
                          <span
                            className="inline-block w-1.5 h-1.5 rounded-xs shrink-0"
                            style={{ backgroundColor: dStyle.dotCss }}
                          />
                          <span>{line.distributionChannel}</span>
                        </span>
                      ) : (
                        line.distributionChannel
                      );
                    })()}
                  </td>
                  <td className="px-2.5 py-1.5 text-center font-mono-num font-semibold border-r border-slate-300/70 whitespace-nowrap">
                    {(() => {
                      const pKey = normalizeBadgePlantCode(line.plantCode);
                      const pStyle = pKey ? plantStyleMap.get(pKey) : undefined;
                      if (!pKey) return <span className="opacity-50">—</span>;
                      return pStyle ? (
                        <span
                          style={{
                            backgroundColor: pStyle.bgCss,
                            color: pStyle.textCss,
                            borderColor: pStyle.borderCss,
                          }}
                          title={`Plant ${pKey} · Code ${pStyle.shortCode}`}
                          className="inline-flex items-center gap-0.5 px-1.5 py-0.5 rounded border text-[10.5px] font-bold leading-none"
                        >
                          <span className="opacity-85">{pStyle.shortCode}:</span>
                          <span>{pKey}</span>
                        </span>
                      ) : (
                        pKey
                      );
                    })()}
                  </td>
                  <td className="px-2.5 py-1.5 font-medium border-r border-slate-300/70">
                    <CopyableValue value={line.partyName} label="Party Name" />
                  </td>
                  <td className="px-2.5 py-1.5 font-mono-num border-r border-slate-300/70 whitespace-nowrap">
                    <CopyableValue value={line.materialCode} label="Material Code" nowrap />
                  </td>
                  <td className="px-2 py-1.5 text-center font-mono-num text-[11px] border-r border-slate-300/70 whitespace-nowrap">
                    {line.lineItemNo ? `#${line.lineItemNo}` : '—'}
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
                  <td className="px-2.5 py-1.5 font-mono-num border-r border-slate-300/70 whitespace-nowrap">
                    <CopyableValue value={line.sapObdNo} label="SAP OBD" nowrap />
                  </td>
                  {onEditLine && (
                    <td className="no-print px-2 py-1.5 text-center whitespace-nowrap">
                      <button
                        type="button"
                        onClick={() => setEditingLine(line)}
                        title={`Edit line #${rowNumber} (${line.partyName} · ${line.materialCode})`}
                        className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold text-blue-800 bg-white/90 hover:bg-blue-50 border border-blue-300 rounded transition-colors"
                      >
                        <Pencil className="w-3 h-3" />
                        Edit
                      </button>
                    </td>
                  )}
                </tr>
              );
            })}
            <tr className="bg-slate-100 font-bold border-t-2 border-slate-400 text-slate-900">
              <td colSpan={15} className="px-3 py-2.5 text-right uppercase tracking-wide border-r border-slate-300">
                TOTAL QTY
              </td>
              <td className="px-2.5 py-2.5 text-right font-mono-num border-r border-slate-300">
                {totalQty}
              </td>
              <td colSpan={onEditLine ? 4 : 3} className="px-2.5 py-2.5" />
            </tr>
          </tbody>
        </table>
      </div>
      {editingLine && onEditLine && (
        <EditRowWiseLineModal
          open={Boolean(editingLine)}
          onClose={() => setEditingLine(null)}
          line={editingLine}
          cleanedData={cleanedData}
          archive={archive}
          partyRouteMaster={partyRouteMaster}
          onSaveLine={(orig, payload) => {
            onEditLine(orig, payload);
            setEditingLine(null);
          }}
        />
      )}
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
});
