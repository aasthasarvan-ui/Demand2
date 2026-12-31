import React, { useDeferredValue, useEffect, useMemo, useRef, useState } from 'react';
import {
  ArrowDown,
  ArrowUp,
  Check,
  CheckSquare,
  Copy,
  Download,
  FileSpreadsheet,
  Filter,
  PackageCheck,
  Plus,
  Printer,
  RefreshCw,
  RotateCcw,
  Route as RouteIcon,
  Search,
  Square,
  Trash2,
  Truck,
  Upload,
} from 'lucide-react';
import {
  ArchiveRecord,
  CleanedOrderRow,
  FgDeductionMode,
  FgStockItem,
  RoutePlanLine,
  VehicleDirectoryEntry,
} from '../types/demand';
import { copyTextToClipboard } from '../utils/clipboard';
import {
  buildCommittedFgBySku,
  buildSampleFgStockFromPending,
  computeAllRoutesOverview,
  computeOrderAgeDays,
  computeRoutePlanAllocation,
  computeRouteTruckSplitPlan,
  ComputeRoutePlanResult,
  normalizeSkuKey,
} from '../utils/demandEngine';
import { CopyableValue } from './CopyableValue';
import { TruckCostOptimizerCard } from './TruckCostOptimizerCard';
import { getSpreadsheetFileAccept } from '../utils/watchFolderSync';

interface RoutePlannerViewProps {
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  fgStock: FgStockItem[];
  openingFgStock?: FgStockItem[];
  selectedRoute: string;
  fgDeductionMode: FgDeductionMode;
  fgBaselineAt?: string;
  defaultBagWeightKg: number;
  onSelectRoute: (route: string) => void;
  onChangeFgDeductionMode: (mode: FgDeductionMode) => void;
  onUpdateFgStock: (nextStock: FgStockItem[]) => void;
  onImportFgStockFile: (file: File) => void;
  onDownloadFgTemplate: () => void;
  onExportRouteExcel: (
    mode: 'single' | 'all_routes_separate',
    currentPlan: ComputeRoutePlanResult
  ) => void;
  onCreateDemandFromRoute: (
    vehicleNo: string,
    routeLabel: string,
    lines: RoutePlanLine[]
  ) => boolean;
  onGoToQuickInput: () => void;
  onTriggerImportPending: () => void;
  onOpenManualExcelUpload?: () => void;
  vehicleDirectory?: VehicleDirectoryEntry[];
}

type RoutePlannerSubTab = 'route_sheet' | 'fg_master' | 'truck_split';

export const RoutePlannerView: React.FC<RoutePlannerViewProps> = React.memo(({
  cleanedData,
  archive,
  fgStock,
  openingFgStock,
  selectedRoute,
  fgDeductionMode,
  fgBaselineAt = '',
  defaultBagWeightKg,
  onSelectRoute,
  onChangeFgDeductionMode,
  onUpdateFgStock,
  onImportFgStockFile,
  onDownloadFgTemplate,
  onExportRouteExcel,
  onCreateDemandFromRoute,
  onGoToQuickInput,
  onTriggerImportPending,
  onOpenManualExcelUpload,
  vehicleDirectory = [],
}) => {
  const [subTab, setSubTab] = useState<RoutePlannerSubTab>('route_sheet');
  const [searchQuery, setSearchQuery] = useState('');
  const [statusFilter, setStatusFilter] = useState<'ALL' | 'AVAILABLE' | 'SHORTAGE'>('ALL');
  const [sortByOldest, setSortByOldest] = useState(false);
  const [priorityOrderIds, setPriorityOrderIds] = useState<string[]>([]);
  const [excludedIds, setExcludedIds] = useState<Set<string>>(() => new Set());
  const [manualOverrides, setManualOverrides] = useState<Record<string, number>>({});
  const [dispatchVehicleNo, setDispatchVehicleNo] = useState('');
  const [truckCapMt, setTruckCapMt] = useState<number>(15);
  const [tripVehicles, setTripVehicles] = useState<Record<number, string>>({});
  const [fgSearch, setFgSearch] = useState('');
  const [newSkuCode, setNewSkuCode] = useState('');
  const [newSkuDesc, setNewSkuDesc] = useState('');
  const [newSkuQty, setNewSkuQty] = useState('');
  const [copiedAction, setCopiedAction] = useState<'none' | 'shortage' | 'whatsapp'>('none');

  const fgFileRef = useRef<HTMLInputElement | null>(null);

  const routeOverviews = useMemo(
    () =>
      computeAllRoutesOverview({
        cleanedData,
        archive,
        fgStock,
        fgDeductionMode,
        fgBaselineAt,
        defaultBagWeightKg,
      }),
    [cleanedData, archive, fgStock, fgDeductionMode, fgBaselineAt, defaultBagWeightKg]
  );

  const effectiveSelectedRoute = useMemo(() => {
    if (!selectedRoute || selectedRoute === 'ALL') return 'ALL';
    const exists = routeOverviews.some(
      (o) => o.route.toUpperCase() === selectedRoute.toUpperCase()
    );
    return exists ? selectedRoute : 'ALL';
  }, [selectedRoute, routeOverviews]);

  const currentPlan = useMemo(
    () =>
      computeRoutePlanAllocation({
        cleanedData,
        archive,
        fgStock,
        selectedRoute: effectiveSelectedRoute,
        priorityOrderIds,
        excludedRowIds: excludedIds,
        manualAllocOverrides: manualOverrides,
        fgDeductionMode,
        fgBaselineAt,
        defaultBagWeightKg,
      }),
    [
      cleanedData,
      archive,
      fgStock,
      effectiveSelectedRoute,
      priorityOrderIds,
      excludedIds,
      manualOverrides,
      fgDeductionMode,
      fgBaselineAt,
      defaultBagWeightKg,
    ]
  );

  const deferredSearchQuery = useDeferredValue(searchQuery);
  const deferredFgSearch = useDeferredValue(fgSearch);
  const [linePage, setLinePage] = useState(1);
  const [showAllLines, setShowAllLines] = useState(false);

  useEffect(() => {
    setLinePage(1);
  }, [effectiveSelectedRoute, statusFilter, deferredSearchQuery]);

  const rowOrderAgeMap = useMemo(() => {
    const map = new Map<string, number>();
    for (const r of cleanedData) {
      const age = computeOrderAgeDays(r.orderDate);
      if (age !== null) map.set(r.id, age);
    }
    return map;
  }, [cleanedData]);

  const visibleLines = useMemo(() => {
    const q = deferredSearchQuery.trim().toLowerCase();
    const list = currentPlan.lines.filter((line) => {
      if (statusFilter === 'AVAILABLE' && line.allocatedQty <= 0) return false;
      if (statusFilter === 'SHORTAGE' && line.shortageQty <= 0) return false;
      if (!q) return true;
      return (
        line.salesOrder.toLowerCase().includes(q) ||
        line.drCode.toLowerCase().includes(q) ||
        line.agNo.toLowerCase().includes(q) ||
        line.partyName.toLowerCase().includes(q) ||
        line.materialCode.toLowerCase().includes(q) ||
        line.productDescription.toLowerCase().includes(q) ||
        (line.posCode || '').toLowerCase().includes(q)
      );
    });
    if (!sortByOldest) return list;
    return [...list].sort((a, b) => {
      const aa = rowOrderAgeMap.get(a.rowId) ?? -1;
      const ab = rowOrderAgeMap.get(b.rowId) ?? -1;
      return ab - aa;
    });
  }, [
    currentPlan.lines,
    effectiveSelectedRoute,
    statusFilter,
    deferredSearchQuery,
    sortByOldest,
    rowOrderAgeMap,
  ]);

  const ROUTE_PAGE_SIZE = 100;
  const totalLinePages = Math.max(1, Math.ceil(visibleLines.length / ROUTE_PAGE_SIZE));
  const safeLinePage = Math.min(linePage, totalLinePages);
  const renderedVisibleLines = useMemo(
    () =>
      showAllLines || visibleLines.length <= ROUTE_PAGE_SIZE
        ? visibleLines
        : visibleLines.slice((safeLinePage - 1) * ROUTE_PAGE_SIZE, safeLinePage * ROUTE_PAGE_SIZE),
    [visibleLines, showAllLines, safeLinePage]
  );

  const truckTrips = useMemo(
    () => computeRouteTruckSplitPlan(currentPlan.lines, truckCapMt),
    [currentPlan.lines, truckCapMt]
  );

  const editableFgStock = openingFgStock ?? fgStock;

  const committedFgBySku = useMemo(
    () =>
      buildCommittedFgBySku(archive, fgDeductionMode, undefined, {
        fgStock,
        fgBaselineAt,
      }),
    [archive, fgDeductionMode, fgStock, fgBaselineAt]
  );

  const fgSummaryTotals = useMemo(() => {
    const physicalByNorm = new Map<string, number>();
    let physicalTotal = 0;
    for (const item of fgStock) {
      const q = Math.max(0, Number(item.stockQty) || 0);
      physicalTotal += q;
      const norm = normalizeSkuKey(item.materialCode);
      if (norm) physicalByNorm.set(norm, (physicalByNorm.get(norm) || 0) + q);
    }
    let committedAgainstFg = 0;
    let liveReadyTotal = 0;
    physicalByNorm.forEach((physQty, norm) => {
      const comm = committedFgBySku.get(norm) || 0;
      committedAgainstFg += comm;
      liveReadyTotal += Math.max(0, physQty - comm);
    });
    return {
      physicalTotal,
      committedAgainstFg,
      liveReadyTotal,
    };
  }, [fgStock, committedFgBySku]);

  const visibleFgItems = useMemo(() => {
    const q = deferredFgSearch.trim().toLowerCase();
    if (!q) return editableFgStock;
    return editableFgStock.filter(
      (item) =>
        item.materialCode.toLowerCase().includes(q) ||
        item.productDescription.toLowerCase().includes(q) ||
        (item.batchOrLocation || '').toLowerCase().includes(q)
    );
  }, [editableFgStock, deferredFgSearch]);

  const handleToggleInclude = (rowId: string) => {
    setExcludedIds((prev) => {
      const next = new Set(prev);
      if (next.has(rowId)) next.delete(rowId);
      else next.add(rowId);
      return next;
    });
  };

  const handleSelectOnlyFullStock = () => {
    const next = new Set<string>();
    for (const line of currentPlan.lines) {
      if (fgStock.length > 0 && (line.fgAvailableBeforeLine ?? 0) <= 0) {
        next.add(line.rowId);
      }
    }
    setExcludedIds(next);
  };

  const handleIncludeAll = () => {
    setExcludedIds(new Set());
  };

  const handleMovePriority = (rowId: string, direction: -1 | 1) => {
    const baseOrder =
      priorityOrderIds.length > 0
        ? [...priorityOrderIds]
        : currentPlan.lines.map((l) => l.rowId);
    // Ensure all current visible line IDs exist in baseOrder
    for (const line of currentPlan.lines) {
      if (!baseOrder.includes(line.rowId)) baseOrder.push(line.rowId);
    }
    const idx = baseOrder.indexOf(rowId);
    if (idx === -1) return;
    const swapIdx = idx + direction;
    if (swapIdx < 0 || swapIdx >= baseOrder.length) return;
    const copy = [...baseOrder];
    const [item] = copy.splice(idx, 1);
    copy.splice(swapIdx, 0, item);
    setPriorityOrderIds(copy);
  };

  const handleOverrideQty = (rowId: string, valStr: string) => {
    if (valStr.trim() === '') {
      setManualOverrides((prev) => {
        const next = { ...prev };
        delete next[rowId];
        return next;
      });
      return;
    }
    const parsed = Math.max(0, Math.round(Number(valStr) || 0));
    setManualOverrides((prev) => ({ ...prev, [rowId]: parsed }));
  };

  const handleResetPlanAdjustments = () => {
    setPriorityOrderIds([]);
    setExcludedIds(new Set());
    setManualOverrides({});
  };

  const handleDispatchFullRoute = () => {
    const ok = onCreateDemandFromRoute(
      dispatchVehicleNo,
      effectiveSelectedRoute,
      currentPlan.lines
    );
    if (ok) setDispatchVehicleNo('');
  };

  const handleDispatchTrip = (tripNo: number, lineIds: string[]) => {
    const veh = (tripVehicles[tripNo] || '').trim().toUpperCase();
    const idSet = new Set(lineIds);
    const tripLines = currentPlan.lines.filter((l) => idSet.has(l.rowId));
    onCreateDemandFromRoute(veh, effectiveSelectedRoute, tripLines);
  };

  const handleLoadSampleFg = (mode: 'realistic' | 'full') => {
    const generated = buildSampleFgStockFromPending(cleanedData, mode);
    onUpdateFgStock(generated);
  };

  const handleSyncMissingSkusFromPending = () => {
    const generated = buildSampleFgStockFromPending(cleanedData, 'full');
    const existingKeys = new Set(editableFgStock.map((f) => f.materialCode.trim().toUpperCase()));
    const additions = generated
      .filter((g) => !existingKeys.has(g.materialCode.trim().toUpperCase()))
      .map((g) => ({ ...g, stockQty: 0 }));
    if (additions.length === 0) return;
    onUpdateFgStock([...editableFgStock, ...additions]);
  };

  const handleFgQtyEdit = (id: string, nextQty: number) => {
    const safeQty = Math.max(0, Math.round(Number(nextQty) || 0));
    onUpdateFgStock(
      editableFgStock.map((item) =>
        item.id === id ? { ...item, stockQty: safeQty, updatedAt: new Date().toISOString() } : item
      )
    );
  };

  const handleAddManualFgSku = () => {
    const code = newSkuCode.trim().toUpperCase();
    if (!code) return;
    const desc = newSkuDesc.trim() || code;
    const qty = Math.max(0, Math.round(Number(newSkuQty) || 0));
    const existing = editableFgStock.find((f) => f.materialCode.trim().toUpperCase() === code);
    if (existing) {
      onUpdateFgStock(
        editableFgStock.map((f) =>
          f.id === existing.id
            ? {
                ...f,
                productDescription: desc || f.productDescription,
                stockQty: qty,
                updatedAt: new Date().toISOString(),
              }
            : f
        )
      );
    } else {
      onUpdateFgStock([
        ...editableFgStock,
        {
          id: `fg_man_${Date.now()}_${Math.random().toString(36).slice(2, 5)}`,
          materialCode: code,
          productDescription: desc,
          stockQty: qty,
          batchOrLocation: 'FG-MAIN',
          updatedAt: new Date().toISOString(),
        },
      ]);
    }
    setNewSkuCode('');
    setNewSkuDesc('');
    setNewSkuQty('');
  };

  const handleCopyShortageSummary = async () => {
    const shortMats = currentPlan.materialSummaries.filter((m) => m.shortageQty > 0);
    const lines: string[] = [
      `*FG STOCK SHORTAGE REPORT — ROUTE ${effectiveSelectedRoute}*`,
      `Route Pending: ${currentPlan.totalPendingQty} | FG Allocated: ${currentPlan.totalAllocatedQty} | Total Short: ${currentPlan.totalShortageQty}`,
      '----------------------------------------',
    ];
    if (shortMats.length === 0) {
      lines.push('All pending orders on this route are 100% covered by current FG stock.');
    } else {
      shortMats.forEach((m, i) => {
        lines.push(
          `${i + 1}. ${m.productDescription} (${m.materialCode}) — Need: ${m.routeDemandQty} | Avail: ${
            m.fgAvailableStart ?? 0
          } | *SHORT: ${m.shortageQty}*`
        );
      });
    }
    const ok = await copyTextToClipboard(lines.join('\n'), 'FG Shortage Report');
    if (ok) {
      setCopiedAction('shortage');
      setTimeout(() => setCopiedAction('none'), 2000);
    }
  };

  const handleCopyWhatsAppRoutePlan = async () => {
    const active = currentPlan.lines.filter((l) => l.included && l.allocatedQty > 0);
    const lines: string[] = [
      `*ROUTE-WISE DISPATCH PLAN — ROUTE ${effectiveSelectedRoute}*`,
      `Allocated: ${currentPlan.totalAllocatedQty} Units (${currentPlan.totalAllocatedMt.toFixed(
        2
      )} MT) | Shortage: ${currentPlan.totalShortageQty} Units`,
      '----------------------------------------',
    ];
    active.forEach((l, i) => {
      const agTag = l.agNo ? `AG ${l.agNo}` : l.drCode;
      lines.push(
        `${i + 1}. ${agTag} | ${l.partyName} (SO ${l.salesOrder}) -> ${l.productDescription}: *${l.allocatedQty}*${
          l.shortageQty > 0 ? ` (Short: ${l.shortageQty})` : ''
        }`
      );
    });
    const ok = await copyTextToClipboard(lines.join('\n'), 'WhatsApp Route Plan');
    if (ok) {
      setCopiedAction('whatsapp');
      setTimeout(() => setCopiedAction('none'), 2000);
    }
  };

  if (cleanedData.length === 0) {
    return (
      <div className="bg-white border border-slate-200 rounded-lg p-12 text-center">
        <RouteIcon className="w-8 h-8 text-sky-600 mx-auto mb-3" />
        <h2 className="text-lg font-semibold text-slate-900">
          No Pending Orders Loaded for Route Planning
        </h2>
        <p className="text-sm text-slate-500 mt-1.5 max-w-md mx-auto">
          Import your SAP Pending Orders file first so routes, agencies, and SKUs can be planned
          against your current Finished Goods (FG) stock.
        </p>
        <div className="mt-5 flex flex-wrap items-center justify-center gap-3">
          <button
            type="button"
            onClick={onTriggerImportPending}
            className="inline-flex items-center gap-1.5 px-4 py-2 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md whitespace-nowrap"
          >
            <Upload className="w-3.5 h-3.5" />
            Import Pending Orders
          </button>
          {onOpenManualExcelUpload && (
            <button
              type="button"
              onClick={onOpenManualExcelUpload}
              className="inline-flex items-center gap-1.5 px-4 py-2 text-xs font-semibold text-white bg-teal-700 hover:bg-teal-800 rounded-md whitespace-nowrap"
            >
              <FileSpreadsheet className="w-3.5 h-3.5" />
              Upload Manual Route Excel (FG500014)
            </button>
          )}
          <button
            type="button"
            onClick={onGoToQuickInput}
            className="inline-flex items-center gap-1.5 px-4 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md whitespace-nowrap"
          >
            Go to Quick Input
          </button>
        </div>
      </div>
    );
  }

  return (
    <div className="space-y-5">
      <input
        ref={fgFileRef}
        type="file"
        accept={getSpreadsheetFileAccept()}
        onChange={(e) => {
          const f = e.target.files?.[0];
          e.target.value = '';
          if (f) onImportFgStockFile(f);
        }}
        className="hidden"
      />

      {/* Top 4-KPI Strip */}
      <div className="grid grid-cols-2 lg:grid-cols-4 border border-slate-200 bg-white rounded-lg divide-y lg:divide-y-0 lg:divide-x divide-slate-200">
        <div className="p-4">
          <div className="text-xs font-medium text-slate-500">
            Selected Route ({effectiveSelectedRoute})
          </div>
          <div className="mt-1 flex items-baseline gap-2">
            <span className="text-2xl font-semibold text-slate-900 font-mono-num">
              {currentPlan.totalPendingQty.toLocaleString()}
            </span>
            <span className="text-xs text-slate-500 font-mono-num">
              pending · {currentPlan.lines.length} lines
            </span>
          </div>
        </div>
        <div className="p-4">
          <div className="text-xs font-medium text-slate-500">FG Covered / Plan Qty</div>
          <div className="mt-1 flex items-baseline gap-2">
            <span className="text-2xl font-semibold text-emerald-700 font-mono-num">
              {currentPlan.totalAllocatedQty.toLocaleString()}
            </span>
            <span className="text-xs text-slate-500 font-mono-num">
              {currentPlan.totalAllocatedMt.toFixed(2)} MT ({currentPlan.coveragePct}%)
            </span>
          </div>
        </div>
        <div className="p-4">
          <div className="text-xs font-medium text-slate-500">FG Shortage Qty</div>
          <div className="mt-1 flex items-baseline gap-2">
            <span
              className={`text-2xl font-semibold font-mono-num ${
                currentPlan.totalShortageQty > 0 ? 'text-red-700' : 'text-slate-900'
              }`}
            >
              {currentPlan.totalShortageQty.toLocaleString()}
            </span>
            <span className="text-xs text-slate-500">
              {currentPlan.materialSummaries.filter((m) => m.shortageQty > 0).length} SKUs short
            </span>
          </div>
        </div>
        <div className="p-4">
          <div className="text-xs font-medium text-slate-500">
            {fgDeductionMode === 'NONE' ? 'FG Master (Deduction OFF)' : 'Live FG Stock (Avail)'}
          </div>
          <div className="mt-1 flex items-baseline gap-2 flex-wrap">
            <span className="text-2xl font-semibold text-sky-700 font-mono-num">
              {fgSummaryTotals.liveReadyTotal.toLocaleString()}
            </span>
            <span className="text-xs text-slate-500 font-mono-num">
              {fgStock.length > 0
                ? fgSummaryTotals.committedAgainstFg > 0
                  ? `Phys ${fgSummaryTotals.physicalTotal.toLocaleString()} − ${fgSummaryTotals.committedAgainstFg.toLocaleString()} dem`
                  : `${fgStock.length} SKUs loaded`
                : 'No FG file yet'}
            </span>
          </div>
        </div>
      </div>

      {/* FG Stock Setup Banner when empty */}
      {fgStock.length === 0 && (
        <div className="no-print bg-sky-50 border border-sky-200 rounded-lg px-4 py-3 flex flex-wrap items-center justify-between gap-3">
          <div className="text-xs text-sky-950">
            <strong>Current FG Stock Not Loaded:</strong> Upload SAP MB52 / FG Stock Excel sheet or
            populate SKUs from Pending Orders so every route plans strictly within available godown
            stock.
          </div>
          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <button
              type="button"
              onClick={() => fgFileRef.current?.click()}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-sky-700 hover:bg-sky-800 rounded-md whitespace-nowrap"
            >
              <Upload className="w-3.5 h-3.5" />
              Import FG Stock (.xlsx/.csv)
            </button>
            <button
              type="button"
              onClick={() => handleLoadSampleFg('realistic')}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-sky-900 bg-white border border-sky-300 hover:bg-sky-100 rounded-md whitespace-nowrap"
            >
              <PackageCheck className="w-3.5 h-3.5" />
              Auto-Create Sample FG Stock
            </button>
            <button
              type="button"
              onClick={onDownloadFgTemplate}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md whitespace-nowrap"
            >
              <Download className="w-3.5 h-3.5" />
              FG Template .xlsx
            </button>
          </div>
        </div>
      )}

      {/* Route Sheet Switcher & FG Stock Controls */}
      <div className="no-print bg-white border border-slate-200 rounded-lg p-4 space-y-4">
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div>
            <h1 className="text-base font-semibold text-slate-900">
              Route-Wise Demand Sheet (Current FG Stock Based)
            </h1>
            <p className="text-xs text-slate-500 mt-0.5">
              Select a route for its dedicated order-wise sheet, adjust party priority, and create a
              truck demand directly from FG-covered stock.
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <select
              aria-label="FG Stock Deduction Mode"
              value={fgDeductionMode}
              onChange={(e) => onChangeFgDeductionMode(e.target.value as FgDeductionMode)}
              className="px-2.5 py-1.5 text-xs font-medium border border-slate-300 rounded-md bg-white text-slate-700 focus:outline-none focus:ring-2 focus:ring-sky-600"
            >
              <option value="UNPUNCHED">FG Stock minus Post-FG Un-Punched Archive</option>
              <option value="ALL_ARCHIVE">FG Stock minus All Post-FG Archive</option>
              <option value="NONE">Use Raw FG Stock (No Committed Deduction)</option>
            </select>

            <button
              type="button"
              onClick={() => fgFileRef.current?.click()}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-sky-800 bg-sky-50 border border-sky-300 hover:bg-sky-100 rounded-md whitespace-nowrap"
            >
              <Upload className="w-3.5 h-3.5" />
              Import FG Stock
            </button>

            <button
              type="button"
              onClick={onDownloadFgTemplate}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md whitespace-nowrap"
            >
              <Download className="w-3.5 h-3.5" />
              FG Template
            </button>

            {onOpenManualExcelUpload && (
              <button
                type="button"
                onClick={onOpenManualExcelUpload}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-teal-800 bg-teal-50 border border-teal-300 hover:bg-teal-100 rounded-md whitespace-nowrap"
              >
                <FileSpreadsheet className="w-3.5 h-3.5" />
                Upload Manual Excel
              </button>
            )}
          </div>
        </div>

        {/* Dedicated Route Sheet Selector Strip */}
        <div className="flex flex-wrap items-center gap-1.5 pt-2 border-t border-slate-100">
          <button
            type="button"
            onClick={() => onSelectRoute('ALL')}
            className={`px-3 py-1.5 text-xs font-semibold rounded-md border transition-colors whitespace-nowrap ${
              effectiveSelectedRoute === 'ALL'
                ? 'bg-slate-900 text-white border-slate-900'
                : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
            }`}
          >
            All Routes ({routeOverviews.length})
          </button>
          {routeOverviews.map((ov) => {
            const isActive =
              effectiveSelectedRoute.toUpperCase() === ov.route.toUpperCase();
            return (
              <button
                key={ov.route}
                type="button"
                onClick={() => onSelectRoute(ov.route)}
                className={`px-3 py-1.5 text-xs font-medium rounded-md border transition-colors whitespace-nowrap flex items-center gap-2 ${
                  isActive
                    ? 'bg-sky-700 text-white border-sky-700 font-semibold'
                    : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
                }`}
              >
                <span>{ov.route}</span>
                <span
                  className={`font-mono-num text-[11px] ${
                    isActive
                      ? 'text-sky-100'
                      : ov.shortageQty > 0
                      ? 'text-amber-700'
                      : 'text-emerald-700'
                  }`}
                >
                  {ov.allocatedQty}/{ov.totalPendingQty} ({ov.coveragePct}%)
                </span>
              </button>
            );
          })}
        </div>

        {/* Workspace Mode Segmented Switcher */}
        <div className="flex flex-wrap items-center justify-between gap-3 pt-2 border-t border-slate-100">
          <div className="inline-flex items-center gap-1 p-1 bg-slate-100 rounded-md">
            {(
              [
                ['route_sheet', `1. Route Order Sheet (${currentPlan.lines.length})`],
                [
                  'fg_master',
                  `2. Current FG Stock (${fgStock.length}${
                    fgSummaryTotals.committedAgainstFg > 0
                      ? ` · ${fgSummaryTotals.liveReadyTotal.toLocaleString()} live`
                      : ''
                  })`,
                ],
                ['truck_split', `3. Truck Capacity Split (${truckTrips.length} trips)`],
              ] as const
            ).map(([id, lbl]) => (
              <button
                key={id}
                type="button"
                onClick={() => setSubTab(id)}
                className={`gd-subtab-btn px-3 py-1.5 text-xs font-medium rounded transition-colors whitespace-nowrap ${
                  subTab === id
                    ? 'bg-white text-slate-900 shadow-sm font-semibold'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                {lbl}
              </button>
            ))}
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={() => onExportRouteExcel('single', currentPlan)}
              className="gd-ui-btn inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md whitespace-nowrap"
            >
              <FileSpreadsheet className="w-3.5 h-3.5 text-sky-700" />
              Export This Route .xlsx
            </button>
            <button
              type="button"
              onClick={() => onExportRouteExcel('all_routes_separate', currentPlan)}
              className="gd-ui-btn inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-emerald-800 bg-emerald-50 border border-emerald-300 hover:bg-emerald-100 rounded-md whitespace-nowrap"
            >
              <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-700" />
              All Routes Separate Sheets .xlsx
            </button>
            <button
              type="button"
              onClick={() => window.print()}
              className="gd-ui-btn inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md whitespace-nowrap"
            >
              <Printer className="w-3.5 h-3.5" />
              Print B&amp;W
            </button>
          </div>
        </div>
      </div>

      {/* SUB-TAB 1: ROUTE ORDER SHEET */}
      {subTab === 'route_sheet' && (
        <div className="space-y-4">
          {/* Toolbar + Quick Truck Creation Bar */}
          <div className="no-print bg-white border border-slate-200 rounded-lg px-4 py-3 flex flex-wrap items-center justify-between gap-3">
            <div className="flex flex-wrap items-center gap-2">
              <div className="relative">
                <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
                <input
                  type="text"
                  value={searchQuery}
                  onChange={(e) => setSearchQuery(e.target.value)}
                  placeholder="Filter party, AG, DR, SKU..."
                  className="pl-8 pr-3 py-1.5 text-xs border border-slate-300 rounded-md w-52 focus:outline-none focus:ring-2 focus:ring-sky-600"
                />
              </div>

              <div className="inline-flex items-center gap-1 text-xs border border-slate-300 rounded-md p-0.5 bg-slate-50">
                <Filter className="w-3 h-3 text-slate-500 ml-1.5" />
                {(
                  [
                    ['ALL', 'All'],
                    ['AVAILABLE', 'FG Ready'],
                    ['SHORTAGE', 'Shortage'],
                  ] as const
                ).map(([st, label]) => (
                  <button
                    key={st}
                    type="button"
                    onClick={() => setStatusFilter(st)}
                    className={`px-2 py-1 text-[11px] font-medium rounded whitespace-nowrap ${
                      statusFilter === st
                        ? 'bg-white text-slate-900 shadow-sm font-semibold'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    {label}
                  </button>
                ))}
              </div>

              <button
                type="button"
                onClick={() => setSortByOldest((v) => !v)}
                title="Purane Pending Orders ko sabse upar rakhein (FIFO)"
                className={`px-2.5 py-1.5 text-[11px] font-semibold rounded-md border whitespace-nowrap ${
                  sortByOldest
                    ? 'bg-amber-700 text-white border-amber-700'
                    : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
                }`}
              >
                Oldest First (FIFO)
              </button>

              {fgStock.length > 0 && (
                <button
                  type="button"
                  onClick={handleSelectOnlyFullStock}
                  className="px-2.5 py-1.5 text-[11px] font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md whitespace-nowrap"
                >
                  Uncheck Zero-Stock
                </button>
              )}
              {excludedIds.size > 0 && (
                <button
                  type="button"
                  onClick={handleIncludeAll}
                  className="px-2.5 py-1.5 text-[11px] font-medium text-sky-700 bg-sky-50 border border-sky-200 hover:bg-sky-100 rounded-md whitespace-nowrap"
                >
                  Include All ({currentPlan.lines.length})
                </button>
              )}
              {(priorityOrderIds.length > 0 ||
                excludedIds.size > 0 ||
                Object.keys(manualOverrides).length > 0) && (
                <button
                  type="button"
                  onClick={handleResetPlanAdjustments}
                  className="inline-flex items-center gap-1 px-2.5 py-1.5 text-[11px] font-medium text-slate-600 hover:text-slate-900 border border-slate-200 rounded-md whitespace-nowrap"
                >
                  <RotateCcw className="w-3 h-3" />
                  Reset Edits
                </button>
              )}
            </div>

            {/* Direct Truck Dispatch Action */}
            <div className="flex flex-wrap items-center gap-2">
              <button
                type="button"
                onClick={handleCopyShortageSummary}
                className="inline-flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-medium text-amber-800 bg-amber-50 border border-amber-300 hover:bg-amber-100 rounded-md whitespace-nowrap"
              >
                {copiedAction === 'shortage' ? (
                  <Check className="w-3.5 h-3.5" />
                ) : (
                  <Copy className="w-3.5 h-3.5" />
                )}
                Copy Shortages
              </button>
              <button
                type="button"
                onClick={handleCopyWhatsAppRoutePlan}
                className="inline-flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-medium text-emerald-800 bg-emerald-50 border border-emerald-300 hover:bg-emerald-100 rounded-md whitespace-nowrap"
              >
                {copiedAction === 'whatsapp' ? (
                  <Check className="w-3.5 h-3.5" />
                ) : (
                  <Copy className="w-3.5 h-3.5" />
                )}
                WhatsApp Route Plan
              </button>

              <div className="flex items-center gap-1.5 pl-2 border-l border-slate-200">
                <input
                  type="text"
                  value={dispatchVehicleNo}
                  onChange={(e) => setDispatchVehicleNo(e.target.value.toUpperCase())}
                  placeholder="Gaadi No e.g. HR38X1446"
                  className="px-2.5 py-1.5 text-xs font-mono-num uppercase border border-slate-300 rounded-md w-40 bg-amber-50/40 focus:outline-none focus:ring-2 focus:ring-blue-600"
                />
                <button
                  type="button"
                  onClick={handleDispatchFullRoute}
                  disabled={!dispatchVehicleNo.trim() || currentPlan.totalAllocatedQty <= 0}
                  className="inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 disabled:opacity-45 disabled:cursor-not-allowed rounded-md whitespace-nowrap"
                >
                  <Truck className="w-3.5 h-3.5" />
                  Create Truck Demand ({currentPlan.totalAllocatedQty})
                </button>
              </div>
            </div>
          </div>

          {currentPlan.totalAllocatedMt > 0 && (
            <TruckCostOptimizerCard
              totalMt={currentPlan.totalAllocatedMt}
              totalBags={currentPlan.totalAllocatedQty}
              vehicleDirectory={vehicleDirectory}
            />
          )}

          {/* Order-Wise Route Demand Table */}
          <div className="print-bw bg-white border border-slate-200 rounded-lg overflow-hidden">
            <div className="overflow-x-auto">
              <table className="w-full border-collapse text-xs">
                <thead>
                  <tr className="bg-slate-900 text-white">
                    <th className="py-2.5 px-2 text-center font-semibold border-b border-slate-700 w-10">
                      Use
                    </th>
                    <th className="py-2.5 px-2 text-center font-semibold border-b border-slate-700 w-16">
                      Priority
                    </th>
                    <th className="py-2.5 px-2.5 text-center font-semibold border-b border-slate-700">
                      Route
                    </th>
                    <th className="py-2.5 px-2.5 text-left font-semibold border-b border-slate-700">
                      Sales Order
                    </th>
                    <th className="py-2.5 px-2.5 text-center font-semibold border-b border-slate-700">
                      AG
                    </th>
                    <th className="py-2.5 px-2.5 text-left font-semibold border-b border-slate-700">
                      DR / POS
                    </th>
                    <th className="py-2.5 px-2.5 text-left font-semibold border-b border-slate-700">
                      Party Name
                    </th>
                    <th className="py-2.5 px-2.5 text-left font-semibold border-b border-slate-700">
                      Material
                    </th>
                    <th className="py-2.5 px-2.5 text-left font-semibold border-b border-slate-700">
                      Product Description
                    </th>
                    <th className="py-2.5 px-2.5 text-right font-semibold border-b border-slate-700">
                      Pending
                    </th>
                    <th className="py-2.5 px-2.5 text-right font-semibold border-b border-slate-700">
                      FG Avail
                    </th>
                    <th className="py-2.5 px-2.5 text-right font-semibold border-b border-slate-700 bg-sky-900">
                      Plan Qty
                    </th>
                    <th className="py-2.5 px-2.5 text-right font-semibold border-b border-slate-700">
                      Short
                    </th>
                    <th className="py-2.5 px-2.5 text-left font-semibold border-b border-slate-700">
                      Stock Status
                    </th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-200">
                  {visibleLines.length === 0 ? (
                    <tr>
                      <td colSpan={14} className="py-10 text-center text-slate-500">
                        No route order lines match your current search or filter.
                      </td>
                    </tr>
                  ) : (
                    renderedVisibleLines.map((line) => {
                      const hasOverride = line.rowId in manualOverrides;
                      return (
                        <tr
                          key={line.rowId}
                          className={`${
                            !line.included
                              ? 'bg-slate-50 text-slate-400'
                              : line.stockStatus === 'NO_STOCK'
                              ? 'bg-red-50/40'
                              : line.stockStatus === 'PARTIAL_STOCK'
                              ? 'bg-amber-50/40'
                              : 'hover:bg-slate-50'
                          }`}
                        >
                          <td className="py-1.5 px-2 text-center">
                            <button
                              type="button"
                              onClick={() => handleToggleInclude(line.rowId)}
                              aria-label={line.included ? 'Exclude line' : 'Include line'}
                              className="p-1 text-slate-600 hover:text-slate-900"
                            >
                              {line.included ? (
                                <CheckSquare className="w-4 h-4 text-sky-700" />
                              ) : (
                                <Square className="w-4 h-4 text-slate-400" />
                              )}
                            </button>
                          </td>
                          <td className="py-1.5 px-2 text-center">
                            <div className="inline-flex items-center gap-0.5 font-mono-num">
                              <span className="text-[11px] text-slate-500 w-5 text-right">
                                {line.sr}
                              </span>
                              <button
                                type="button"
                                onClick={() => handleMovePriority(line.rowId, -1)}
                                title="Move higher priority"
                                className="p-0.5 text-slate-400 hover:text-slate-900"
                              >
                                <ArrowUp className="w-3 h-3" />
                              </button>
                              <button
                                type="button"
                                onClick={() => handleMovePriority(line.rowId, 1)}
                                title="Move lower priority"
                                className="p-0.5 text-slate-400 hover:text-slate-900"
                              >
                                <ArrowDown className="w-3 h-3" />
                              </button>
                            </div>
                          </td>
                          <td className="py-1.5 px-2.5 text-center font-mono-num font-semibold text-slate-700">
                            {line.route}
                          </td>
                          <td className="py-1.5 px-2.5 font-mono-num">
                            <div className="flex items-center gap-1.5 flex-wrap">
                              <CopyableValue value={line.salesOrder} label="Sales Order" />
                              {(() => {
                                const age = rowOrderAgeMap.get(line.rowId);
                                if (age === undefined || age < 1) return null;
                                return (
                                  <span
                                    className={`px-1 py-0.2 rounded text-[10px] font-bold ${
                                      age >= 7
                                        ? 'bg-red-100 text-red-800'
                                        : age >= 3
                                        ? 'bg-amber-100 text-amber-900'
                                        : 'bg-slate-100 text-slate-600'
                                    }`}
                                  >
                                    {age}d
                                  </span>
                                );
                              })()}
                            </div>
                          </td>
                          <td className="py-1.5 px-2.5 text-center font-mono-num font-semibold text-slate-800">
                            {line.agNo || '—'}
                          </td>
                          <td className="py-1.5 px-2.5 font-mono-num">
                            <CopyableValue value={line.drCode} label="DR Code" />
                            {line.posCode && line.posCode !== line.drCode && (
                              <span className="ml-1 text-[11px] text-sky-700 font-semibold">
                                / {line.posCode}
                              </span>
                            )}
                          </td>
                          <td className="py-1.5 px-2.5 font-medium text-slate-900 max-w-[200px] truncate">
                            {line.partyName}
                          </td>
                          <td className="py-1.5 px-2.5 font-mono-num text-slate-700">
                            <CopyableValue value={line.materialCode} label="Material Code" />
                          </td>
                          <td className="py-1.5 px-2.5 text-slate-800 max-w-[220px] truncate">
                            {line.productDescription}
                          </td>
                          <td className="py-1.5 px-2.5 text-right font-mono-num font-medium text-slate-700">
                            {line.netPendingQty}
                          </td>
                          <td className="py-1.5 px-2.5 text-right font-mono-num text-slate-600">
                            {line.fgAvailableBeforeLine !== null
                              ? line.fgAvailableBeforeLine
                              : '—'}
                          </td>
                          <td className="py-1.5 px-2 text-right font-mono-num">
                            <input
                              type="number"
                              min={0}
                              max={line.netPendingQty}
                              disabled={!line.included}
                              value={line.allocatedQty}
                              onChange={(e) => handleOverrideQty(line.rowId, e.target.value)}
                              className={`w-16 px-1.5 py-1 text-right text-xs font-mono-num font-semibold border rounded focus:outline-none focus:ring-1 focus:ring-sky-600 ${
                                hasOverride
                                  ? 'border-blue-400 bg-blue-50 text-blue-900'
                                  : 'border-slate-300 bg-white text-slate-900'
                              }`}
                            />
                          </td>
                          <td
                            className={`py-1.5 px-2.5 text-right font-mono-num font-semibold ${
                              line.shortageQty > 0 ? 'text-red-700' : 'text-slate-400'
                            }`}
                          >
                            {line.shortageQty > 0 ? line.shortageQty : '0'}
                          </td>
                          <td className="py-1.5 px-2.5 whitespace-nowrap">
                            {!line.included ? (
                              <span className="text-slate-400">Excluded</span>
                            ) : line.stockStatus === 'FULL_STOCK' ? (
                              <span className="font-semibold text-emerald-700">
                                Full Stock · {line.allocatedMt.toFixed(2)} MT
                              </span>
                            ) : line.stockStatus === 'PARTIAL_STOCK' ? (
                              <span className="font-semibold text-amber-700">
                                Partial · Short {line.shortageQty}
                              </span>
                            ) : line.stockStatus === 'NO_STOCK' ? (
                              <span className="font-semibold text-red-700">
                                Out of FG Stock
                              </span>
                            ) : (
                              <span className="text-slate-500">
                                No FG File · {line.allocatedMt.toFixed(2)} MT
                              </span>
                            )}
                          </td>
                        </tr>
                      );
                    })
                  )}
                </tbody>
                {visibleLines.length > 0 && (
                  <tfoot>
                    <tr className="bg-slate-100 border-t-2 border-slate-300 font-semibold text-slate-900">
                      <td colSpan={9} className="py-2.5 px-3 text-right">
                        VISIBLE TOTAL ({visibleLines.filter((l) => l.included).length} active lines):
                      </td>
                      <td className="py-2.5 px-2.5 text-right font-mono-num">
                        {visibleLines.reduce((s, l) => s + l.netPendingQty, 0).toLocaleString()}
                      </td>
                      <td className="py-2.5 px-2.5 text-right font-mono-num text-slate-500">—</td>
                      <td className="py-2.5 px-2.5 text-right font-mono-num text-emerald-800">
                        {visibleLines.reduce((s, l) => s + l.allocatedQty, 0).toLocaleString()}
                      </td>
                      <td className="py-2.5 px-2.5 text-right font-mono-num text-red-700">
                        {visibleLines.reduce((s, l) => s + l.shortageQty, 0).toLocaleString()}
                      </td>
                      <td className="py-2.5 px-2.5 font-mono-num text-slate-700">
                        {visibleLines
                          .reduce((s, l) => s + l.allocatedMt, 0)
                          .toFixed(2)}{' '}
                        MT
                      </td>
                    </tr>
                  </tfoot>
                )}
              </table>
            </div>
            {visibleLines.length > ROUTE_PAGE_SIZE && (
              <div className="no-print px-4 py-2 border-t border-slate-200 bg-slate-50 flex flex-wrap items-center justify-between gap-2 text-xs text-slate-600">
                <span>
                  Showing{' '}
                  <strong className="font-mono-num text-slate-900">
                    {showAllLines
                      ? `1-${visibleLines.length}`
                      : `${(safeLinePage - 1) * ROUTE_PAGE_SIZE + 1}-${Math.min(
                          safeLinePage * ROUTE_PAGE_SIZE,
                          visibleLines.length
                        )}`}
                  </strong>{' '}
                  of <strong className="font-mono-num text-slate-900">{visibleLines.length}</strong>{' '}
                  route lines
                </span>
                <div className="flex items-center gap-1.5">
                  {!showAllLines && (
                    <>
                      <button
                        type="button"
                        disabled={safeLinePage <= 1}
                        onClick={() => setLinePage((p) => Math.max(1, p - 1))}
                        className="px-2.5 py-1 border border-slate-300 rounded bg-white hover:bg-slate-50 disabled:opacity-40"
                      >
                        Prev
                      </button>
                      <span className="px-2 font-mono-num">
                        Page {safeLinePage} / {totalLinePages}
                      </span>
                      <button
                        type="button"
                        disabled={safeLinePage >= totalLinePages}
                        onClick={() => setLinePage((p) => Math.min(totalLinePages, p + 1))}
                        className="px-2.5 py-1 border border-slate-300 rounded bg-white hover:bg-slate-50 disabled:opacity-40"
                      >
                        Next
                      </button>
                    </>
                  )}
                  <button
                    type="button"
                    onClick={() => setShowAllLines((prev) => !prev)}
                    className="px-2.5 py-1 border border-slate-300 rounded bg-white hover:bg-slate-100 font-medium text-slate-700"
                  >
                    {showAllLines ? 'Paginate (100/page)' : `Show All (${visibleLines.length})`}
                  </button>
                </div>
              </div>
            )}
          </div>

          {/* Material-Wise FG Stock Check Table */}
          {currentPlan.materialSummaries.length > 0 && (
            <div className="print-bw bg-white border border-slate-200 rounded-lg overflow-hidden">
              <div className="px-4 py-3 border-b border-slate-200 flex items-center justify-between">
                <div>
                  <h2 className="text-sm font-semibold text-slate-900">
                    Material-Wise FG Stock Requirement ({effectiveSelectedRoute})
                  </h2>
                  <p className="text-xs text-slate-500">
                    Exact comparison between Route Demand and available Current FG Stock per SKU
                  </p>
                </div>
              </div>
              <div className="overflow-x-auto">
                <table className="w-full border-collapse text-xs">
                  <thead>
                    <tr className="bg-teal-800 text-white">
                      <th className="py-2 px-3 text-center font-semibold">SR</th>
                      <th className="py-2 px-3 text-left font-semibold">Material Code</th>
                      <th className="py-2 px-3 text-left font-semibold">Product Description</th>
                      <th className="py-2 px-3 text-right font-semibold">Route Demand</th>
                      <th className="py-2 px-3 text-right font-semibold">Gross FG Stock</th>
                      <th className="py-2 px-3 text-right font-semibold">Committed Archive</th>
                      <th className="py-2 px-3 text-right font-semibold">FG Avail Start</th>
                      <th className="py-2 px-3 text-right font-semibold">Route Plan Qty</th>
                      <th className="py-2 px-3 text-right font-semibold">Shortage Qty</th>
                      <th className="py-2 px-3 text-right font-semibold">Ending FG Stock</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-200">
                    {currentPlan.materialSummaries.map((m, idx) => (
                      <tr
                        key={`${m.materialCode}_${idx}`}
                        className={m.shortageQty > 0 ? 'bg-red-50/40' : 'hover:bg-slate-50'}
                      >
                        <td className="py-2 px-3 text-center font-mono-num text-slate-500">
                          {idx + 1}
                        </td>
                        <td className="py-2 px-3 font-mono-num font-medium">
                          <CopyableValue value={m.materialCode} label="Material Code" />
                        </td>
                        <td className="py-2 px-3 font-medium text-slate-900">
                          {m.productDescription}
                        </td>
                        <td className="py-2 px-3 text-right font-mono-num">{m.routeDemandQty}</td>
                        <td className="py-2 px-3 text-right font-mono-num">
                          {m.fgTotalStock !== null ? m.fgTotalStock : '—'}
                        </td>
                        <td className="py-2 px-3 text-right font-mono-num text-slate-600">
                          {m.fgCommittedOther}
                        </td>
                        <td className="py-2 px-3 text-right font-mono-num font-medium">
                          {m.fgAvailableStart !== null ? m.fgAvailableStart : '—'}
                        </td>
                        <td className="py-2 px-3 text-right font-mono-num font-semibold text-emerald-700">
                          {m.allocatedQty}
                        </td>
                        <td
                          className={`py-2 px-3 text-right font-mono-num font-semibold ${
                            m.shortageQty > 0 ? 'text-red-700' : 'text-slate-400'
                          }`}
                        >
                          {m.shortageQty}
                        </td>
                        <td className="py-2 px-3 text-right font-mono-num font-medium text-slate-700">
                          {m.fgEndingBalance !== null ? m.fgEndingBalance : '—'}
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

      {/* SUB-TAB 2: CURRENT FG STOCK MASTER */}
      {subTab === 'fg_master' && (
        <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
          <div className="px-4 py-3 border-b border-slate-200 flex flex-wrap items-center justify-between gap-3">
            <div>
              <h2 className="text-sm font-semibold text-slate-900">
                Current Finished Goods (FG) Stock Master
              </h2>
              <p className="text-xs text-slate-500">
                Edit godown stock inline, import SAP MB52/MMBE sheet, or pull SKUs directly from
                pending orders.
              </p>
            </div>
            <div className="flex flex-wrap items-center gap-2">
              <div className="relative">
                <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
                <input
                  type="text"
                  value={fgSearch}
                  onChange={(e) => setFgSearch(e.target.value)}
                  placeholder="Search SKU or description..."
                  className="pl-8 pr-3 py-1.5 text-xs border border-slate-300 rounded-md w-48 focus:outline-none focus:ring-2 focus:ring-sky-600"
                />
              </div>
              <button
                type="button"
                onClick={handleSyncMissingSkusFromPending}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md whitespace-nowrap"
              >
                <RefreshCw className="w-3.5 h-3.5" />
                Add Missing Pending SKUs
              </button>
              <button
                type="button"
                onClick={() => handleLoadSampleFg('full')}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-sky-800 bg-sky-50 border border-sky-200 hover:bg-sky-100 rounded-md whitespace-nowrap"
              >
                <PackageCheck className="w-3.5 h-3.5" />
                Match 100% Pending Stock
              </button>
              {editableFgStock.length > 0 && (
                <button
                  type="button"
                  onClick={() => onUpdateFgStock([])}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-red-700 bg-white border border-red-200 hover:bg-red-50 rounded-md whitespace-nowrap"
                >
                  <Trash2 className="w-3.5 h-3.5" />
                  Clear Stock
                </button>
              )}
            </div>
          </div>

          {/* Add Single SKU Row */}
          <div className="px-4 py-3 bg-slate-50 border-b border-slate-200 flex flex-wrap items-center gap-2">
            <input
              type="text"
              value={newSkuCode}
              onChange={(e) => setNewSkuCode(e.target.value.toUpperCase())}
              placeholder="Material Code e.g. MAT-101"
              className="px-2.5 py-1.5 text-xs font-mono-num uppercase bg-white border border-slate-300 rounded-md w-40"
            />
            <input
              type="text"
              value={newSkuDesc}
              onChange={(e) => setNewSkuDesc(e.target.value)}
              placeholder="Product Description (optional)"
              className="px-2.5 py-1.5 text-xs bg-white border border-slate-300 rounded-md flex-1 min-w-[180px]"
            />
            <input
              type="number"
              min={0}
              value={newSkuQty}
              onChange={(e) => setNewSkuQty(e.target.value)}
              placeholder="Current FG Stock Qty"
              className="px-2.5 py-1.5 text-xs font-mono-num bg-white border border-slate-300 rounded-md w-36"
            />
            <button
              type="button"
              onClick={handleAddManualFgSku}
              disabled={!newSkuCode.trim()}
              className="inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-semibold text-white bg-slate-900 hover:bg-slate-800 disabled:opacity-45 rounded-md whitespace-nowrap"
            >
              <Plus className="w-3.5 h-3.5" />
              Add / Update SKU
            </button>
          </div>

          <div className="overflow-x-auto">
            <table className="w-full border-collapse text-xs">
              <thead>
                <tr className="bg-slate-900 text-white">
                  <th className="py-2.5 px-3 text-center font-semibold w-12">SR</th>
                  <th className="py-2.5 px-3 text-left font-semibold">Material Code</th>
                  <th className="py-2.5 px-3 text-left font-semibold">Product Description</th>
                  <th className="py-2.5 px-3 text-left font-semibold">Godown / Location</th>
                  <th className="py-2.5 px-3 text-right font-semibold">Opening / Physical (Edit)</th>
                  <th className="py-2.5 px-3 text-right font-semibold">Demands (−)</th>
                  <th className="py-2.5 px-3 text-right font-semibold bg-sky-900">Live FG Stock</th>
                  <th className="py-2.5 px-3 text-center font-semibold w-16">Delete</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200">
                {visibleFgItems.length === 0 ? (
                  <tr>
                    <td colSpan={8} className="py-10 text-center text-slate-500">
                      No FG stock rows loaded yet. Import an Excel/CSV file or add a SKU above.
                    </td>
                  </tr>
                ) : (
                  visibleFgItems.map((item, idx) => {
                    const norm = normalizeSkuKey(item.materialCode);
                    const phys = Math.max(0, Number(item.stockQty) || 0);
                    const committed = norm ? committedFgBySku.get(norm) || 0 : 0;
                    const netBal = phys - committed;
                    const liveAvail = Math.max(0, netBal);
                    return (
                      <tr key={item.id} className={netBal < 0 ? 'bg-red-50/40' : 'hover:bg-slate-50'}>
                        <td className="py-2 px-3 text-center font-mono-num text-slate-500">
                          {idx + 1}
                        </td>
                        <td className="py-2 px-3 font-mono-num font-semibold text-slate-900">
                          {item.materialCode}
                        </td>
                        <td className="py-2 px-3 text-slate-800">{item.productDescription}</td>
                        <td className="py-2 px-3 font-mono-num text-slate-600">
                          {item.batchOrLocation || 'FG-MAIN'}
                        </td>
                        <td className="py-1.5 px-3 text-right">
                          <input
                            type="number"
                            min={0}
                            value={item.stockQty}
                            onChange={(e) => handleFgQtyEdit(item.id, Number(e.target.value))}
                            className="w-28 px-2.5 py-1 text-right font-mono-num font-semibold border border-slate-300 rounded bg-amber-50/40 focus:outline-none focus:ring-2 focus:ring-sky-600"
                          />
                        </td>
                        <td className="py-2 px-3 text-right font-mono-num font-semibold text-amber-800">
                          {committed > 0 ? `−${committed.toLocaleString()}` : '0'}
                        </td>
                        <td
                          className={`py-2 px-3 text-right font-mono-num font-bold ${
                            netBal < 0
                              ? 'text-red-700'
                              : committed > 0
                              ? 'text-sky-800'
                              : 'text-emerald-800'
                          }`}
                        >
                          {liveAvail.toLocaleString()}
                          {netBal < 0 && (
                            <span className="ml-1 text-[10px] font-semibold text-red-700">
                              ({netBal})
                            </span>
                          )}
                        </td>
                        <td className="py-2 px-3 text-center">
                          <button
                            type="button"
                            onClick={() =>
                              onUpdateFgStock(editableFgStock.filter((f) => f.id !== item.id))
                            }
                            aria-label={`Remove ${item.materialCode}`}
                            className="p-1 text-slate-400 hover:text-red-700"
                          >
                            <Trash2 className="w-3.5 h-3.5" />
                          </button>
                        </td>
                      </tr>
                    );
                  })
                )}
              </tbody>
              {visibleFgItems.length > 0 && (
                <tfoot>
                  <tr className="bg-slate-100 border-t-2 border-slate-300 font-semibold text-slate-900">
                    <td colSpan={4} className="py-2.5 px-3 text-right">
                      TOTAL ({visibleFgItems.length} SKUs):
                    </td>
                    <td className="py-2.5 px-3 text-right font-mono-num">
                      {visibleFgItems
                        .reduce((s, it) => s + Math.max(0, Number(it.stockQty) || 0), 0)
                        .toLocaleString()}
                    </td>
                    <td className="py-2.5 px-3 text-right font-mono-num text-amber-800">
                      −
                      {visibleFgItems
                        .reduce((s, it) => {
                          const norm = normalizeSkuKey(it.materialCode);
                          return s + (norm ? committedFgBySku.get(norm) || 0 : 0);
                        }, 0)
                        .toLocaleString()}
                    </td>
                    <td className="py-2.5 px-3 text-right font-mono-num font-bold text-sky-800">
                      {visibleFgItems
                        .reduce((s, it) => {
                          const norm = normalizeSkuKey(it.materialCode);
                          const phys = Math.max(0, Number(it.stockQty) || 0);
                          const comm = norm ? committedFgBySku.get(norm) || 0 : 0;
                          return s + Math.max(0, phys - comm);
                        }, 0)
                        .toLocaleString()}
                    </td>
                    <td />
                  </tr>
                </tfoot>
              )}
            </table>
          </div>
        </div>
      )}

      {/* SUB-TAB 3: TRUCK CAPACITY AUTO-SPLITTER */}
      {subTab === 'truck_split' && (
        <div className="space-y-4">
          <div className="bg-white border border-slate-200 rounded-lg px-4 py-3 flex flex-wrap items-center justify-between gap-3">
            <div>
              <h2 className="text-sm font-semibold text-slate-900">
                Multi-Truck Capacity Auto-Splitter — Route {effectiveSelectedRoute}
              </h2>
              <p className="text-xs text-slate-500">
                Automatically groups FG-allocated parties on this route into sequential truck loads
                matching your vehicle tonnage capacity.
              </p>
            </div>
            <div className="flex items-center gap-2">
              <span className="text-xs font-medium text-slate-600">Truck Capacity (MT):</span>
              {[10, 15, 20, 25, 30].map((cap) => (
                <button
                  key={cap}
                  type="button"
                  onClick={() => setTruckCapMt(cap)}
                  className={`px-2.5 py-1 text-xs font-mono-num font-semibold rounded border whitespace-nowrap ${
                    truckCapMt === cap
                      ? 'bg-slate-900 text-white border-slate-900'
                      : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
                  }`}
                >
                  {cap} MT
                </button>
              ))}
              <input
                type="number"
                min={1}
                step={0.5}
                value={truckCapMt}
                onChange={(e) => setTruckCapMt(Math.max(1, Number(e.target.value) || 15))}
                aria-label="Custom Truck Capacity MT"
                className="w-16 px-2 py-1 text-xs font-mono-num border border-slate-300 rounded bg-white text-right"
              />
            </div>
          </div>

          {truckTrips.length === 0 ? (
            <div className="bg-white border border-slate-200 rounded-lg p-10 text-center text-sm text-slate-500">
              No FG-allocated quantities available on Route {effectiveSelectedRoute} to split into
              trucks.
            </div>
          ) : (
            <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
              {truckTrips.map((trip) => {
                const tripVeh = tripVehicles[trip.tripNo] || '';
                return (
                  <div
                    key={trip.tripNo}
                    className="bg-white border border-slate-200 rounded-lg p-4 flex flex-col justify-between gap-4"
                  >
                    <div className="space-y-3">
                      <div className="flex items-center justify-between border-b border-slate-100 pb-2.5">
                        <div>
                          <div className="text-sm font-semibold text-slate-900">
                            Trip #{trip.tripNo} — {trip.parties.length} Parties
                          </div>
                          <div className="text-xs text-slate-500 font-mono-num mt-0.5">
                            {trip.totalQty} Units · {trip.totalMt.toFixed(2)} MT / {truckCapMt} MT (
                            {trip.utilizationPct}%)
                          </div>
                        </div>
                        <span
                          className={`text-xs font-semibold font-mono-num ${
                            trip.utilizationPct > 102 ? 'text-red-700' : 'text-emerald-700'
                          }`}
                        >
                          {trip.utilizationPct}% Load
                        </span>
                      </div>

                      <div className="divide-y divide-slate-100 max-h-52 overflow-y-auto">
                        {trip.parties.map((p, idx) => (
                          <div
                            key={`${p.drCode}_${p.agNo}_${idx}`}
                            className="py-1.5 flex items-center justify-between gap-2 text-xs"
                          >
                            <div className="min-w-0 truncate">
                              <span className="font-mono-num font-semibold text-slate-800 mr-2">
                                {p.agNo ? `AG ${p.agNo}` : p.drCode}
                              </span>
                              <span className="text-slate-700">{p.partyName}</span>
                            </div>
                            <span className="font-mono-num font-medium text-slate-900 shrink-0">
                              {p.qty} ({p.mt.toFixed(2)} MT)
                            </span>
                          </div>
                        ))}
                      </div>
                    </div>

                    <div className="pt-3 border-t border-slate-100 flex items-center gap-2">
                      <input
                        type="text"
                        value={tripVeh}
                        onChange={(e) =>
                          setTripVehicles((prev) => ({
                            ...prev,
                            [trip.tripNo]: e.target.value.toUpperCase(),
                          }))
                        }
                        placeholder="Enter Gaadi No..."
                        className="flex-1 px-2.5 py-1.5 text-xs font-mono-num uppercase border border-slate-300 rounded-md bg-amber-50/40 focus:outline-none focus:ring-2 focus:ring-blue-600"
                      />
                      <button
                        type="button"
                        disabled={!tripVeh.trim()}
                        onClick={() =>
                          handleDispatchTrip(
                            trip.tripNo,
                            trip.parties.flatMap((p) => p.lineIds)
                          )
                        }
                        className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 disabled:opacity-45 rounded-md whitespace-nowrap"
                      >
                        <Truck className="w-3.5 h-3.5" />
                        Dispatch Trip #{trip.tripNo}
                      </button>
                    </div>
                  </div>
                );
              })}
            </div>
          )}
        </div>
      )}
    </div>
  );
});
