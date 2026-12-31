import React, { useDeferredValue, useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  BarChart3,
  Bot,
  Calendar,
  Check,
  CheckCircle2,
  ChevronLeft,
  ChevronRight,
  ClipboardCheck,
  ClipboardPaste,
  Clock,
  Copy,
  DatabaseBackup,
  Download,
  Eye,
  FileSpreadsheet,
  FileText,
  GitMerge,
  Keyboard,
  Layers,
  Lock,
  MessageSquareText,
  MinusCircle,
  Pencil,
  Plus,
  Printer,
  RotateCcw,
  Search,
  SlidersHorizontal,
  Sparkles,
  Trash2,
  Truck,
  Undo2,
  Unlock,
  Upload,
  X,
} from 'lucide-react';
import {
  ArchiveBackupSnapshot,
  ArchiveRecord,
  BulkObdPairMatch,
  CleanedOrderRow,
  DayCloseRecord,
  DemandLogisticsMeta,
  DemandMatrixData,
  FgDeductionMode,
  FgStockItem,
  PendingDiffSummary,
  PendingUploadBatch,
  ProductTallyRow,
  RemainingBalanceRow,
  SapPunchLine,
  ShortNameAliases,
  ToastNotice,
  VehicleSummaryRow,
  WorkspaceBrandingConfig,
  WorkspaceOpsConfig,
} from '../types/demand';
import { PendingOrderSummaryPanel } from './PendingOrderSummaryPanel';
import { copyTextToClipboard, uniqueNonEmpty } from '../utils/clipboard';
import { getDemandColorTheme } from '../utils/colorEngine';
import { getSpreadsheetFileAccept } from '../utils/watchFolderSync';
import {
  buildArchiveBatchBreakdown,
  buildDemandMatrixFromArchiveIds,
  buildSapPunchList,
  buildSapVl01nGridText,
  buildSapVl01nVbsScript,
  computeOrderAgeDays,
  enrichMatrixOrderMetadata,
  formatDispatchChannelLabel,
  formatDisplayDate,
  formatDisplayDateTime,
  getDemandMetaEntry,
  getDistinctDemandSummaries,
  localDateIso,
  normalizeDateIso,
  normalizeSkuKey,
  parseUnitWeightKg,
  UNBATCHED_ARCHIVE_KEY,
} from '../utils/demandEngine';
import {
  isHoldPlaceholderVehicle,
  parseBulkObdPairLines,
} from '../utils/dispatchExtras';
import {
  buildDailyPlanVsBillingReport,
  buildPartyDispatchWhatsAppText,
  buildWhatsAppShareUrl,
  computeSapCollectiveClusters,
  DAILY_VARIANCE_REASON_PRESETS,
} from '../utils/opsEngine';
import { exportDailyPlanVsBillingExcel } from '../utils/excelIO';
import {
  exportBatchDemandsPdf,
  exportBatchThermalSlipsPdf,
  exportManagerShiftSummaryPdf,
} from '../utils/shiftReportsPdf';
import {
  getSoCopyProgress,
  normalizeSalesOrderKey,
  useCopiedSalesOrders,
} from '../utils/soCopyTracker';
import { CopyableValue, QuickCopyButton } from './CopyableValue';
import { FioriVl01nBotModal } from './FioriVl01nBotModal';

/* =========================================================
   4. SAP PUNCH LIST (OBD_Punch_Sheet)
   ========================================================= */
interface SapPunchViewProps {
  lines: SapPunchLine[];
  currentMatrix: DemandMatrixData | null;
  archive?: ArchiveRecord[];
  cleanedData?: CleanedOrderRow[];
  materialSlocs?: Record<string, string>;
  onOpenBulkObdModal?: () => void;
  onApplyCapturedObds?: (pairs: Array<{ demandId: string; obdNo: string }>) => void;
  onOpenSapBillingReconciler?: () => void;
  onExportExcel: () => void;
  onGoToDemandView: () => void;
}

export const SapPunchView: React.FC<SapPunchViewProps> = React.memo(({
  lines,
  currentMatrix,
  archive = [],
  cleanedData = [],
  materialSlocs = {},
  onOpenBulkObdModal,
  onApplyCapturedObds,
  onOpenSapBillingReconciler,
  onExportExcel,
  onGoToDemandView,
}) => {
  const [search, setSearch] = useState('');
  const deferredSearch = useDeferredValue(search);
  const [selectedDemandId, setSelectedDemandId] = useState<string>('');
  const [copiedMode, setCopiedMode] = useState<'none' | 'so' | 'mat' | 'sap_tsv' | 'vl01n' | 'full'>('none');
  const [groupBySloc, setGroupBySloc] = useState(false);
  const [stepperActive, setStepperActive] = useState(false);
  const [cursorIdx, setCursorIdx] = useState(0);
  const [fioriBotMode, setFioriBotMode] = useState<'vl01n' | 'billing' | null>(null);
  const { copiedSos, markCopied, markManyCopied, resetCopied } = useCopiedSalesOrders();

  useEffect(() => {
    setSelectedDemandId('');
  }, [currentMatrix?.demandId]);

  const demandChoices = useMemo(() => {
    const byId = new Map<
      string,
      {
        demandId: string;
        colorCode: string;
        vehicleNo: string;
        totalBags: number;
        soSet: Set<string>;
        punchedCount: number;
        lineCount: number;
      }
    >();
    const order: string[] = [];
    for (const rec of archive) {
      const did = (rec.demandId || '').trim();
      if (!did) continue;
      let e = byId.get(did);
      if (!e) {
        e = {
          demandId: did,
          colorCode: (rec.colorCode || '').trim().toUpperCase(),
          vehicleNo: (rec.vehicleNo || '').trim().toUpperCase(),
          totalBags: 0,
          soSet: new Set<string>(),
          punchedCount: 0,
          lineCount: 0,
        };
        byId.set(did, e);
        order.push(did);
      }
      e.totalBags += Number(rec.qty) || 0;
      e.lineCount += 1;
      const sk = normalizeSalesOrderKey(rec.salesOrder);
      if (sk) e.soSet.add(sk);
      if ((rec.sapObdNo || '').trim() || /SAP\s*PUNCHED|BILLED/i.test(rec.status || '')) {
        e.punchedCount += 1;
      }
    }
    const curId = currentMatrix && !currentMatrix.isMultiDemand ? currentMatrix.demandId.trim() : '';
    const list = order.map((did) => {
      const e = byId.get(did)!;
      return {
        demandId: did,
        colorCode: e.colorCode || '—',
        vehicleNo: e.vehicleNo || '—',
        totalBags: Math.round(e.totalBags * 100) / 100,
        soCount: e.soSet.size,
        obdTag: e.punchedCount === 0 ? 'Open' : e.punchedCount >= e.lineCount ? '✓ OBD' : 'Partial',
        isCurrent: Boolean(curId && curId.toUpperCase() === did.toUpperCase()),
      };
    });
    if (curId && !byId.has(curId)) {
      list.push({
        demandId: curId,
        colorCode: (currentMatrix!.colorCode || 'DRAFT').trim().toUpperCase(),
        vehicleNo: (currentMatrix!.vehicleNo || '—').trim().toUpperCase(),
        totalBags: lines.reduce((s, l) => s + l.dispatchQty, 0),
        soCount: new Set(lines.map((l) => normalizeSalesOrderKey(l.salesOrder)).filter(Boolean)).size,
        obdTag: 'Draft',
        isCurrent: true,
      });
    }
    return list;
  }, [archive, currentMatrix, lines]);

  const effectiveDemandId = useMemo(() => {
    if (selectedDemandId && demandChoices.some((d) => d.demandId === selectedDemandId)) {
      return selectedDemandId;
    }
    if (currentMatrix && !currentMatrix.isMultiDemand && currentMatrix.demandId) {
      return currentMatrix.demandId;
    }
    return '';
  }, [selectedDemandId, demandChoices, currentMatrix]);

  const activeDemandIdx = useMemo(
    () => demandChoices.findIndex((d) => d.demandId === effectiveDemandId),
    [demandChoices, effectiveDemandId]
  );

  const isViewingDifferentDemand = Boolean(
    effectiveDemandId &&
      currentMatrix &&
      !currentMatrix.isMultiDemand &&
      currentMatrix.demandId &&
      effectiveDemandId.toUpperCase() !== currentMatrix.demandId.toUpperCase()
  );

  const effectiveMatrix = useMemo(() => {
    if (!selectedDemandId) return currentMatrix;
    if (
      currentMatrix &&
      !currentMatrix.isMultiDemand &&
      currentMatrix.demandId.toUpperCase() === selectedDemandId.toUpperCase()
    ) {
      return currentMatrix;
    }
    const rebuilt = buildDemandMatrixFromArchiveIds(archive, [selectedDemandId]);
    if (!rebuilt) return currentMatrix;
    return enrichMatrixOrderMetadata(rebuilt, cleanedData, archive);
  }, [selectedDemandId, currentMatrix, archive, cleanedData]);

  const effectiveLines = useMemo(() => {
    if (!selectedDemandId) return lines;
    return buildSapPunchList(effectiveMatrix);
  }, [selectedDemandId, lines, effectiveMatrix]);

  const getLineSloc = (materialCode: string) =>
    materialSlocs[materialCode.trim().toUpperCase()] ||
    materialSlocs[normalizeSkuKey(materialCode)] ||
    'FG01';

  const filtered = useMemo(() => {
    const q = deferredSearch.trim().toLowerCase();
    const base = !q
      ? effectiveLines
      : effectiveLines.filter(
          (l) =>
            l.vehicleNo.toLowerCase().includes(q) ||
            l.drCode.toLowerCase().includes(q) ||
            l.agNo.toLowerCase().includes(q) ||
            l.salesOrder.toLowerCase().includes(q) ||
            l.materialCode.toLowerCase().includes(q) ||
            l.productDescription.toLowerCase().includes(q) ||
            (l.lineItemNo || '').toLowerCase().includes(q) ||
            (l.distributionChannel || '').toLowerCase().includes(q) ||
            (l.plantCode || '').toLowerCase().includes(q) ||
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
  }, [effectiveLines, deferredSearch, groupBySloc, materialSlocs]);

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
          ).then((ok) => {
            if (ok && cur.salesOrder) markCopied(cur.salesOrder);
          });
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
      if (mode === 'so') {
        markManyCopied(uniqueSalesOrders);
      }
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
    const text = effectiveMatrix
      ? buildSapVl01nGridText(effectiveMatrix, materialSlocs)
      : filtered
          .map((l) => [l.salesOrder, l.materialCode, l.dispatchQty, getLineSloc(l.materialCode)].join('\t'))
          .join('\n');
    void copyTextWithMode(text, 'vl01n', 'SAP VL01N Grid (SO+Mat+Qty+SLoc)');
  };

  const handleDownloadSapVbs = () => {
    if (!effectiveMatrix) return;
    const script = buildSapVl01nVbsScript(effectiveMatrix, materialSlocs);
    const blob = new Blob([script], { type: 'text/plain;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${effectiveMatrix.demandId}_${effectiveMatrix.vehicleNo || 'TRUCK'}_SAP_VL01N.vbs`;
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
      'Dist. Chl',
      'Plant',
      'Material Code',
      'Item #',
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
          l.distributionChannel || '',
          l.plantCode || '',
          l.materialCode,
          l.lineItemNo || '',
          l.productDescription,
          l.dispatchQty,
          formatDispatchChannelLabel(l.channel, l.posCode),
          l.posCode || '',
        ].join('\t')
      )
      .join('\n');
    void copyTextWithMode(`${header}\n${body}`, 'full', 'SAP Punch Table (TSV)');
  };

  if (effectiveLines.length === 0) {
    return (
      <div className="bg-white border border-slate-200 rounded-lg p-12 text-center space-y-4">
        <div>
          <h2 className="text-lg font-semibold text-slate-900">No SAP Punch Lines Yet</h2>
          <p className="text-sm text-slate-500 mt-1.5 max-w-md mx-auto">
            Generate or preview a demand first, ya neeche se kisi purani demand ko select karke uska Sales Order copy karein.
          </p>
        </div>
        {demandChoices.length > 0 && (
          <div className="inline-flex flex-wrap items-center justify-center gap-2 bg-slate-50 border border-slate-200 rounded-lg px-3 py-2">
            <select
              value={selectedDemandId}
              onChange={(e) => setSelectedDemandId(e.target.value)}
              className="px-2.5 py-1.5 text-xs font-mono-num font-semibold border border-slate-300 rounded bg-white text-slate-900"
            >
              <option value="">-- Demand Select Karein ({demandChoices.length}) --</option>
              {demandChoices.map((d) => (
                <option key={d.demandId} value={d.demandId}>
                  {d.colorCode} · {d.vehicleNo} · {d.totalBags} bags ({d.soCount} SO · {d.obdTag})
                </option>
              ))}
            </select>
          </div>
        )}
        <div>
          <button
            type="button"
            onClick={onGoToDemandView}
            className="px-4 py-2 text-sm font-medium text-white bg-blue-700 hover:bg-blue-800 rounded-md transition-colors"
          >
            Open Demand View
          </button>
        </div>
      </div>
    );
  }

  return (
    <div className="space-y-4">
      <div className="no-print bg-white border border-slate-200 rounded-lg px-4 py-3 space-y-2.5">
        {demandChoices.length > 1 && (
          <div className="flex flex-wrap items-center gap-2 pb-2 border-b border-slate-200 text-xs">
            <span className="font-semibold text-slate-700">Demand Switcher:</span>
            <button
              type="button"
              onClick={() => {
                const cur = activeDemandIdx >= 0 ? activeDemandIdx : 0;
                const prevIdx = (cur - 1 + demandChoices.length) % demandChoices.length;
                setSelectedDemandId(demandChoices[prevIdx].demandId);
              }}
              className="inline-flex items-center gap-0.5 px-2 py-1 rounded border border-slate-300 bg-white hover:bg-slate-50 text-slate-800 font-semibold"
            >
              <ChevronLeft className="w-3.5 h-3.5" />
              <span>Pichla</span>
            </button>
            <select
              value={effectiveDemandId}
              onChange={(e) => setSelectedDemandId(e.target.value)}
              className="px-2.5 py-1 rounded border border-slate-300 bg-white font-mono-num font-semibold text-slate-900 max-w-xs"
            >
              {demandChoices.map((d) => (
                <option key={d.demandId} value={d.demandId}>
                  {d.isCurrent ? '★ ' : ''}
                  {d.colorCode} · {d.vehicleNo} · {d.totalBags}b ({d.soCount} SO · {d.obdTag})
                </option>
              ))}
            </select>
            <button
              type="button"
              onClick={() => {
                const cur = activeDemandIdx >= 0 ? activeDemandIdx : 0;
                const nextIdx = (cur + 1) % demandChoices.length;
                setSelectedDemandId(demandChoices[nextIdx].demandId);
              }}
              className="inline-flex items-center gap-0.5 px-2 py-1 rounded border border-slate-300 bg-white hover:bg-slate-50 text-slate-800 font-semibold"
            >
              <span>Agla</span>
              <ChevronRight className="w-3.5 h-3.5" />
            </button>
            <span className="font-mono-num text-[11px] text-slate-500">
              ({activeDemandIdx >= 0 ? activeDemandIdx + 1 : 1}/{demandChoices.length})
            </span>
            {isViewingDifferentDemand && (
              <button
                type="button"
                onClick={() => setSelectedDemandId('')}
                className="px-2 py-1 rounded bg-blue-50 border border-blue-300 text-blue-800 hover:bg-blue-100 font-semibold text-[11px]"
              >
                ↩ Current Demand
              </button>
            )}
          </div>
        )}
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div>
            <h1 className="text-base font-semibold text-slate-900">OBD Punch Sheet (SAP Ready)</h1>
            <p className="text-xs text-slate-500 mt-0.5">
              {effectiveMatrix
                ? `Source: ${effectiveMatrix.demandId} (${effectiveMatrix.colorCode}) · Vehicle ${effectiveMatrix.vehicleNo} · ${effectiveLines.length} punch lines · ${uniqueSalesOrders.length} unique SOs`
                : `${effectiveLines.length} punch lines · ${uniqueSalesOrders.length} unique SOs ready for SAP`}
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
            title="Copy unique Sales Orders (1 per line) to paste directly into SAP VL10B Multiple Selection [Alt+C]"
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-amber-900 bg-amber-50 border border-amber-300 hover:bg-amber-100 rounded-md transition-colors whitespace-nowrap"
          >
            {copiedMode === 'so' ? (
              <Check className="w-3.5 h-3.5 text-emerald-600" />
            ) : (
              <Copy className="w-3.5 h-3.5 text-amber-700" />
            )}
            <span>
              {copiedMode === 'so'
                ? `Copied ${uniqueSalesOrders.length} SOs`
                : `Copy SO List (VL10B · ${uniqueSalesOrders.length})`}
            </span>
            <kbd className="hidden sm:inline-block px-1 text-[10px] font-mono-num opacity-75 bg-white/70 border border-amber-400 rounded">
              Alt+C
            </kbd>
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
            onClick={() => setFioriBotMode('vl01n')}
            title="Chrome SAP Fiori VL01N Auto-Punch Bot (full & partial SKU qty, Header Custom Vehicle No Out, OBD capture)"
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-indigo-700 hover:bg-indigo-800 border border-indigo-800 rounded-md transition-colors whitespace-nowrap shadow-sm"
          >
            <Bot className="w-3.5 h-3.5" />
            Fiori VL01N Bot
          </button>
          <button
            type="button"
            onClick={() => setFioriBotMode('billing')}
            title="Edge & Chrome SAP Fiori Manage Billing Documents Bulk Auto-Print Bot (Last Printed Memory + Preview Print Loop)"
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-teal-700 hover:bg-teal-800 border border-teal-800 rounded-md transition-colors whitespace-nowrap shadow-sm"
          >
            <Printer className="w-3.5 h-3.5" />
            Bill Print Bot
          </button>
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
              title="Upload SAP VL06O / Billing Excel to auto-match OBDs & detect short-billed qty [Alt+V]"
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-blue-800 bg-blue-50 border border-blue-300 hover:bg-blue-100 rounded-md transition-colors whitespace-nowrap"
            >
              <FileSpreadsheet className="w-3.5 h-3.5" />
              <span>Reconcile SAP VL06O</span>
              <kbd className="hidden sm:inline-block px-1 text-[10px] font-mono-num opacity-75 bg-white/70 border border-blue-300 rounded">
                Alt+V
              </kbd>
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
            title="Print B&W [Ctrl+P]"
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md transition-colors whitespace-nowrap"
          >
            <Printer className="w-3.5 h-3.5" />
            <span>Print B&amp;W</span>
            <kbd className="px-1 text-[10px] font-mono-num bg-slate-100 border border-slate-300 rounded">
              Ctrl+P
            </kbd>
          </button>
          <button
            type="button"
            onClick={onExportExcel}
            title="Export SAP Punch .xlsx [Ctrl+Alt+E]"
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-white bg-blue-700 hover:bg-blue-800 rounded-md transition-colors whitespace-nowrap"
          >
            <FileSpreadsheet className="w-3.5 h-3.5" />
            <span>Export Punch .xlsx</span>
            <kbd className="px-1 text-[10px] font-mono-num bg-blue-900/50 border border-blue-400/50 text-white rounded">
              Ctrl+Alt+E
            </kbd>
          </button>
          </div>
        </div>
      </div>

      {/* Sales Order Copy Progress & Next-SO Highlight Tracker */}
      {uniqueSalesOrders.length > 0 && (
        <div className="no-print bg-amber-50/75 border border-amber-200 rounded-lg px-4 py-2.5 flex flex-wrap items-center justify-between gap-2 text-xs">
          <div className="flex flex-wrap items-center gap-2.5">
            <span className="font-semibold text-slate-700">
              SO Copy Tracker:{' '}
              <strong className="font-mono-num text-emerald-700">
                {soCopyProgress.copiedCount} / {soCopyProgress.totalCount}
              </strong>{' '}
              copied
            </span>
            {soCopyProgress.nextSo ? (
              <span className="inline-flex items-center gap-1.5 px-2 py-0.5 rounded bg-amber-200 border border-amber-500 text-amber-950 font-semibold">
                <span>Next Order to Copy:</span>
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
                <kbd className="px-1 text-[10px] font-mono-num bg-white/75 border border-amber-500/60 rounded">
                  Alt+N
                </kbd>
              </button>
            )}
            {soCopyProgress.copiedCount > 0 && (
              <button
                type="button"
                onClick={() => resetCopied(uniqueSalesOrders)}
                title="Reset copied SO marks for this punch sheet"
                className="inline-flex items-center gap-1 px-2 py-1 text-xs font-medium text-slate-700 hover:text-slate-900 bg-white border border-slate-300 hover:bg-slate-50 rounded-md whitespace-nowrap"
              >
                <RotateCcw className="w-3 h-3" />
                Reset SO Marks
              </button>
            )}
          </div>
        </div>
      )}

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
              <th className="px-2.5 py-2.5 text-center font-semibold border-r border-white/15 whitespace-nowrap">Dist. Chl</th>
              <th className="px-2.5 py-2.5 text-center font-semibold border-r border-white/15 whitespace-nowrap">Plant</th>
              <th className="px-2.5 py-2.5 text-center font-semibold border-r border-white/15 whitespace-nowrap">SLoc</th>
              <th className="px-3 py-2.5 text-left font-semibold border-r border-white/15 min-w-[120px] whitespace-nowrap">Material Code</th>
              <th className="px-2 py-2.5 text-center font-semibold border-r border-white/15 whitespace-nowrap">Item #</th>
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
                key={`${line.sr}_${line.salesOrder}_${line.materialCode}_${idx}`}
                onClick={() => {
                  if (stepperActive) setCursorIdx(idx);
                }}
                className={
                  isStepped
                    ? 'bg-amber-100/80 ring-1 ring-inset ring-amber-400'
                    : soStatus === 'next'
                    ? 'bg-amber-50/70 ring-1 ring-inset ring-amber-400/70'
                    : soStatus === 'copied'
                    ? 'bg-emerald-50/35 hover:bg-emerald-50/60'
                    : 'hover:bg-slate-50'
                }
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
                <td
                  className={`px-3 py-2 font-mono-num font-semibold text-slate-900 whitespace-nowrap ${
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
                  />
                </td>
                <td className="px-2.5 py-2 text-center font-mono-num text-[11px] font-medium text-slate-700 whitespace-nowrap">
                  {line.distributionChannel || '—'}
                </td>
                <td className="px-2.5 py-2 text-center font-mono-num text-[11px] font-semibold text-slate-700 whitespace-nowrap">
                  {line.plantCode || '—'}
                </td>
                <td className="px-2.5 py-2 text-center font-mono-num text-[11px] font-semibold text-teal-800 whitespace-nowrap">
                  {sloc}
                </td>
                <td className="px-3 py-2 font-mono-num text-slate-700 whitespace-nowrap">
                  <CopyableValue value={line.materialCode} label="Material Code" iconAlwaysVisible nowrap />
                </td>
                <td className="px-2 py-2 text-center font-mono-num text-[11px] text-slate-700 whitespace-nowrap">
                  {line.lineItemNo ? `#${line.lineItemNo}` : '—'}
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
                      ).then((ok) => {
                        if (ok && line.salesOrder) markCopied(line.salesOrder);
                      })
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
              <td colSpan={12} className="px-3 py-2.5 text-right text-slate-800">
                TOTAL QTY
              </td>
              <td className="px-3 py-2.5 text-right font-mono-num text-slate-900">{totalQty}</td>
              <td className="px-3 py-2.5" />
              <td className="no-print" />
            </tr>
          </tbody>
        </table>
      </div>
      <FioriVl01nBotModal
        open={fioriBotMode !== null}
        initialMode={fioriBotMode || 'vl01n'}
        onClose={() => setFioriBotMode(null)}
        currentMatrix={effectiveMatrix}
        archive={archive}
        cleanedData={cleanedData}
        materialSlocs={materialSlocs}
        onApplyCapturedObds={onApplyCapturedObds}
        onOpenBulkObdModal={onOpenBulkObdModal}
      />
    </div>
  );
});

/* =========================================================
   DEMAND ARCHIVE (Demand_Archive)
   ========================================================= */
interface DemandArchiveViewProps {
  archive: ArchiveRecord[];
  backups?: ArchiveBackupSnapshot[];
  inspectBackupId?: string | null;
  onChangeInspectBackupId?: (id: string | null) => void;
  ephemeralPeekBackup?: ArchiveBackupSnapshot | null;
  onClearEphemeralPeek?: () => void;
  onInspectBackupFileReadOnly?: (file: File) => void;
  onReturnToLivePlanning?: () => void;
  onLoadDateForEditing?: (dateIso: string, records: ArchiveRecord[], label?: string) => void;
  cleanedData?: CleanedOrderRow[];
  demandMeta?: Record<string, DemandLogisticsMeta>;
  branding?: WorkspaceBrandingConfig;
  shortNameAliases?: ShortNameAliases;
  pendingBatches?: PendingUploadBatch[];
  defaultBagWeightKg?: number;
  hasLastSapReco?: boolean;
  lastSapRecoMismatches?: number;
  onLoadDemand: (demandId: string) => void;
  onMarkObdForId: (demandId: string) => void;
  onBulkMarkObd?: (demandIds: string[], obdNo: string) => void;
  onBulkApplyObdPairs?: (pairs: BulkObdPairMatch[]) => void;
  onMergeDemands?: (
    demandIds: string[],
    opts?: { openAfter?: boolean; preferredMasterDemandId?: string }
  ) => void;
  latestUndoSnapshot?: { id: string; label: string; detail: string } | null;
  onUndoSnapshot?: (snapId: string) => void;
  onReassignHoldVehicle?: (demandId: string, newVehicleNo: string) => void;
  onOpenBulkObdModal?: () => void;
  onOpenSapBillingReconciler?: () => void;
  onOpenBatchChallan?: () => void;
  onDeleteDemandId: (demandId: string) => void;
  onOpenBackupModal: () => void;
  onGoToQuickInput: () => void;
  onToast?: (
    tone: 'success' | 'info' | 'warning' | 'error',
    title: string,
    message: string
  ) => void;
}

const toLocalYmd = (isoOrStr: string): string => {
  const dt = new Date(isoOrStr);
  if (Number.isNaN(dt.getTime())) return '';
  const pad = (n: number) => String(n).padStart(2, '0');
  return `${dt.getFullYear()}-${pad(dt.getMonth() + 1)}-${pad(dt.getDate())}`;
};

export const DemandArchiveView: React.FC<DemandArchiveViewProps> = React.memo(({
  archive,
  backups = [],
  inspectBackupId = null,
  onChangeInspectBackupId,
  ephemeralPeekBackup = null,
  onClearEphemeralPeek,
  onInspectBackupFileReadOnly,
  onReturnToLivePlanning,
  onLoadDateForEditing,
  cleanedData = [],
  demandMeta = {},
  branding,
  shortNameAliases,
  pendingBatches = [],
  defaultBagWeightKg = 50,
  hasLastSapReco = false,
  lastSapRecoMismatches = 0,
  onLoadDemand,
  onMarkObdForId,
  onBulkMarkObd,
  onBulkApplyObdPairs,
  onMergeDemands,
  latestUndoSnapshot = null,
  onUndoSnapshot,
  onReassignHoldVehicle,
  onOpenBulkObdModal,
  onOpenSapBillingReconciler,
  onOpenBatchChallan,
  onDeleteDemandId,
  onOpenBackupModal,
  onGoToQuickInput,
  onToast,
}) => {
  const [localInspectId, setLocalInspectId] = useState<string | null>(null);
  const readOnlyFileInputRef = useRef<HTMLInputElement | null>(null);
  const effectiveInspectId = onChangeInspectBackupId ? inspectBackupId : localInspectId;
  const setInspectId = (id: string | null) => {
    if (onChangeInspectBackupId) onChangeInspectBackupId(id);
    else setLocalInspectId(id);
  };

  const DATE_PEEK_PREFIX = 'date_peek::';

  const dateSnapshotIndex = useMemo(() => {
    const map = new Map<string, { dateIso: string; records: ArchiveRecord[]; demandCount: number }>();
    const perDateSeenDemands = new Map<string, Set<string>>();
    const sources: ArchiveRecord[][] = [
      ...(ephemeralPeekBackup ? [ephemeralPeekBackup.records] : []),
      ...backups.map((b) => b.records),
      ...(archive.length > 0 ? [archive] : []),
    ];
    for (const recList of sources) {
      const byDateDemand = new Map<string, Map<string, ArchiveRecord[]>>();
      for (const rec of recList) {
        const dIso = normalizeDateIso(rec.dateTime);
        const did = (rec.demandId || '').trim().toUpperCase();
        if (!dIso || !did) continue;
        let dMap = byDateDemand.get(dIso);
        if (!dMap) {
          dMap = new Map();
          byDateDemand.set(dIso, dMap);
        }
        const arr = dMap.get(did) || [];
        arr.push(rec);
        dMap.set(did, arr);
      }
      for (const [dIso, dMap] of byDateDemand.entries()) {
        let seen = perDateSeenDemands.get(dIso);
        if (!seen) {
          seen = new Set<string>();
          perDateSeenDemands.set(dIso, seen);
        }
        const bucket = map.get(dIso) || { dateIso: dIso, records: [], demandCount: 0 };
        for (const [did, recs] of dMap.entries()) {
          if (seen.has(did)) continue;
          seen.add(did);
          bucket.records.push(...recs);
          bucket.demandCount += 1;
        }
        map.set(dIso, bucket);
      }
    }
    return map;
  }, [ephemeralPeekBackup, backups, archive]);

  const availableBackupDates = useMemo(
    () =>
      Array.from(dateSnapshotIndex.values()).sort((a, b) =>
        b.dateIso.localeCompare(a.dateIso)
      ),
    [dateSnapshotIndex]
  );

  const pickedCalendarDate = useMemo(
    () =>
      effectiveInspectId && effectiveInspectId.startsWith(DATE_PEEK_PREFIX)
        ? effectiveInspectId.slice(DATE_PEEK_PREFIX.length)
        : '',
    [effectiveInspectId]
  );

  const activePeekBackup = useMemo<ArchiveBackupSnapshot | null>(() => {
    if (!effectiveInspectId) return null;
    if (ephemeralPeekBackup && effectiveInspectId === ephemeralPeekBackup.id) {
      return ephemeralPeekBackup;
    }
    if (effectiveInspectId.startsWith(DATE_PEEK_PREFIX)) {
      const targetIso = effectiveInspectId.slice(DATE_PEEK_PREFIX.length);
      const hit = dateSnapshotIndex.get(targetIso);
      const records = hit ? hit.records : [];
      return {
        id: effectiveInspectId,
        name: `Date Peek · ${formatDisplayDate(targetIso)}`,
        createdAt: `${targetIso}T00:00:00`,
        recordCount: records.length,
        demandCount: hit ? hit.demandCount : 0,
        records,
      };
    }
    return backups.find((b) => b.id === effectiveInspectId) || null;
  }, [effectiveInspectId, ephemeralPeekBackup, dateSnapshotIndex, backups]);

  const isPeekMode = Boolean(activePeekBackup);
  const effectiveArchive = activePeekBackup ? activePeekBackup.records : archive;
  const liveDemandCount = useMemo(
    () => new Set(archive.map((r) => r.demandId.trim().toUpperCase()).filter(Boolean)).size,
    [archive]
  );

  const [peekMatrixDemandId, setPeekMatrixDemandId] = useState<string | null>(null);
  const [search, setSearch] = useState('');
  const deferredSearch = useDeferredValue(search);
  const [viewMode, setViewMode] = useState<'demands' | 'lines' | 'calendar'>('demands');
  const [selectedBatchFilter, setSelectedBatchFilter] = useState<string>('ALL');
  const [selectedDateFilter, setSelectedDateFilter] = useState<string>('ALL');
  const [selectedDemandIds, setSelectedDemandIds] = useState<Set<string>>(() => new Set());
  const [bulkObdNo, setBulkObdNo] = useState('');
  const [showBulkPairModal, setShowBulkPairModal] = useState(false);
  const [bulkPairText, setBulkPairText] = useState('');
  const [reassignDemandId, setReassignDemandId] = useState<string | null>(null);
  const [reassignVehDraft, setReassignVehDraft] = useState('');
  const [batchPdfBusy, setBatchPdfBusy] = useState(false);
  const [linesPage, setLinesPage] = useState(1);
  const [showAllArchiveLines, setShowAllArchiveLines] = useState(false);
  const [calendarMonth, setCalendarMonth] = useState<Date>(() => {
    const now = new Date();
    return new Date(now.getFullYear(), now.getMonth(), 1);
  });
  const [selectedCalendarDay, setSelectedCalendarDay] = useState<string | null>(null);

  useEffect(() => {
    setSelectedDemandIds(new Set());
    setSelectedDateFilter('ALL');
    setSelectedBatchFilter('ALL');
    setPeekMatrixDemandId(null);
    setLinesPage(1);
  }, [effectiveInspectId]);

  const peekMatrix = useMemo(() => {
    if (!isPeekMode || !peekMatrixDemandId) return null;
    return buildDemandMatrixFromArchiveIds(effectiveArchive, [peekMatrixDemandId]);
  }, [isPeekMode, peekMatrixDemandId, effectiveArchive]);

  const peekMatrixTotals = useMemo(() => {
    const rowTotals: Record<string, number> = {};
    const columnTotals: Record<string, number> = {};
    let grandTotal = 0;
    if (!peekMatrix) return { rowTotals, columnTotals, grandTotal };
    for (const row of peekMatrix.rows) {
      let rSum = 0;
      for (const p of peekMatrix.products) {
        const q = Number(row.quantities[p.key]) || 0;
        rSum += q;
        columnTotals[p.key] = (columnTotals[p.key] || 0) + q;
      }
      rowTotals[row.orderKey] = rSum;
      grandTotal += rSum;
    }
    return { rowTotals, columnTotals, grandTotal };
  }, [peekMatrix]);

  const bulkPairPreview = useMemo(
    () => (showBulkPairModal && !isPeekMode ? parseBulkObdPairLines(bulkPairText, archive) : []),
    [showBulkPairModal, isPeekMode, bulkPairText, archive]
  );

  const handleDownloadSelectedBatchPdf = async (kind: 'a4' | 'thermal') => {
    if (batchPdfBusy) return;
    const targetIds =
      selectedDemandIds.size > 0
        ? Array.from(selectedDemandIds)
        : filteredSummaries.map((d) => d.demandId);
    if (targetIds.length === 0) {
      onToast?.('warning', 'No Demands Available', 'Export karne ke liye kam se kam 1 demand filter ya select karein.');
      return;
    }
    setBatchPdfBusy(true);
    try {
      const matrices: DemandMatrixData[] = [];
      for (const did of targetIds) {
        const raw = buildDemandMatrixFromArchiveIds(effectiveArchive, [did]);
        if (!raw) continue;
        matrices.push(enrichMatrixOrderMetadata(raw, cleanedData, effectiveArchive));
      }
      if (matrices.length === 0) {
        onToast?.('warning', 'Nothing to Export', 'Selected demands ka matrix data nahi mila.');
        return;
      }
      if (kind === 'a4') {
        await exportBatchDemandsPdf({
          matrices,
          archive: effectiveArchive,
          demandMeta,
          defaultBagWeightKg,
          branding,
        });
        onToast?.('success', 'Batch A4 PDF Downloaded', `${matrices.length} truck demand sheet(s) PDF ready.`);
      } else {
        await exportBatchThermalSlipsPdf({
          matrices,
          archive: effectiveArchive,
          demandMeta,
          defaultBagWeightKg,
          branding,
          shortNameAliases,
        });
        onToast?.('success', 'Batch 80mm Gate Slips Ready', `${matrices.length} truck(s) ke 80mm thermal gate slips download ho gaye.`);
      }
    } catch (err) {
      onToast?.(
        'error',
        'Batch PDF Export Failed',
        err instanceof Error ? err.message : 'PDF generate karte waqt error aaya.'
      );
    } finally {
      setBatchPdfBusy(false);
    }
  };

  const batchBreakdown = useMemo(
    () =>
      isPeekMode
        ? {
            items: [],
            totalDemandsCount: 0,
            totalArchivedBags: 0,
            totalArchivedMt: 0,
            totalPunchedBags: 0,
            totalUnpunchedBags: 0,
          }
        : buildArchiveBatchBreakdown(effectiveArchive, pendingBatches, defaultBagWeightKg),
    [isPeekMode, effectiveArchive, pendingBatches, defaultBagWeightKg]
  );

  useEffect(() => {
    if (
      selectedBatchFilter !== 'ALL' &&
      !batchBreakdown.items.some((b) => b.batchId === selectedBatchFilter)
    ) {
      setSelectedBatchFilter('ALL');
    }
  }, [batchBreakdown.items, selectedBatchFilter]);

  useEffect(() => {
    setLinesPage(1);
  }, [deferredSearch, viewMode, selectedBatchFilter, selectedDateFilter]);

  const demandSummaries = useMemo(() => getDistinctDemandSummaries(effectiveArchive), [effectiveArchive]);

  const dateBreakdownChips = useMemo(() => {
    const todayIso = localDateIso();
    const map = new Map<string, { dateIso: string; demandsCount: number; bags: number }>();
    for (const d of demandSummaries) {
      const iso = normalizeDateIso(d.dateTime) || 'UNDATED';
      const entry = map.get(iso) || { dateIso: iso, demandsCount: 0, bags: 0 };
      entry.demandsCount += 1;
      entry.bags += Number(d.totalQty) || 0;
      map.set(iso, entry);
    }
    return Array.from(map.values())
      .sort((a, b) => {
        if (a.dateIso === todayIso) return -1;
        if (b.dateIso === todayIso) return 1;
        return b.dateIso.localeCompare(a.dateIso);
      })
      .map((item) => ({
        ...item,
        label:
          item.dateIso === todayIso
            ? `Today (${formatDisplayDate(item.dateIso)})`
            : item.dateIso === 'UNDATED'
            ? 'Undated'
            : item.dateIso > todayIso
            ? `Kal / Next (${formatDisplayDate(item.dateIso)})`
            : formatDisplayDate(item.dateIso),
        isToday: item.dateIso === todayIso,
        isFuture: item.dateIso !== 'UNDATED' && item.dateIso > todayIso,
      }));
  }, [demandSummaries]);

  useEffect(() => {
    if (
      selectedDateFilter !== 'ALL' &&
      !dateBreakdownChips.some((c) => c.dateIso === selectedDateFilter)
    ) {
      setSelectedDateFilter('ALL');
    }
  }, [dateBreakdownChips, selectedDateFilter]);

  useEffect(() => {
    const validSet = new Set(demandSummaries.map((d) => d.demandId));
    setSelectedDemandIds((prev) => {
      if (prev.size === 0) return prev;
      const next = new Set(Array.from(prev).filter((id) => validSet.has(id)));
      return next.size === prev.size ? prev : next;
    });
  }, [demandSummaries]);

  const filteredSummaries = useMemo(() => {
    const q = deferredSearch.trim().toLowerCase();
    return [...demandSummaries]
      .reverse()
      .filter((d) => {
        if (selectedBatchFilter !== 'ALL') {
          const itemBatch = (d.pendingBatchId || '').trim() || UNBATCHED_ARCHIVE_KEY;
          if (itemBatch !== selectedBatchFilter) return false;
        }
        if (selectedDateFilter !== 'ALL') {
          const itemDate = normalizeDateIso(d.dateTime) || 'UNDATED';
          if (itemDate !== selectedDateFilter) return false;
        }
        if (!q) return true;
        return (
          d.demandId.toLowerCase().includes(q) ||
          d.vehicleNo.toLowerCase().includes(q) ||
          d.colorCode.toLowerCase().includes(q) ||
          d.route.toLowerCase().includes(q) ||
          (d.posCode || '').toLowerCase().includes(q) ||
          (d.planChannel || '').toLowerCase().includes(q) ||
          (d.pendingBatchLabel || '').toLowerCase().includes(q) ||
          d.status.toLowerCase().includes(q) ||
          d.sapObdNo.toLowerCase().includes(q)
        );
      });
  }, [demandSummaries, deferredSearch, selectedBatchFilter, selectedDateFilter]);

  const filteredLines = useMemo(() => {
    const q = deferredSearch.trim().toLowerCase();
    return effectiveArchive.filter((r) => {
      if (selectedBatchFilter !== 'ALL') {
        const recBatch = (r.pendingBatchId || '').trim() || UNBATCHED_ARCHIVE_KEY;
        if (recBatch !== selectedBatchFilter) return false;
      }
      if (selectedDateFilter !== 'ALL') {
        const recDate = normalizeDateIso(r.dateTime) || 'UNDATED';
        if (recDate !== selectedDateFilter) return false;
      }
      if (!q) return true;
      return (
        r.demandId.toLowerCase().includes(q) ||
        r.vehicleNo.toLowerCase().includes(q) ||
        r.colorCode.toLowerCase().includes(q) ||
        r.drCode.toLowerCase().includes(q) ||
        r.agNo.toLowerCase().includes(q) ||
        r.salesOrder.toLowerCase().includes(q) ||
        r.partyName.toLowerCase().includes(q) ||
        r.materialCode.toLowerCase().includes(q) ||
        (r.plantCode || '').toLowerCase().includes(q) ||
        (r.posCode || '').toLowerCase().includes(q) ||
        (r.channel || '').toLowerCase().includes(q) ||
        (r.pendingBatchLabel || '').toLowerCase().includes(q) ||
        r.status.toLowerCase().includes(q) ||
        r.sapObdNo.toLowerCase().includes(q)
      );
    });
  }, [effectiveArchive, deferredSearch, selectedBatchFilter, selectedDateFilter]);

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

  const sameVehicleMultiDemandGroups = useMemo(() => {
    const byVehDate = new Map<
      string,
      {
        key: string;
        vehicleNo: string;
        dateIso: string;
        demands: typeof filteredSummaries;
      }
    >();
    // filteredSummaries is reverse-chronological; iterate chronologically for predictable master order
    for (const d of [...filteredSummaries].reverse()) {
      const rawVeh = (d.vehicleNo || '').trim().toUpperCase();
      if (
        !rawVeh ||
        isHoldPlaceholderVehicle(rawVeh) ||
        rawVeh.startsWith('OBD-') ||
        rawVeh.startsWith('SAP-') ||
        rawVeh === 'UNASSIGNED'
      ) {
        continue;
      }
      const vehKey = rawVeh.replace(/[^A-Z0-9]/g, '');
      if (!vehKey) continue;
      const dateIso = normalizeDateIso(d.dateTime) || 'NODATE';
      const bucketKey = `${vehKey}::${dateIso}`;
      let grp = byVehDate.get(bucketKey);
      if (!grp) {
        grp = {
          key: bucketKey,
          vehicleNo: rawVeh,
          dateIso,
          demands: [],
        };
        byVehDate.set(bucketKey, grp);
      }
      grp.demands.push(d);
    }

    return Array.from(byVehDate.values())
      .filter((g) => g.demands.length >= 2)
      .map((g) => {
        const totalBags = g.demands.reduce((s, d) => s + (Number(d.totalQty) || 0), 0);
        const obdList = Array.from(
          new Set(
            g.demands
              .flatMap((d) =>
                String(d.sapObdNo || '')
                  .split(/[,;\s]+/)
                  .map((s) => s.trim().toUpperCase())
                  .filter(Boolean)
              )
          )
        );
        return {
          ...g,
          demandIds: g.demands.map((d) => d.demandId),
          totalBags: Math.round(totalBags * 100) / 100,
          obdList,
        };
      });
  }, [filteredSummaries]);

  const selectedDistinctVehCount = useMemo(() => {
    if (selectedDemandIds.size < 2) return 0;
    const set = new Set<string>();
    for (const d of demandSummaries) {
      if (!selectedDemandIds.has(d.demandId)) continue;
      const clean = (d.vehicleNo || '').trim().toUpperCase().replace(/[^A-Z0-9]/g, '');
      if (clean) set.add(clean);
    }
    return set.size;
  }, [selectedDemandIds, demandSummaries]);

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

  const selectedStatusSummary = useMemo(() => {
    if (selectedDemandIds.size === 0) return null;
    const bagKg = defaultBagWeightKg > 0 ? defaultBagWeightKg : 50;
    let bags = 0;
    let totalKg = 0;
    for (const r of effectiveArchive) {
      if (selectedDemandIds.has(r.demandId)) {
        const q = Number(r.qty) || 0;
        bags += q;
        totalKg += q * parseUnitWeightKg(r.productDescription, bagKg).kg;
      }
    }
    return {
      count: selectedDemandIds.size,
      bags,
      mt: totalKg / 1000,
    };
  }, [selectedDemandIds, effectiveArchive, defaultBagWeightKg]);

  const calendarGroupedByDay = useMemo(() => {
    const map = new Map<
      string,
      {
        demands: typeof filteredSummaries;
        totalQty: number;
      }
    >();
    for (const d of filteredSummaries) {
      const ymd = toLocalYmd(d.dateTime);
      if (!ymd) continue;
      const bucket = map.get(ymd) || { demands: [], totalQty: 0 };
      bucket.demands.push(d);
      bucket.totalQty += Number(d.totalQty) || 0;
      map.set(ymd, bucket);
    }
    return map;
  }, [filteredSummaries]);

  const calendarCells = useMemo(() => {
    const year = calendarMonth.getFullYear();
    const month = calendarMonth.getMonth();
    const firstDay = new Date(year, month, 1);
    const daysInMonth = new Date(year, month + 1, 0).getDate();
    // Monday = 0 ... Sunday = 6
    const startOffset = (firstDay.getDay() + 6) % 7;
    const totalCells = Math.ceil((startOffset + daysInMonth) / 7) * 7;
    const pad = (n: number) => String(n).padStart(2, '0');
    const cells: Array<{
      ymd: string;
      dayNum: number;
      inMonth: boolean;
    }> = [];
    for (let i = 0; i < totalCells; i++) {
      const cellDate = new Date(year, month, 1 - startOffset + i);
      const ymd = `${cellDate.getFullYear()}-${pad(cellDate.getMonth() + 1)}-${pad(
        cellDate.getDate()
      )}`;
      cells.push({
        ymd,
        dayNum: cellDate.getDate(),
        inMonth: cellDate.getMonth() === month,
      });
    }
    return cells;
  }, [calendarMonth]);

  const handleApplyBulkObd = (e: React.FormEvent) => {
    e.preventDefault();
    if (!onBulkMarkObd || selectedDemandIds.size === 0) return;
    onBulkMarkObd(Array.from(selectedDemandIds), bulkObdNo.trim());
    setSelectedDemandIds(new Set());
    setBulkObdNo('');
  };

  const readOnlyFilePicker = onInspectBackupFileReadOnly ? (
    <input
      ref={readOnlyFileInputRef}
      type="file"
      accept={getSpreadsheetFileAccept(true)}
      className="hidden"
      onChange={(ev) => {
        const file = ev.target.files?.[0];
        ev.target.value = '';
        if (file) onInspectBackupFileReadOnly(file);
      }}
    />
  ) : null;

  const renderAnyDateAndFilePeekControls = () => (
    <div className="flex flex-wrap items-center gap-1.5">
      <label className="inline-flex items-center gap-1 px-2 py-0.5 rounded border border-indigo-200 bg-indigo-50/60 text-indigo-950 text-[11px] font-semibold">
        <Calendar className="w-3 h-3 text-indigo-700 shrink-0" />
        <span>Any Date:</span>
        <input
          type="date"
          aria-label="Pick any date to inspect backup read-only"
          value={pickedCalendarDate}
          onChange={(e) => {
            const val = e.target.value;
            if (val) setInspectId(`${DATE_PEEK_PREFIX}${val}`);
          }}
          className="bg-white border border-indigo-200 rounded px-1.5 py-0.5 text-[11px] font-mono-num text-slate-900 focus:outline-none focus:ring-1 focus:ring-indigo-600"
        />
      </label>
      {availableBackupDates.slice(0, 4).map((dt) => (
        <button
          key={dt.dateIso}
          type="button"
          onClick={() => setInspectId(`${DATE_PEEK_PREFIX}${dt.dateIso}`)}
          title={`${formatDisplayDate(dt.dateIso)} ka backup data read-only dekhein (${dt.demandCount} demands)`}
          className={`gd-chip-btn px-2 py-0.5 rounded border font-mono-num text-[11px] font-semibold whitespace-nowrap transition-colors ${
            pickedCalendarDate === dt.dateIso
              ? 'border-indigo-700 bg-indigo-700 text-white'
              : 'border-indigo-200 bg-indigo-50/80 hover:bg-indigo-100 text-indigo-950'
          }`}
        >
          {formatDisplayDate(dt.dateIso)} ({dt.demandCount}T)
        </button>
      ))}
      {onInspectBackupFileReadOnly && (
        <button
          type="button"
          onClick={() => readOnlyFileInputRef.current?.click()}
          title="Apne PC/Phone se kisi bhi date ki backup .xlsx ya .json file bina live planning change kiye Read-Only load karein"
          className="gd-chip-btn inline-flex items-center gap-1 px-2.5 py-0.5 rounded border border-emerald-300 bg-emerald-50 hover:bg-emerald-100 text-emerald-950 font-semibold text-[11px] whitespace-nowrap transition-colors"
        >
          <Upload className="w-3 h-3 text-emerald-700" />
          Load File (.xlsx/.json)
        </button>
      )}
    </div>
  );

  if (!isPeekMode && archive.length === 0) {
    return (
      <div className="space-y-4">
        {readOnlyFilePicker}
        <div className="no-print bg-white border border-slate-200 rounded-lg px-4 py-3 flex flex-wrap items-center justify-between gap-2.5 text-xs">
          <div className="flex flex-wrap items-center gap-2">
            <span className="font-semibold text-slate-800 inline-flex items-center gap-1.5">
              <Eye className="w-3.5 h-3.5 text-indigo-700" />
              Any-Date / Backup Peek (Read-Only):
            </span>
            {renderAnyDateAndFilePeekControls()}
            {backups.slice(0, 3).map((bkp) => (
              <button
                key={bkp.id}
                type="button"
                onClick={() => setInspectId(bkp.id)}
                title="Aaj ka live planning bina touch kiye aur bina double backup banaye sirf dekhne ke liye kholein"
                className="gd-chip-btn px-2.5 py-0.5 rounded border border-slate-300 bg-slate-50 hover:bg-slate-100 text-slate-900 font-mono-num font-semibold text-[11px] whitespace-nowrap transition-colors"
              >
                {bkp.name} ({bkp.demandCount}T)
              </button>
            ))}
          </div>
          <button
            type="button"
            onClick={onOpenBackupModal}
            className="inline-flex items-center gap-1.5 px-2.5 py-1 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md whitespace-nowrap"
          >
            <DatabaseBackup className="w-3.5 h-3.5" />
            All Backups ({backups.length})
          </button>
        </div>
        <div className="bg-white border border-slate-200 rounded-lg p-12 text-center">
          <h2 className="text-lg font-semibold text-slate-900">Demand Archive Is Empty</h2>
          <p className="text-sm text-slate-500 mt-1.5 max-w-md mx-auto">
            Generated vehicle demands are automatically recorded here, ya upar <strong>Any Date</strong> / <strong>Load File</strong> se kisi bhi purani date ka backup Read-Only dekhein.
          </p>
          <button
            type="button"
            onClick={onGoToQuickInput}
            className="mt-5 px-4 py-2 text-sm font-medium text-white bg-blue-700 hover:bg-blue-800 rounded-md transition-colors"
          >
            Generate First Demand
          </button>
        </div>
      </div>
    );
  }

  return (
    <div className="space-y-4">
      {readOnlyFilePicker}
      {/* Zero-Touch Read-Only Backup Switcher / Active Peek Banner */}
      {isPeekMode && activePeekBackup ? (
        <div className="no-print bg-amber-50 border border-amber-300 rounded-lg px-4 py-3 space-y-2.5">
          <div className="flex flex-wrap items-center justify-between gap-3">
            <div className="min-w-0">
              <div className="flex flex-wrap items-center gap-2">
                <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-amber-200 text-amber-950 font-mono-num text-[10px] font-bold uppercase tracking-wide">
                  <Eye className="w-3 h-3" />
                  Read-Only Backup Peek
                </span>
                <span className="font-mono-num text-sm font-bold text-slate-900">
                  {activePeekBackup.name}
                </span>
                <span className="text-xs font-mono-num text-slate-600">
                  {activePeekBackup.id.startsWith(DATE_PEEK_PREFIX)
                    ? `${demandSummaries.length} demands · ${effectiveArchive.length} lines`
                    : `${formatDisplayDateTime(activePeekBackup.createdAt)} · ${demandSummaries.length} demands · ${effectiveArchive.length} lines`}
                </span>
              </div>
              <p className="text-xs text-amber-950/90 mt-1">
                Aaj ka live planning (<strong>{liveDemandCount} active demands</strong>) bilkul safe aur untouched hai — koi merge ya double backup nahi banega.
              </p>
            </div>
            <div className="flex flex-wrap items-center gap-2 shrink-0">
              {backups.length > 0 && (
                <select
                  aria-label="Switch backup snapshot"
                  value={backups.some((b) => b.id === activePeekBackup.id) ? activePeekBackup.id : ''}
                  onChange={(e) => {
                    if (e.target.value) setInspectId(e.target.value);
                  }}
                  className="px-2.5 py-1.5 text-xs font-mono-num bg-white border border-amber-400 rounded-md text-slate-800 focus:outline-none focus:ring-2 focus:ring-amber-600"
                >
                  <option value="">Switch Saved Snapshot...</option>
                  {ephemeralPeekBackup && (
                    <option value={ephemeralPeekBackup.id}>
                      {ephemeralPeekBackup.name} ({ephemeralPeekBackup.demandCount}T)
                    </option>
                  )}
                  {backups.map((b) => (
                    <option key={b.id} value={b.id}>
                      {b.name} ({b.demandCount}T)
                    </option>
                  ))}
                </select>
              )}
              {onLoadDateForEditing && effectiveArchive.length > 0 && (() => {
                const resolvedDate =
                  pickedCalendarDate ||
                  normalizeDateIso(effectiveArchive[0]?.dateTime) ||
                  localDateIso();
                return (
                  <button
                    type="button"
                    onClick={() => {
                      setInspectId(null);
                      onClearEphemeralPeek?.();
                      onLoadDateForEditing(resolvedDate, effectiveArchive, activePeekBackup.name);
                    }}
                    title="Aaj ka planning auto-save rakh kar is purani date ko edit aur naye truck plan karne ke liye kholein (baad mein Wapas Today daba sakte hain)"
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-indigo-700 hover:bg-indigo-800 rounded-md transition-colors whitespace-nowrap"
                  >
                    Edit &amp; Plan This Date (Today Safe)
                  </button>
                );
              })()}
              <button
                type="button"
                onClick={() => {
                  setInspectId(null);
                  onClearEphemeralPeek?.();
                }}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-slate-900 hover:bg-slate-800 rounded-md transition-colors whitespace-nowrap"
              >
                <RotateCcw className="w-3.5 h-3.5" />
                Wapas Aaj Ke Live Archive Par ({liveDemandCount})
              </button>
              <button
                type="button"
                onClick={() => {
                  setInspectId(null);
                  onClearEphemeralPeek?.();
                  if (onReturnToLivePlanning) onReturnToLivePlanning();
                  else onGoToQuickInput();
                }}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-blue-900 bg-white border border-blue-300 hover:bg-blue-50 rounded-md transition-colors whitespace-nowrap"
              >
                Wapas Quick Input Par
              </button>
            </div>
          </div>
          <div className="pt-2 border-t border-amber-200/80 flex flex-wrap items-center justify-between gap-2">
            {renderAnyDateAndFilePeekControls()}
            {activePeekBackup.id.startsWith(DATE_PEEK_PREFIX) && effectiveArchive.length === 0 && (
              <span className="text-[11px] font-medium text-amber-950">
                Is date ka in-app backup nahi mila — &ldquo;Load File (.xlsx/.json)&rdquo; se us din ka backup Read-Only kholein.
              </span>
            )}
          </div>
        </div>
      ) : (
        <div className="no-print bg-white border border-slate-200 rounded-lg px-3.5 py-2 flex flex-wrap items-center justify-between gap-2 text-xs">
          <div className="flex flex-wrap items-center gap-1.5">
            <span className="inline-flex items-center gap-1 font-semibold text-slate-700 mr-1">
              <Eye className="w-3.5 h-3.5 text-indigo-700" />
              Backup Peek (Zero-Touch Read-Only):
            </span>
            <span className="px-2 py-0.5 rounded bg-slate-900 text-white font-mono-num text-[11px] font-semibold">
              Live Today ({liveDemandCount}T)
            </span>
            {renderAnyDateAndFilePeekControls()}
            {ephemeralPeekBackup && (
              <button
                type="button"
                onClick={() => setInspectId(ephemeralPeekBackup.id)}
                className="gd-chip-btn px-2.5 py-0.5 rounded border border-emerald-300 bg-emerald-50 hover:bg-emerald-100 text-emerald-950 font-mono-num text-[11px] font-semibold whitespace-nowrap transition-colors"
              >
                {ephemeralPeekBackup.name} ({ephemeralPeekBackup.demandCount}T)
              </button>
            )}
            {backups.slice(0, 3).map((bkp) => (
              <button
                key={bkp.id}
                type="button"
                onClick={() => setInspectId(bkp.id)}
                title="Aaj ka planning bina touch kiye aur bina double backup banaye is backup ka data read-only dekhein"
                className="gd-chip-btn px-2.5 py-0.5 rounded border border-slate-300 bg-slate-50 hover:bg-slate-100 text-slate-800 font-mono-num text-[11px] font-semibold whitespace-nowrap transition-colors"
              >
                {bkp.name} ({bkp.demandCount}T)
              </button>
            ))}
            {backups.length > 3 && (
              <select
                aria-label="Inspect older backup snapshot"
                value=""
                onChange={(e) => {
                  if (e.target.value) setInspectId(e.target.value);
                }}
                className="px-2 py-0.5 text-[11px] font-mono-num bg-slate-50 border border-slate-300 rounded text-slate-700"
              >
                <option value="">+{backups.length - 3} more snapshots...</option>
                {backups.slice(3).map((b) => (
                  <option key={b.id} value={b.id}>
                    {b.name} ({b.demandCount}T)
                  </option>
                ))}
              </select>
            )}
          </div>
        </div>
      )}

      <div className="no-print bg-white border border-slate-200 rounded-lg px-4 py-3 flex flex-wrap items-center justify-between gap-3">
        <div>
          <h1 className="text-base font-semibold text-slate-900">
            {isPeekMode ? `Backup Preview · ${activePeekBackup?.name}` : 'Demand Archive'}
          </h1>
          <p className="text-xs text-slate-500 mt-0.5">
            {demandSummaries.length} {isPeekMode ? 'backup' : 'saved'} demands · {effectiveArchive.length} material lines
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <div className="flex items-center gap-1 p-1 bg-slate-100 rounded-md">
            <button
              type="button"
              onClick={() => setViewMode('demands')}
              className={`gd-subtab-btn px-2.5 py-1 text-xs font-medium rounded transition-colors whitespace-nowrap ${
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
              className={`gd-subtab-btn px-2.5 py-1 text-xs font-medium rounded transition-colors whitespace-nowrap ${
                viewMode === 'lines'
                  ? 'bg-white text-slate-900 shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              All Lines ({effectiveArchive.length})
            </button>
            <button
              type="button"
              onClick={() => setViewMode('calendar')}
              className={`gd-subtab-btn inline-flex items-center gap-1 px-2.5 py-1 text-xs font-medium rounded transition-colors whitespace-nowrap ${
                viewMode === 'calendar'
                  ? 'bg-white text-slate-900 shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              <Calendar className="w-3.5 h-3.5" />
              Calendar View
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
                const hdr = ['Colour Code', 'Demand ID', 'Upload Batch', 'Date Time', 'Vehicle No', 'Route', 'Channel / POS', 'Total Qty', 'Status', 'SAP OBD'].join('\t');
                const body = filteredSummaries
                  .map((d) =>
                    [d.colorCode, d.demandId, d.pendingBatchLabel || (d.pendingBatchSeq ? `Upload #${d.pendingBatchSeq}` : 'Earlier/Manual'), formatDisplayDateTime(d.dateTime), d.vehicleNo, d.route || 'ALL', formatDispatchChannelLabel(d.planChannel, d.posCode), d.totalQty, d.status, d.sapObdNo].join('\t')
                  )
                  .join('\n');
                return `${hdr}\n${body}`;
              }
              const hdr = ['Colour', 'Demand ID', 'Upload Batch', 'Date Time', 'Vehicle', 'Route', 'AG', 'DR Code', 'Sales Order', 'Plant', 'Party Name', 'Material', 'Description', 'Qty', 'Channel / POS', 'Status', 'SAP OBD'].join('\t');
              const body = filteredLines
                .map((r) =>
                  [r.colorCode, r.demandId, r.pendingBatchLabel || (r.pendingBatchSeq ? `Upload #${r.pendingBatchSeq}` : 'Earlier/Manual'), formatDisplayDateTime(r.dateTime), r.vehicleNo, r.route, r.agNo, r.drCode, r.salesOrder, r.plantCode || '', r.partyName, r.materialCode, r.productDescription, r.qty, formatDispatchChannelLabel(r.channel, r.posCode), r.status, r.sapObdNo].join('\t')
                )
                .join('\n');
              return `${hdr}\n${body}`;
            }}
            label="Copy Table"
            copiedLabel="Copied"
            toastLabel="Archive Table (TSV)"
          />

          {!isPeekMode && onBulkApplyObdPairs && (
            <button
              type="button"
              onClick={() => setShowBulkPairModal(true)}
              title="Paste Demand ID / Vehicle No + alag-alag OBD Number in 1 click"
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-indigo-900 bg-indigo-50 border border-indigo-300 hover:bg-indigo-100 rounded-md transition-colors whitespace-nowrap"
            >
              <ClipboardCheck className="w-3.5 h-3.5" />
              Paste Alag-Alag OBDs
            </button>
          )}
          {!isPeekMode && onOpenBulkObdModal && (
            <button
              type="button"
              onClick={onOpenBulkObdModal}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-emerald-800 bg-emerald-50 border border-emerald-300 hover:bg-emerald-100 rounded-md transition-colors whitespace-nowrap"
            >
              <ClipboardCheck className="w-3.5 h-3.5" />
              Paste Bulk OBDs
            </button>
          )}
          {!isPeekMode && onOpenSapBillingReconciler && (
            <button
              type="button"
              onClick={onOpenSapBillingReconciler}
              title="Reconcile SAP VL06O [Alt+V]"
              className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold border rounded-md transition-colors whitespace-nowrap ${
                hasLastSapReco
                  ? 'text-emerald-950 bg-emerald-50 border-emerald-300 hover:bg-emerald-100'
                  : 'text-blue-800 bg-blue-50 border-blue-300 hover:bg-blue-100'
              }`}
            >
              <FileSpreadsheet className="w-3.5 h-3.5" />
              <span>
                {hasLastSapReco
                  ? lastSapRecoMismatches > 0
                    ? `VL06O Result (${lastSapRecoMismatches} Diff)`
                    : 'VL06O Result Ready'
                  : 'Reconcile SAP VL06O'}
              </span>
              <kbd className="hidden sm:inline-block px-1 text-[10px] font-mono-num opacity-75 bg-white border border-blue-200 rounded">
                Alt+V
              </kbd>
            </button>
          )}

          {!isPeekMode && onOpenBatchChallan && demandSummaries.length > 0 && (
            <button
              type="button"
              onClick={onOpenBatchChallan}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-blue-800 bg-blue-50 border border-blue-300 hover:bg-blue-100 rounded-md transition-colors whitespace-nowrap"
            >
              <Printer className="w-3.5 h-3.5" />
              Batch A5 Challans
            </button>
          )}

          {filteredSummaries.length > 0 && (
            <>
              <button
                type="button"
                disabled={batchPdfBusy}
                onClick={() => void handleDownloadSelectedBatchPdf('thermal')}
                title="Download Batch 80mm Gate Slips PDF (selected demands ya all filtered demands)"
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-slate-900 bg-amber-50 border border-amber-300 hover:bg-amber-100 rounded-md transition-colors whitespace-nowrap disabled:opacity-50"
              >
                <Printer className="w-3.5 h-3.5 text-amber-700" />
                {batchPdfBusy
                  ? 'Building Slips...'
                  : selectedDemandIds.size > 0
                  ? `Batch 80mm Slips (${selectedDemandIds.size})`
                  : `Batch 80mm Slips (${filteredSummaries.length})`}
              </button>
              <button
                type="button"
                disabled={batchPdfBusy}
                onClick={() => void handleDownloadSelectedBatchPdf('a4')}
                title="Download Combined Batch A4 PDF (selected demands ya all filtered demands)"
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-rose-900 bg-rose-50 border border-rose-300 hover:bg-rose-100 rounded-md transition-colors whitespace-nowrap disabled:opacity-50"
              >
                <FileText className="w-3.5 h-3.5" />
                {selectedDemandIds.size > 0
                  ? `Batch A4 PDF (${selectedDemandIds.size})`
                  : `Batch A4 PDF (${filteredSummaries.length})`}
              </button>
            </>
          )}

          <button
            type="button"
            onClick={onOpenBackupModal}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md transition-colors whitespace-nowrap"
          >
            <DatabaseBackup className="w-3.5 h-3.5" />
            Backups
          </button>

          {!isPeekMode && latestUndoSnapshot && onUndoSnapshot && (
            <button
              type="button"
              onClick={() => onUndoSnapshot(latestUndoSnapshot.id)}
              title={`1-Click Undo: ${latestUndoSnapshot.label} (${latestUndoSnapshot.detail})`}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-amber-950 bg-amber-100 border border-amber-400 hover:bg-amber-200 rounded-md transition-colors whitespace-nowrap"
            >
              <Undo2 className="w-3.5 h-3.5 text-amber-800" />
              Undo: {latestUndoSnapshot.label}
            </button>
          )}
        </div>
      </div>

      {/* Multi-Date Archive Switcher (Today vs Kal/Next-Day vs Past Dates — zero overwrite!) */}
      {dateBreakdownChips.length > 0 && (
        <div className="no-print bg-white border border-slate-200 rounded-lg px-3.5 py-2.5 flex flex-wrap items-center gap-2 text-xs">
          <span className="font-semibold text-slate-700 inline-flex items-center gap-1 shrink-0">
            <Calendar className="w-3.5 h-3.5 text-blue-700" />
            Archive Date Filter:
          </span>
          <button
            type="button"
            onClick={() => setSelectedDateFilter('ALL')}
            className={`gd-chip-btn px-2.5 py-1 rounded border text-[11px] font-semibold font-mono-num transition-colors whitespace-nowrap ${
              selectedDateFilter === 'ALL'
                ? 'bg-slate-900 text-white border-slate-900'
                : 'bg-slate-50 text-slate-700 border-slate-300 hover:bg-slate-100'
            }`}
          >
            All Dates ({demandSummaries.length})
          </button>
          {dateBreakdownChips.map((chip) => {
            const active = selectedDateFilter === chip.dateIso;
            return (
              <button
                key={chip.dateIso}
                type="button"
                onClick={() => setSelectedDateFilter(active ? 'ALL' : chip.dateIso)}
                className={`gd-chip-btn px-2.5 py-1 rounded border text-[11px] font-semibold font-mono-num transition-colors whitespace-nowrap ${
                  active
                    ? 'bg-blue-700 text-white border-blue-700'
                    : chip.isFuture
                    ? 'bg-emerald-50 text-emerald-900 border-emerald-300 hover:bg-emerald-100'
                    : chip.isToday
                    ? 'bg-blue-50 text-blue-900 border-blue-300 hover:bg-blue-100'
                    : 'bg-amber-50 text-amber-950 border-amber-300 hover:bg-amber-100'
                }`}
              >
                {chip.label} · {chip.demandsCount}T / {chip.bags.toLocaleString()}b
              </button>
            );
          })}
        </div>
      )}

      {/* Pending Upload Batch-Wise Archive Quantity + Combined Total Panel */}
      {batchBreakdown.items.length > 0 && (
        <div className="no-print bg-white border border-slate-200 rounded-lg p-3.5 space-y-3">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div>
              <h2 className="text-xs font-bold uppercase tracking-wide text-slate-800 flex items-center gap-1.5">
                <Layers className="w-3.5 h-3.5 text-blue-700" />
                Pending File Upload-Wise Archive Quantity &amp; Combined Total
              </h2>
              <p className="text-[11px] text-slate-500 mt-0.5">
                Har Pending Orders file (#1, #2, ...) se jo planning &amp; archive hua uski alag quantity aur dono ka Combined Total — kisi bhi batch par click karke filter karein.
              </p>
            </div>
            <button
              type="button"
              onClick={() => setSelectedBatchFilter('ALL')}
              className={`px-2.5 py-1 text-[11px] font-semibold rounded-md border transition-colors whitespace-nowrap ${
                selectedBatchFilter === 'ALL'
                  ? 'bg-slate-900 text-white border-slate-900'
                  : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
              }`}
            >
              All Uploads Combined ({batchBreakdown.totalArchivedBags.toLocaleString()} Bags)
            </button>
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 xl:grid-cols-4 gap-2.5">
            {batchBreakdown.items.map((item) => {
              const isSelected = selectedBatchFilter === item.batchId;
              const isUnbatched = item.batchId === UNBATCHED_ARCHIVE_KEY;
              return (
                <button
                  key={item.batchId}
                  type="button"
                  onClick={() =>
                    setSelectedBatchFilter((prev) =>
                      prev === item.batchId ? 'ALL' : item.batchId
                    )
                  }
                  className={`text-left p-2.5 rounded-lg border transition-all ${
                    isSelected
                      ? 'bg-blue-50 border-blue-600 ring-2 ring-blue-200'
                      : isUnbatched
                      ? 'bg-slate-50 border-slate-200 hover:border-slate-300'
                      : 'bg-white border-slate-200 hover:border-blue-400 hover:bg-slate-50/70'
                  }`}
                >
                  <div className="flex items-center justify-between gap-2">
                    <span
                      className={`px-1.5 py-0.5 rounded text-[10px] font-mono-num font-bold ${
                        isUnbatched
                          ? 'bg-slate-200 text-slate-800'
                          : 'bg-blue-100 text-blue-900'
                      }`}
                    >
                      {item.label}
                    </span>
                    <span className="text-[10px] font-medium text-slate-500">
                      {item.source === 'WATCH'
                        ? 'Watch Sync'
                        : item.source === 'MANUAL'
                        ? 'Manual Import'
                        : 'Earlier'}
                    </span>
                  </div>
                  <div
                    className="text-[11px] font-semibold text-slate-800 truncate mt-1"
                    title={item.fileName}
                  >
                    {item.fileName}
                  </div>
                  <div className="mt-1.5 flex items-baseline justify-between gap-2">
                    <span className="text-sm font-bold font-mono-num text-slate-900">
                      {item.archivedBags.toLocaleString()} Bags
                    </span>
                    <span className="text-[11px] font-mono-num font-semibold text-emerald-700">
                      {item.archivedMt.toFixed(2)} MT
                    </span>
                  </div>
                  <div className="mt-1 pt-1 border-t border-slate-200/80 flex flex-wrap items-center justify-between gap-1 text-[10px] text-slate-600 font-mono-num">
                    <span>{item.demandsCount} truck(s)</span>
                    {item.pendingFileBags > 0 && (
                      <span>File: {item.pendingFileBags.toLocaleString()}</span>
                    )}
                    <span className="text-emerald-700">
                      OBD: {item.punchedBags.toLocaleString()}
                    </span>
                  </div>
                </button>
              );
            })}
          </div>

          <div className="px-3 py-2 rounded-md bg-slate-900 text-white flex flex-wrap items-center justify-between gap-2 text-xs">
            <div className="flex flex-wrap items-center gap-1.5 min-w-0">
              <span className="font-bold text-amber-300 whitespace-nowrap">Combined Total:</span>
              {batchBreakdown.items.filter((i) => i.archivedBags > 0 || i.batchSeq > 0).length > 1 && (
                <span className="text-[11px] text-slate-300 font-mono-num truncate">
                  {batchBreakdown.items
                    .filter((i) => i.archivedBags > 0 || i.batchSeq > 0)
                    .map((i) => `${i.batchSeq > 0 ? `#${i.batchSeq}` : 'Earlier'} (${i.archivedBags.toLocaleString()})`)
                    .join(' + ')}{' '}
                  =
                </span>
              )}
              <span className="font-mono-num font-bold text-white">
                {batchBreakdown.totalArchivedBags.toLocaleString()} Bags
              </span>
              <span className="text-slate-400">·</span>
              <span className="font-mono-num font-semibold text-emerald-300">
                {batchBreakdown.totalArchivedMt.toFixed(2)} MT
              </span>
            </div>
            <div className="flex flex-wrap items-center gap-3 text-[11px] font-mono-num text-slate-300">
              <span>{batchBreakdown.totalDemandsCount} Demand(s)</span>
              <span className="text-emerald-300">
                Punched: {batchBreakdown.totalPunchedBags.toLocaleString()}
              </span>
              <span className="text-amber-300">
                Open: {batchBreakdown.totalUnpunchedBags.toLocaleString()}
              </span>
            </div>
          </div>
        </div>
      )}

      {viewMode === 'demands' &&
        !isPeekMode &&
        onMergeDemands &&
        sameVehicleMultiDemandGroups.length > 0 && (
          <div className="no-print bg-indigo-50/90 border border-indigo-200 rounded-lg px-3.5 py-2.5 space-y-2">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="text-xs text-indigo-950">
                <span className="font-bold inline-flex items-center gap-1.5">
                  <GitMerge className="w-3.5 h-3.5 text-indigo-700" />
                  Ek Hi Gaadi Ke Alag-Alag Demands Mile ({sameVehicleMultiDemandGroups.length} Gaadi)
                </span>
                <span className="text-[11px] text-indigo-800 ml-2">
                  Alag SAP OBD ke wajah se split demands ko 1 click me single demand me merge karein (Undo se wapas alag ho jayega).
                </span>
              </div>
              {latestUndoSnapshot && onUndoSnapshot && (
                <button
                  type="button"
                  onClick={() => onUndoSnapshot(latestUndoSnapshot.id)}
                  title={`Undo: ${latestUndoSnapshot.label} (${latestUndoSnapshot.detail})`}
                  className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold text-amber-950 bg-amber-100 hover:bg-amber-200 border border-amber-400 rounded-md whitespace-nowrap"
                >
                  <Undo2 className="w-3 h-3" />
                  Undo Last ({latestUndoSnapshot.label})
                </button>
              )}
            </div>
            <div className="flex flex-wrap gap-2">
              {sameVehicleMultiDemandGroups.map((grp) => (
                <div
                  key={grp.key}
                  className="bg-white border border-indigo-200 rounded-md px-2.5 py-1.5 flex flex-wrap items-center gap-2 text-xs shadow-2xs"
                >
                  <span className="font-mono-num font-bold text-slate-900">
                    {grp.vehicleNo}
                  </span>
                  <span className="text-[11px] font-mono-num text-indigo-800 font-semibold">
                    {grp.demands.length} Demands · {grp.totalBags} Bags
                  </span>
                  {grp.obdList.length > 0 && (
                    <span className="text-[10px] font-mono-num text-slate-500">
                      OBD: {grp.obdList.slice(0, 3).join(', ')}
                      {grp.obdList.length > 3 ? ` +${grp.obdList.length - 3}` : ''}
                    </span>
                  )}
                  <button
                    type="button"
                    onClick={() => {
                      onMergeDemands(grp.demandIds);
                      setSelectedDemandIds(new Set());
                    }}
                    className="inline-flex items-center gap-1 px-2 py-0.5 text-[11px] font-semibold text-white bg-indigo-700 hover:bg-indigo-800 rounded transition-colors whitespace-nowrap"
                  >
                    <GitMerge className="w-3 h-3" />
                    Merge into 1 Demand
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      onMergeDemands(grp.demandIds, { openAfter: true });
                      setSelectedDemandIds(new Set());
                    }}
                    className="px-2 py-0.5 text-[11px] font-semibold text-indigo-800 bg-indigo-50 hover:bg-indigo-100 border border-indigo-200 rounded transition-colors whitespace-nowrap"
                  >
                    Merge &amp; Open
                  </button>
                </div>
              ))}
            </div>
          </div>
        )}

      {viewMode === 'demands' && selectedDemandIds.size > 0 && (
        <form
          onSubmit={handleApplyBulkObd}
          className="no-print bg-emerald-50 border border-emerald-200 rounded-lg px-4 py-2.5 flex flex-wrap items-center justify-between gap-3"
        >
          <div className="text-xs font-medium text-emerald-950 flex flex-wrap items-center gap-2">
            <span>
              <strong className="font-mono-num">{selectedDemandIds.size}</strong> demand(s) selected
            </span>
            {!isPeekMode && onMergeDemands && selectedDemandIds.size >= 2 && (
              <button
                type="button"
                onClick={() => {
                  onMergeDemands(Array.from(selectedDemandIds));
                  setSelectedDemandIds(new Set());
                }}
                title="Selected demands ko ek single Demand ID me combine karein (Undo se wapas alag ho sakta hai)"
                className="inline-flex items-center gap-1.5 px-3 py-1 text-xs font-semibold text-white bg-indigo-700 hover:bg-indigo-800 rounded-md transition-colors whitespace-nowrap"
              >
                <GitMerge className="w-3.5 h-3.5" />
                Merge into 1 Demand ({selectedDemandIds.size})
                {selectedDistinctVehCount > 1 ? ' · Diff Gaadi' : ''}
              </button>
            )}
            <button
              type="button"
              disabled={batchPdfBusy}
              onClick={() => void handleDownloadSelectedBatchPdf('a4')}
              className="inline-flex items-center gap-1.5 px-2.5 py-1 text-xs font-semibold text-rose-900 bg-rose-50 hover:bg-rose-100 border border-rose-300 rounded-md transition-colors whitespace-nowrap disabled:opacity-50"
            >
              <FileText className="w-3.5 h-3.5" />
              {batchPdfBusy ? 'Building PDF...' : `Batch Print A4 PDF (${selectedDemandIds.size})`}
            </button>
            <button
              type="button"
              disabled={batchPdfBusy}
              onClick={() => void handleDownloadSelectedBatchPdf('thermal')}
              className="inline-flex items-center gap-1.5 px-2.5 py-1 text-xs font-semibold text-slate-800 bg-white hover:bg-slate-100 border border-slate-300 rounded-md transition-colors whitespace-nowrap disabled:opacity-50"
            >
              <Printer className="w-3.5 h-3.5" />
              Batch 80mm Gate Slips ({selectedDemandIds.size})
            </button>
          </div>
          {!isPeekMode && onBulkMarkObd && (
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
          )}
        </form>
      )}

      {viewMode === 'demands' ? (
        <div className="print-bw bg-white border border-slate-200 rounded-lg overflow-x-auto">
          <table className="w-full border-collapse text-xs">
            <thead>
              <tr className="bg-[#1F4E78] text-white">
                {(onBulkMarkObd || visibleDemandIds.length > 0) && (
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
                <th className="px-3 py-2.5 text-left font-semibold border-r border-white/15 whitespace-nowrap">Upload Batch</th>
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
                const meta = getDemandMetaEntry(demandMeta, d.demandId);
                const isHoldPlaceholder = isHoldPlaceholderVehicle(d.vehicleNo);
                const isPostponed = meta?.carryForwardStatus === 'POSTPONED_HOLD';
                const isClearedNextDay = meta?.carryForwardStatus === 'CLEARED_NEXT_DAY';
                return (
                  <tr
                    key={d.demandId}
                    className={
                      isSelected
                        ? 'bg-emerald-50/60'
                        : isHoldPlaceholder || isPostponed
                        ? 'bg-amber-50/45 hover:bg-amber-50/80'
                        : 'hover:bg-slate-50'
                    }
                  >
                    {(onBulkMarkObd || visibleDemandIds.length > 0) && (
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
                    <td className="px-3 py-2 whitespace-nowrap">
                      {d.pendingBatchSeq ? (
                        <span
                          title={d.pendingBatchLabel || `Upload #${d.pendingBatchSeq}`}
                          className="inline-block px-1.5 py-0.5 rounded bg-blue-50 text-blue-900 border border-blue-200 font-mono-num text-[10px] font-bold"
                        >
                          Upload #{d.pendingBatchSeq}
                        </span>
                      ) : (
                        <span className="text-[10px] text-slate-400 font-medium">Earlier</span>
                      )}
                    </td>
                    <td className="px-3 py-2 font-mono-num text-slate-600 whitespace-nowrap">
                      {formatDisplayDateTime(d.dateTime)}
                    </td>
                    <td className="px-3 py-2 font-mono-num font-semibold text-slate-900 whitespace-nowrap">
                      {!isPeekMode && reassignDemandId === d.demandId && onReassignHoldVehicle ? (
                        <form
                          onSubmit={(e) => {
                            e.preventDefault();
                            const clean = reassignVehDraft.trim().toUpperCase().replace(/\s+/g, '');
                            if (!clean) return;
                            onReassignHoldVehicle(d.demandId, clean);
                            setReassignDemandId(null);
                            setReassignVehDraft('');
                          }}
                          className="inline-flex items-center gap-1"
                        >
                          <input
                            type="text"
                            autoFocus
                            value={reassignVehDraft}
                            onChange={(e) => setReassignVehDraft(e.target.value.toUpperCase())}
                            placeholder="HR38..."
                            className="w-24 px-1.5 py-0.5 text-[11px] font-mono-num uppercase bg-white border border-emerald-500 rounded"
                          />
                          <button
                            type="submit"
                            className="px-1.5 py-0.5 text-[10px] font-semibold text-white bg-emerald-700 rounded"
                          >
                            Save
                          </button>
                          <button
                            type="button"
                            onClick={() => setReassignDemandId(null)}
                            className="p-0.5 text-slate-500"
                          >
                            <X className="w-3 h-3" />
                          </button>
                        </form>
                      ) : (
                        <div className="inline-flex items-center gap-1.5">
                          <CopyableValue value={d.vehicleNo} label="Vehicle No" nowrap />
                          {!isPeekMode && isHoldPlaceholder && onReassignHoldVehicle && (
                            <button
                              type="button"
                              onClick={() => {
                                setReassignDemandId(d.demandId);
                                setReassignVehDraft('');
                              }}
                              className="no-print px-1.5 py-0.5 text-[10px] font-bold bg-amber-100 text-amber-950 border border-amber-400 rounded hover:bg-amber-200"
                            >
                              Assign Gaadi
                            </button>
                          )}
                        </div>
                      )}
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
                      <div className="flex flex-wrap items-center gap-1">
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
                        {isPostponed && (
                          <span className="px-1.5 py-0.2 rounded bg-amber-100 border border-amber-300 text-amber-950 text-[9px] font-bold">
                            CARRY-FWD
                          </span>
                        )}
                        {isClearedNextDay && (
                          <span className="px-1.5 py-0.2 rounded bg-emerald-100 border border-emerald-300 text-emerald-900 text-[9px] font-bold">
                            CF CLEARED
                          </span>
                        )}
                        {meta?.createdShortVariants && meta.createdShortVariants.length > 0 && (() => {
                          const isRowPunched =
                            d.status.startsWith('SAP Punched') || Boolean((d.sapObdNo || '').trim());
                          const summaryText = meta.createdShortVariants
                            .map((sv) => `${sv.productDescription || sv.materialCode} (−${sv.shortQty})`)
                            .join(', ');
                          const firstSv = meta.createdShortVariants[0];
                          const extraCount = meta.createdShortVariants.length - 1;
                          return (
                            <span
                              title={
                                isRowPunched
                                  ? `OBD Cleared · Short at Creation Identity: ${summaryText}`
                                  : `Created with FG Shortage: ${summaryText}`
                              }
                              className={`px-1.5 py-0.2 rounded border text-[9px] font-bold font-mono-num ${
                                isRowPunched
                                  ? 'bg-amber-50 border-amber-300 text-amber-900'
                                  : 'bg-red-50 border-red-300 text-red-800'
                              }`}
                            >
                              {isRowPunched ? 'WAS SHORT: ' : 'SHORT: '}
                              {firstSv.materialCode} −{firstSv.shortQty}
                              {extraCount > 0 ? ` +${extraCount}` : ''}
                            </span>
                          );
                        })()}
                      </div>
                    </td>
                    <td className="px-3 py-2 font-mono-num text-slate-700 whitespace-nowrap">
                      <CopyableValue value={d.sapObdNo} label="SAP OBD" nowrap />
                    </td>
                    <td className="no-print px-3 py-2 text-right whitespace-nowrap">
                      {isPeekMode ? (
                        <button
                          type="button"
                          onClick={() => setPeekMatrixDemandId(d.demandId)}
                          className="inline-flex items-center gap-1 px-2.5 py-1 text-xs font-semibold text-indigo-800 bg-indigo-50 hover:bg-indigo-100 border border-indigo-200 rounded transition-colors"
                          title="Read-only demand sheet dekhein (aaj ke active planning par koi asar nahi padega)"
                        >
                          <Eye className="w-3.5 h-3.5" />
                          View Sheet
                        </button>
                      ) : (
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
                          <a
                            href={(() => {
                              const dRecs = effectiveArchive.filter(
                                (r) => r.demandId === d.demandId
                              );
                              const dMeta = getDemandMetaEntry(demandMeta, d.demandId);
                              const parties = Array.from(
                                new Set(dRecs.map((r) => r.partyName).filter(Boolean))
                              );
                              const drs = Array.from(
                                new Set(dRecs.map((r) => r.drCode).filter(Boolean))
                              );
                              const itemMap = new Map<string, number>();
                              let totalBags = 0;
                              for (const r of dRecs) {
                                const q = Number(r.qty) || 0;
                                totalBags += q;
                                const lbl = r.productDescription || r.materialCode;
                                if (lbl && q > 0) {
                                  itemMap.set(lbl, (itemMap.get(lbl) || 0) + q);
                                }
                              }
                              const totalMt = (totalBags * (defaultBagWeightKg || 50)) / 1000;
                              return buildWhatsAppShareUrl(
                                '',
                                buildPartyDispatchWhatsAppText({
                                  companyName: branding?.companyLegalName || branding?.appName,
                                  partyName:
                                    parties.length > 1
                                      ? `${parties[0]} + ${parties.length - 1} more`
                                      : parties[0] || 'Dealer',
                                  drCode: drs.slice(0, 3).join(', '),
                                  vehicleNo: d.vehicleNo,
                                  driverName: dMeta?.driverName,
                                  driverMobile: dMeta?.driverMobile,
                                  route: d.route,
                                  totalBags,
                                  totalMt,
                                  dateTime: d.dateTime,
                                  sapObdNo: d.sapObdNo,
                                  items: Array.from(itemMap.entries()).map(
                                    ([productDescription, qty]) => ({
                                      productDescription,
                                      qty,
                                    })
                                  ),
                                })
                              );
                            })()}
                            target="_blank"
                            rel="noopener noreferrer"
                            className="inline-flex items-center gap-1 px-2 py-1 text-xs font-medium text-emerald-800 bg-emerald-50 hover:bg-emerald-100 border border-emerald-200 rounded transition-colors"
                            title="Send 1-click WhatsApp Party Dispatch Update"
                          >
                            <MessageSquareText className="w-3 h-3" />
                            WA Party
                          </a>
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
                      )}
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      ) : viewMode === 'calendar' ? (
        <div className="space-y-3">
          <div className="bg-white border border-slate-200 rounded-lg p-3 sm:p-4 space-y-3">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="flex items-center gap-2">
                <Calendar className="w-4 h-4 text-blue-700" />
                <h2 className="text-sm font-bold text-slate-900">
                  {calendarMonth.toLocaleDateString('en-IN', {
                    month: 'long',
                    year: 'numeric',
                  })}
                </h2>
              </div>
              <div className="flex items-center gap-1.5">
                <button
                  type="button"
                  onClick={() =>
                    setCalendarMonth((d) => new Date(d.getFullYear(), d.getMonth() - 1, 1))
                  }
                  className="inline-flex items-center gap-1 px-2.5 py-1 text-xs font-medium bg-white border border-slate-300 rounded hover:bg-slate-50"
                >
                  <ChevronLeft className="w-3.5 h-3.5" />
                  Prev
                </button>
                <button
                  type="button"
                  onClick={() => {
                    const now = new Date();
                    setCalendarMonth(new Date(now.getFullYear(), now.getMonth(), 1));
                    setSelectedCalendarDay(toLocalYmd(now.toISOString()));
                  }}
                  className="px-2.5 py-1 text-xs font-semibold bg-blue-50 text-blue-800 border border-blue-200 rounded hover:bg-blue-100"
                >
                  Today
                </button>
                <button
                  type="button"
                  onClick={() =>
                    setCalendarMonth((d) => new Date(d.getFullYear(), d.getMonth() + 1, 1))
                  }
                  className="inline-flex items-center gap-1 px-2.5 py-1 text-xs font-medium bg-white border border-slate-300 rounded hover:bg-slate-50"
                >
                  Next
                  <ChevronRight className="w-3.5 h-3.5" />
                </button>
              </div>
            </div>

            <div className="grid grid-cols-7 gap-1.5 text-[11px]">
              {['Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun'].map((wd) => (
                <div
                  key={wd}
                  className="py-1 text-center font-bold uppercase tracking-wider text-slate-500 bg-slate-50 rounded"
                >
                  {wd}
                </div>
              ))}
              {calendarCells.map((cell) => {
                const bucket = calendarGroupedByDay.get(cell.ymd);
                const isSelectedDay = selectedCalendarDay === cell.ymd;
                const mt = bucket
                  ? ((bucket.totalQty * (defaultBagWeightKg > 0 ? defaultBagWeightKg : 50)) / 1000).toFixed(1)
                  : '0';
                return (
                  <div
                    key={cell.ymd}
                    onClick={() => setSelectedCalendarDay(cell.ymd)}
                    className={`min-h-[86px] rounded-md border p-1.5 cursor-pointer transition-colors flex flex-col justify-between ${
                      isSelectedDay
                        ? 'border-blue-600 ring-2 ring-blue-200 bg-blue-50/40'
                        : cell.inMonth
                        ? 'border-slate-200 bg-white hover:bg-slate-50'
                        : 'border-slate-100 bg-slate-50/60 text-slate-400'
                    }`}
                  >
                    <div className="flex items-center justify-between gap-1">
                      <span
                        className={`font-mono-num text-[11px] font-bold ${
                          cell.inMonth ? 'text-slate-800' : 'text-slate-400'
                        }`}
                      >
                        {cell.dayNum}
                      </span>
                      {bucket && (
                        <span className="px-1 py-0.2 rounded bg-emerald-100 text-emerald-900 font-mono-num text-[9px] font-bold">
                          {bucket.demands.length}T · {mt}MT
                        </span>
                      )}
                    </div>
                    {bucket && (
                      <div className="mt-1 space-y-0.5 overflow-hidden">
                        {bucket.demands.slice(0, 3).map((d) => {
                          const th = getDemandColorTheme(d.colorCode);
                          return (
                            <button
                              key={d.demandId}
                              type="button"
                              onClick={(e) => {
                                e.stopPropagation();
                                if (isPeekMode) setPeekMatrixDemandId(d.demandId);
                                else onLoadDemand(d.demandId);
                              }}
                              style={{ backgroundColor: th.rowFill, color: th.rowFont }}
                              title={`Load ${d.demandId} (${d.vehicleNo}) · ${d.totalQty} bags`}
                              className="w-full text-left px-1 py-0.5 rounded text-[9px] font-mono-num font-bold truncate border border-black/15 hover:brightness-95"
                            >
                              {d.colorCode} · {d.vehicleNo}
                            </button>
                          );
                        })}
                        {bucket.demands.length > 3 && (
                          <div className="text-[9px] font-semibold text-blue-700 pl-0.5">
                            +{bucket.demands.length - 3} more
                          </div>
                        )}
                      </div>
                    )}
                  </div>
                );
              })}
            </div>
          </div>

          {selectedCalendarDay && (
            <div className="bg-white border border-slate-200 rounded-lg p-3 space-y-2">
              <div className="flex items-center justify-between gap-2 text-xs">
                <span className="font-bold text-slate-900 font-mono-num">
                  Dispatches on {selectedCalendarDay}
                </span>
                <button
                  type="button"
                  onClick={() => setSelectedCalendarDay(null)}
                  className="text-slate-500 hover:text-slate-900 text-[11px]"
                >
                  Close
                </button>
              </div>
              {!(calendarGroupedByDay.get(selectedCalendarDay)?.demands.length) ? (
                <p className="text-xs text-slate-500">No vehicle demands recorded on this date.</p>
              ) : (
                <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-2">
                  {calendarGroupedByDay.get(selectedCalendarDay)!.demands.map((d) => {
                    const th = getDemandColorTheme(d.colorCode);
                    return (
                      <div
                        key={d.demandId}
                        className="border border-slate-200 rounded-md p-2.5 flex items-center justify-between gap-2 text-xs bg-slate-50/70"
                      >
                        <div className="min-w-0">
                          <div className="flex items-center gap-1.5">
                            <span
                              className="w-2.5 h-2.5 rounded-xs border border-black/20 shrink-0"
                              style={{ backgroundColor: th.rowFill }}
                            />
                            <span className="font-mono-num font-bold text-slate-900">
                              {d.colorCode} · {d.vehicleNo}
                            </span>
                          </div>
                          <div className="text-[11px] text-slate-600 font-mono-num mt-0.5">
                            {d.demandId} · {d.totalQty} bags · {d.status}
                          </div>
                        </div>
                        <button
                          type="button"
                          onClick={() => {
                            if (isPeekMode) setPeekMatrixDemandId(d.demandId);
                            else onLoadDemand(d.demandId);
                          }}
                          className="px-2.5 py-1 text-[11px] font-semibold bg-blue-700 hover:bg-blue-800 text-white rounded shrink-0"
                        >
                          {isPeekMode ? 'View Sheet' : 'Open'}
                        </button>
                      </div>
                    );
                  })}
                </div>
              )}
            </div>
          )}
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
                <th className="px-2.5 py-2.5 text-center font-semibold border-r border-white/15 whitespace-nowrap">Plant</th>
                <th className="px-2.5 py-2.5 text-left font-semibold border-r border-white/15 min-w-[215px]">Party Name</th>
                <th className="px-2.5 py-2.5 text-left font-semibold border-r border-white/15 min-w-[115px] whitespace-nowrap">Material</th>
                <th className="px-2.5 py-2.5 text-left font-semibold border-r border-white/15 min-w-[195px]">Description</th>
                <th className="px-2.5 py-2.5 text-right font-semibold border-r border-white/15 whitespace-nowrap">Qty</th>
                <th className="px-2.5 py-2.5 text-left font-semibold border-r border-white/15 min-w-[125px] whitespace-nowrap">Channel / POS</th>
                <th className="px-2.5 py-2.5 text-left font-semibold border-r border-white/15 whitespace-nowrap">Status</th>
                <th className="px-2.5 py-2.5 text-left font-semibold border-r border-white/15 min-w-[105px] whitespace-nowrap">SAP OBD</th>
                <th className="no-print px-2.5 py-2.5 text-center font-semibold whitespace-nowrap">Edit</th>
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
                    <td className="px-2.5 py-1.5 text-center font-mono-num font-semibold text-slate-700 whitespace-nowrap">
                      {rec.plantCode || '—'}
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
                    <td className="no-print px-2 py-1.5 text-center whitespace-nowrap">
                      {isPeekMode ? (
                        <button
                          type="button"
                          onClick={() => setPeekMatrixDemandId(rec.demandId)}
                          title={`Preview ${rec.demandId} read-only`}
                          className="inline-flex items-center gap-1 px-2 py-0.5 text-[11px] font-semibold text-indigo-800 bg-indigo-50 hover:bg-indigo-100 border border-indigo-200 rounded transition-colors"
                        >
                          <Eye className="w-3 h-3" />
                          View
                        </button>
                      ) : (
                        <button
                          type="button"
                          onClick={() => onLoadDemand(rec.demandId)}
                          title={`Edit ${rec.demandId} in Demand View`}
                          className="inline-flex items-center gap-1 px-2 py-0.5 text-[11px] font-semibold text-blue-800 bg-white hover:bg-blue-50 border border-blue-300 rounded transition-colors"
                        >
                          <Pencil className="w-3 h-3" />
                          Edit
                        </button>
                      )}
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

      {viewMode === 'demands' && selectedStatusSummary && (
        <div className="no-print sticky bottom-2 z-30 bg-slate-900 text-white rounded-lg shadow-lg px-4 py-2 flex flex-wrap items-center justify-between gap-3 text-xs border border-slate-700">
          <div className="flex flex-wrap items-center gap-3 font-mono-num">
            <span className="px-2 py-0.5 rounded bg-emerald-600 font-bold text-[11px]">
              ARCHIVE STATUS BAR
            </span>
            <span>
              Selected: <strong>{selectedStatusSummary.count} demands</strong>
            </span>
            <span>·</span>
            <span>
              <strong>{selectedStatusSummary.bags.toLocaleString()}</strong> Bags
            </span>
            <span>·</span>
            <span>
              <strong>{selectedStatusSummary.mt.toFixed(2)}</strong> MT
            </span>
          </div>
          <button
            type="button"
            onClick={() => setSelectedDemandIds(new Set())}
            className="px-2.5 py-1 text-[11px] font-semibold bg-white/10 hover:bg-white/20 rounded"
          >
            Clear Selection
          </button>
        </div>
      )}

      {/* Alag-Alag Bulk OBD Pair Paste Modal (E) */}
      {showBulkPairModal && onBulkApplyObdPairs && (
        <div
          className="no-print fixed inset-0 z-50 bg-slate-900/55 flex items-center justify-center p-4"
          onClick={() => setShowBulkPairModal(false)}
        >
          <div
            className="bg-white border border-slate-200 rounded-xl shadow-2xl w-full max-w-2xl overflow-hidden flex flex-col max-h-[88vh]"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="px-4 py-3 bg-indigo-900 text-white flex items-center justify-between gap-2">
              <div>
                <h3 className="text-sm font-bold flex items-center gap-1.5">
                  <ClipboardCheck className="w-4 h-4 text-indigo-200" />
                  Paste Alag-Alag OBDs (Demand / Gaadi No → Individual OBD)
                </h3>
                <p className="text-[11px] text-indigo-100 mt-0.5">
                  Excel ya notepad se har line par Demand ID ya Gaadi No aur uska alag SAP OBD No paste karein.
                </p>
              </div>
              <button
                type="button"
                onClick={() => setShowBulkPairModal(false)}
                className="p-1 rounded hover:bg-white/15"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
            <div className="p-4 space-y-3 overflow-y-auto text-xs">
              <textarea
                rows={5}
                value={bulkPairText}
                onChange={(e) => setBulkPairText(e.target.value)}
                placeholder={`Example (tab, space, comma, = ya -> chalega):\nHR38X1446\t8001234567\nDEM_0042  8001234568\nUP16AB9090 = 8001234569`}
                className="w-full px-3 py-2 font-mono-num text-xs border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-indigo-600"
              />
              {bulkPairPreview.length > 0 && (
                <div className="border border-slate-200 rounded-md overflow-hidden">
                  <div className="px-3 py-1.5 bg-slate-100 border-b border-slate-200 flex items-center justify-between font-semibold text-slate-700">
                    <span>Live Match Preview ({bulkPairPreview.length} lines)</span>
                    <span className="font-mono-num text-emerald-700">
                      {bulkPairPreview.filter((p) => p.matchedDemandId).length} Matched
                    </span>
                  </div>
                  <div className="max-h-48 overflow-y-auto divide-y divide-slate-100">
                    {bulkPairPreview.map((p, idx) => (
                      <div
                        key={idx}
                        className={`px-3 py-1.5 flex items-center justify-between gap-2 ${
                          p.matchedDemandId ? 'bg-emerald-50/50' : 'bg-red-50/50 text-red-800'
                        }`}
                      >
                        <div className="font-mono-num">
                          <strong>{p.targetKey}</strong> →{' '}
                          <span className="text-indigo-800 font-bold">{p.obdNo}</span>
                        </div>
                        <div className="font-mono-num text-[11px]">
                          {p.matchedDemandId ? (
                            <span className="text-emerald-800 font-semibold">
                              ✓ {p.matchedDemandId} ({p.matchedVehicleNo})
                            </span>
                          ) : (
                            <span className="text-red-700">{p.note || 'Not Found'}</span>
                          )}
                        </div>
                      </div>
                    ))}
                  </div>
                </div>
              )}
            </div>
            <div className="px-4 py-3 bg-slate-50 border-t border-slate-200 flex items-center justify-end gap-2">
              <button
                type="button"
                onClick={() => setShowBulkPairModal(false)}
                className="px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-md hover:bg-slate-100"
              >
                Cancel
              </button>
              <button
                type="button"
                disabled={bulkPairPreview.filter((p) => p.matchedDemandId).length === 0}
                onClick={() => {
                  const matched = bulkPairPreview.filter((p) => Boolean(p.matchedDemandId));
                  if (matched.length === 0) return;
                  onBulkApplyObdPairs(matched);
                  setBulkPairText('');
                  setShowBulkPairModal(false);
                }}
                className="inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-semibold text-white bg-emerald-700 hover:bg-emerald-800 rounded-md disabled:opacity-45"
              >
                <CheckCircle2 className="w-3.5 h-3.5" />
                Apply {bulkPairPreview.filter((p) => p.matchedDemandId).length} Matched OBDs
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Read-Only Backup Demand Sheet Preview Modal (Zero Touch to Today's Live State) */}
      {isPeekMode && peekMatrix && (
        <div
          className="no-print fixed inset-0 z-50 bg-slate-900/55 flex items-center justify-center p-4"
          onClick={() => setPeekMatrixDemandId(null)}
        >
          <div
            className="bg-white border border-slate-200 rounded-xl shadow-2xl w-full max-w-5xl overflow-hidden flex flex-col max-h-[88vh]"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="px-4 py-3 bg-slate-900 text-white flex flex-wrap items-center justify-between gap-2">
              <div className="min-w-0">
                <div className="flex flex-wrap items-center gap-2">
                  <span className="px-2 py-0.5 rounded bg-amber-400 text-slate-950 font-mono-num text-[10px] font-bold uppercase">
                    Read-Only Backup Sheet
                  </span>
                  <span className="font-mono-num font-bold text-sm">
                    {peekMatrix.colorCode} · {peekMatrix.vehicleNo}
                  </span>
                  <span className="font-mono-num text-xs text-slate-300">
                    {peekMatrix.demandId}
                  </span>
                </div>
                <div className="text-[11px] text-slate-300 font-mono-num mt-0.5">
                  {formatDisplayDateTime(peekMatrix.dateTime)} · Route: {peekMatrix.route || 'ALL'} · Grand Total: {peekMatrixTotals.grandTotal} bags
                </div>
              </div>
              <div className="flex items-center gap-2">
                <QuickCopyButton
                  getText={() =>
                    uniqueNonEmpty(peekMatrix.rows.map((r) => r.salesOrder)).join('\n')
                  }
                  label="Copy SOs"
                  copiedLabel="Copied"
                  toastLabel="Backup Demand SOs"
                  tone="amber"
                />
                <QuickCopyButton
                  getText={() => {
                    const hdr = [
                      'AG',
                      'DR Code',
                      'Sales Order',
                      'Party Name',
                      ...peekMatrix.products.map((p) => p.productDescription),
                      'Row Total',
                    ].join('\t');
                    const rowsTxt = peekMatrix.rows
                      .map((r) =>
                        [
                          r.agNo,
                          r.drCode,
                          r.salesOrder,
                          r.partyName,
                          ...peekMatrix.products.map((p) => r.quantities[p.key] || 0),
                          peekMatrixTotals.rowTotals[r.orderKey] || 0,
                        ].join('\t')
                      )
                      .join('\n');
                    return `${hdr}\n${rowsTxt}`;
                  }}
                  label="Copy Sheet"
                  copiedLabel="Copied"
                  toastLabel="Backup Demand Matrix (TSV)"
                  tone="blue"
                />
                <button
                  type="button"
                  onClick={() => setPeekMatrixDemandId(null)}
                  className="p-1.5 text-slate-300 hover:text-white rounded"
                  aria-label="Close backup sheet preview"
                >
                  <X className="w-4 h-4" />
                </button>
              </div>
            </div>
            <div className="p-4 overflow-auto flex-1">
              <div className="border border-slate-200 rounded-lg overflow-x-auto">
                <table className="w-full border-collapse text-xs">
                  <thead>
                    <tr className="bg-[#1F4E78] text-white">
                      <th className="px-2.5 py-2 text-center font-semibold border-r border-white/15">AG</th>
                      <th className="px-2.5 py-2 text-left font-semibold border-r border-white/15 whitespace-nowrap">DR Code</th>
                      <th className="px-2.5 py-2 text-left font-semibold border-r border-white/15 whitespace-nowrap">Sales Order</th>
                      <th className="px-2.5 py-2 text-left font-semibold border-r border-white/15 min-w-[200px]">Party Name</th>
                      {peekMatrix.products.map((p) => (
                        <th
                          key={p.key}
                          className="px-2.5 py-2 text-right font-semibold border-r border-white/15 whitespace-nowrap"
                          title={p.materialCode}
                        >
                          {p.productDescription}
                        </th>
                      ))}
                      <th className="px-2.5 py-2 text-right font-semibold whitespace-nowrap">Total</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-200">
                    {peekMatrix.rows.map((row) => (
                      <tr key={row.orderKey} className="hover:bg-slate-50">
                        <td className="px-2.5 py-1.5 text-center font-mono-num font-semibold">{row.agNo}</td>
                        <td className="px-2.5 py-1.5 font-mono-num whitespace-nowrap">{row.drCode}</td>
                        <td className="px-2.5 py-1.5 font-mono-num whitespace-nowrap">{row.salesOrder}</td>
                        <td className="px-2.5 py-1.5 text-slate-900">{row.partyName}</td>
                        {peekMatrix.products.map((p) => {
                          const q = Number(row.quantities[p.key]) || 0;
                          return (
                            <td
                              key={p.key}
                              className={`px-2.5 py-1.5 text-right font-mono-num ${
                                q > 0 ? 'font-semibold text-slate-900' : 'text-slate-300'
                              }`}
                            >
                              {q > 0 ? q : '—'}
                            </td>
                          );
                        })}
                        <td className="px-2.5 py-1.5 text-right font-mono-num font-bold text-slate-900">
                          {peekMatrixTotals.rowTotals[row.orderKey] || 0}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                  <tfoot>
                    <tr className="bg-slate-100 font-bold text-slate-900 border-t-2 border-slate-300">
                      <td colSpan={4} className="px-2.5 py-2 text-right uppercase text-[11px]">
                        Grand Total
                      </td>
                      {peekMatrix.products.map((p) => (
                        <td key={p.key} className="px-2.5 py-2 text-right font-mono-num">
                          {peekMatrixTotals.columnTotals[p.key] || 0}
                        </td>
                      ))}
                      <td className="px-2.5 py-2 text-right font-mono-num text-blue-900">
                        {peekMatrixTotals.grandTotal}
                      </td>
                    </tr>
                  </tfoot>
                </table>
              </div>
            </div>
            <div className="px-4 py-2.5 bg-slate-50 border-t border-slate-200 flex items-center justify-between text-xs text-slate-600">
              <span>Read-only preview from backup snapshot — aaj ka live planning untouched hai.</span>
              <button
                type="button"
                onClick={() => setPeekMatrixDemandId(null)}
                className="px-3 py-1.5 text-xs font-semibold text-white bg-slate-900 hover:bg-slate-800 rounded-md"
              >
                Close Preview
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
});

/* =========================================================
   8. DAILY SUMMARY + PLANNING VS ACTUAL BILLING & VARIANT SHORT
   ========================================================= */
interface DailySummaryViewProps {
  rows: VehicleSummaryRow[];
  archive?: ArchiveRecord[];
  cleanedData?: CleanedOrderRow[];
  fgStock?: FgStockItem[];
  fgDeductionMode?: FgDeductionMode;
  fgBaselineAt?: string;
  demandMeta?: Record<string, DemandLogisticsMeta>;
  defaultBagWeightKg?: number;
  branding?: WorkspaceBrandingConfig;
  dayCloseRecords?: Record<string, DayCloseRecord>;
  onSaveDayCloseTarget?: (dateIso: string, targetBags: number, targetTrucks: number) => void;
  onCloseDayAndRollover?: (payload: {
    dateIso: string;
    targetBags: number;
    targetTrucks: number;
    autoPostponeIds: string[];
    notes: string;
  }) => void;
  onUnlockDayClose?: (dateIso: string) => void;
  onReassignHoldVehicle?: (demandId: string, newVehicleNo: string) => void;
  onTogglePostponeDemand?: (
    demandId: string,
    nextStatus: 'POSTPONED_HOLD' | 'ACTIVE',
    reason?: string
  ) => void;
  onUpdateLogisticsMeta?: (demandId: string, patch: Partial<DemandLogisticsMeta>) => void;
  onLoadDemand?: (demandId: string) => void;
  onOpenDetailedMis?: () => void;
  onClearQuickInputAndGo: () => void;
  onExportWorkbook: () => void;
}

export const DailySummaryView: React.FC<DailySummaryViewProps> = React.memo(({
  rows,
  archive = [],
  cleanedData = [],
  fgStock = [],
  fgDeductionMode = 'UNPUNCHED',
  fgBaselineAt = '',
  demandMeta = {},
  defaultBagWeightKg = 50,
  branding,
  dayCloseRecords = {},
  onSaveDayCloseTarget,
  onCloseDayAndRollover,
  onUnlockDayClose,
  onReassignHoldVehicle,
  onTogglePostponeDemand,
  onUpdateLogisticsMeta,
  onLoadDemand,
  onOpenDetailedMis,
  onClearQuickInputAndGo,
  onExportWorkbook,
}) => {
  const [subTab, setSubTab] = useState<'plan_vs_billing' | 'vehicle_summary'>('plan_vs_billing');
  const [selectedDate, setSelectedDate] = useState<string>('');
  const [reasonFilter, setReasonFilter] = useState<'ALL' | 'VARIANCE_ONLY' | 'SHORT_ONLY'>('ALL');
  const [search, setSearch] = useState('');
  const [cfReassignId, setCfReassignId] = useState<string | null>(null);
  const [cfReassignVeh, setCfReassignVeh] = useState('');
  const [closeDayNote, setCloseDayNote] = useState('');

  const grandTotal = useMemo(() => rows.reduce((acc, r) => acc + r.totalQty, 0), [rows]);
  const grandMt = useMemo(() => rows.reduce((acc, r) => acc + (r.totalMt || 0), 0), [rows]);

  const planVsBilling = useMemo(
    () =>
      buildDailyPlanVsBillingReport({
        archive,
        demandMeta,
        fgStock,
        fgDeductionMode,
        fgBaselineAt,
        dateFilter: selectedDate,
        defaultBagWeightKg,
      }),
    [archive, demandMeta, fgStock, fgDeductionMode, fgBaselineAt, selectedDate, defaultBagWeightKg]
  );

  const activeDateIso = useMemo(
    () =>
      planVsBilling.dateFilter && planVsBilling.dateFilter !== 'ALL'
        ? planVsBilling.dateFilter
        : planVsBilling.availableDates[0] || localDateIso(),
    [planVsBilling.dateFilter, planVsBilling.availableDates]
  );

  const activeDayRecord = dayCloseRecords[activeDateIso];
  const [targetBagsDraft, setTargetBagsDraft] = useState<string>('');
  const [targetTrucksDraft, setTargetTrucksDraft] = useState<string>('');

  useEffect(() => {
    setTargetBagsDraft(
      activeDayRecord?.hardCopyTargetBags ? String(activeDayRecord.hardCopyTargetBags) : ''
    );
    setTargetTrucksDraft(
      activeDayRecord?.hardCopyTargetTrucks ? String(activeDayRecord.hardCopyTargetTrucks) : ''
    );
    setCloseDayNote(activeDayRecord?.note || '');
  }, [activeDateIso, activeDayRecord?.hardCopyTargetBags, activeDayRecord?.hardCopyTargetTrucks, activeDayRecord?.note]);

  const reconciliationStats = useMemo(() => {
    const hardCopyTargetBags = Math.max(0, Number(targetBagsDraft) || activeDayRecord?.hardCopyTargetBags || 0);
    const hardCopyTargetTrucks = Math.max(0, Number(targetTrucksDraft) || activeDayRecord?.hardCopyTargetTrucks || 0);
    const enteredPlannedBags = planVsBilling.totalPlannedBags;
    const billedBags = planVsBilling.totalActualBilledBags;
    const entryShortBags = hardCopyTargetBags > 0 ? Math.max(0, hardCopyTargetBags - enteredPlannedBags) : 0;
    const planToBillingCutBags = Math.max(0, enteredPlannedBags - billedBags);
    const totalCarryForwardShort =
      hardCopyTargetBags > 0
        ? Math.max(0, hardCopyTargetBags - billedBags)
        : planToBillingCutBags;

    const queueRows = planVsBilling.rows.filter((r) => {
      const m = getDemandMetaEntry(demandMeta, r.demandId);
      return (
        !r.isPunched ||
        isHoldPlaceholderVehicle(r.vehicleNo) ||
        m?.carryForwardStatus === 'POSTPONED_HOLD' ||
        r.varianceBags < 0
      );
    });

    const clearedDemandIds = new Set<string>();
    let yesterdayClearedBags = 0;
    for (const rec of archive) {
      const m = getDemandMetaEntry(demandMeta, rec.demandId);
      if (m?.carryForwardStatus === 'CLEARED_NEXT_DAY') {
        const cIso = normalizeDateIso(m.clearedDateIso) || normalizeDateIso(rec.dateTime);
        if (!selectedDate || selectedDate === 'ALL' || cIso === activeDateIso) {
          clearedDemandIds.add(rec.demandId.trim().toUpperCase());
          yesterdayClearedBags += Number(rec.qty) || 0;
        }
      }
    }

    return {
      hardCopyTargetBags,
      hardCopyTargetTrucks,
      enteredPlannedBags,
      billedBags,
      entryShortBags,
      planToBillingCutBags,
      totalCarryForwardShort,
      queueRows,
      yesterdayClearedDemands: clearedDemandIds.size,
      yesterdayClearedBags,
      unpunchedHoldIds: planVsBilling.rows.filter((r) => !r.isPunched).map((r) => r.demandId),
    };
  }, [targetBagsDraft, targetTrucksDraft, activeDayRecord, planVsBilling, demandMeta, archive, selectedDate, activeDateIso]);

  const visibleReportRows = useMemo(() => {
    const q = search.trim().toLowerCase();
    return planVsBilling.rows.filter((r) => {
      if (reasonFilter === 'VARIANCE_ONLY' && r.varianceBags === 0 && r.isPunched) return false;
      if (reasonFilter === 'SHORT_ONLY' && r.totalVariantShortBags === 0) return false;
      if (!q) return true;
      return (
        r.demandId.toLowerCase().includes(q) ||
        r.vehicleNo.toLowerCase().includes(q) ||
        r.colorCode.toLowerCase().includes(q) ||
        r.route.toLowerCase().includes(q) ||
        r.sapObdNo.toLowerCase().includes(q) ||
        r.varianceReason.toLowerCase().includes(q) ||
        r.varianceNote.toLowerCase().includes(q) ||
        r.variantShortItems.some(
          (v) =>
            v.materialCode.toLowerCase().includes(q) ||
            v.productDescription.toLowerCase().includes(q)
        )
      );
    });
  }, [planVsBilling.rows, reasonFilter, search]);

  if (rows.length === 0 && archive.length === 0) {
    return (
      <div className="bg-white border border-slate-200 rounded-lg p-12 text-center">
        <h2 className="text-lg font-semibold text-slate-900">No Vehicle Dispatches Recorded</h2>
        <p className="text-sm text-slate-500 mt-1.5">
          Generate at least one demand to populate Daily Planning vs Actual Billing and Vehicle Summary.
        </p>
      </div>
    );
  }

  return (
    <div className="space-y-4">
      <div className="no-print bg-white border border-slate-200 rounded-lg px-4 py-3 flex flex-wrap items-center justify-between gap-3">
        <div>
          <h1 className="text-base font-semibold text-slate-900 flex items-center gap-2">
            <BarChart3 className="w-4 h-4 text-blue-700" />
            Daily Demand Planning vs Actual Billing &amp; Vehicle Summary
          </h1>
          <p className="text-xs text-slate-500 mt-0.5">
            {rows.length} vehicles · Grand Total {grandTotal.toLocaleString()} units ·{' '}
            {grandMt.toFixed(2)} MT · Billing Eff: {planVsBilling.billingEfficiencyPct}%
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <div className="flex items-center gap-1 p-1 bg-slate-100 rounded-md">
            <button
              type="button"
              onClick={() => setSubTab('plan_vs_billing')}
              className={`gd-subtab-btn px-3 py-1.5 text-xs font-semibold rounded transition-colors whitespace-nowrap ${
                subTab === 'plan_vs_billing'
                  ? 'bg-white text-slate-900 shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              Planning vs Actual Billing ({planVsBilling.totalDemands})
            </button>
            <button
              type="button"
              onClick={() => setSubTab('vehicle_summary')}
              className={`gd-subtab-btn px-3 py-1.5 text-xs font-semibold rounded transition-colors whitespace-nowrap ${
                subTab === 'vehicle_summary'
                  ? 'bg-white text-slate-900 shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              Vehicle-Wise Summary ({rows.length})
            </button>
          </div>

          {onOpenDetailedMis && (
            <button
              type="button"
              onClick={onOpenDetailedMis}
              className="gd-ui-btn inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-indigo-900 bg-indigo-50 border border-indigo-200 hover:bg-indigo-100 rounded-md transition-colors whitespace-nowrap"
            >
              <BarChart3 className="w-3.5 h-3.5 text-indigo-700" />
              Detailed MIS &amp; 360° Reco
            </button>
          )}

          <button
            type="button"
            onClick={onClearQuickInputAndGo}
            className="gd-ui-btn inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-white bg-blue-700 hover:bg-blue-800 rounded-md transition-colors whitespace-nowrap"
          >
            <RotateCcw className="w-3.5 h-3.5" />
            Clear Quick Input for Next Gaadi
          </button>

          {subTab === 'plan_vs_billing' ? (
            <>
              <QuickCopyButton
                getText={() => {
                  const hdr = [
                    'Date',
                    'Demand ID',
                    'Vehicle No',
                    'Colour',
                    'Route',
                    'SAP OBD',
                    'Order Qty',
                    'Planned Demand',
                    'Actual SAP Billed',
                    'Variance (Bags)',
                    'Planned MT',
                    'Actual Billed MT',
                    'Reason',
                    'Note',
                    'Variant Short',
                  ].join('\t');
                  const body = visibleReportRows
                    .map((r) =>
                      [
                        r.dateIso,
                        r.demandId,
                        r.vehicleNo,
                        r.colorCode,
                        r.route,
                        r.sapObdNo || '-',
                        r.originalOrderBags,
                        r.plannedBags,
                        r.actualBilledBags,
                        r.varianceBags,
                        r.plannedMt.toFixed(2),
                        r.actualBilledMt.toFixed(2),
                        r.varianceReason,
                        r.varianceNote,
                        r.variantShortItems
                          .map((v) => `${v.materialCode}:-${v.shortBags}`)
                          .join(', ') || '-',
                      ].join('\t')
                    )
                    .join('\n');
                  return `${hdr}\n${body}`;
                }}
                label="Copy Report TSV"
                copiedLabel="Copied TSV"
                toastLabel="Daily Planning vs Billing (TSV)"
              />
              <button
                type="button"
                onClick={() => void exportDailyPlanVsBillingExcel(planVsBilling)}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-emerald-700 hover:bg-emerald-800 rounded-md transition-colors whitespace-nowrap"
              >
                <FileSpreadsheet className="w-3.5 h-3.5" />
                Export Plan vs Billing .xlsx
              </button>
              <button
                type="button"
                onClick={() =>
                  exportManagerShiftSummaryPdf({
                    dateIso: activeDateIso,
                    report: planVsBilling,
                    archive,
                    demandMeta,
                    dayClose: activeDayRecord,
                    yesterdayClearedBags: reconciliationStats.yesterdayClearedBags,
                    yesterdayClearedCount: reconciliationStats.yesterdayClearedDemands,
                    defaultBagWeightKg,
                    branding,
                  })
                }
                title="1-Page Executive Shift Summary PDF for Manager / WhatsApp"
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-rose-700 hover:bg-rose-800 rounded-md transition-colors whitespace-nowrap"
              >
                <FileText className="w-3.5 h-3.5" />
                Manager Shift PDF
              </button>
            </>
          ) : (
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
          )}

          <button
            type="button"
            onClick={() => window.print()}
            title="Print B&W [Ctrl+P]"
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md transition-colors whitespace-nowrap"
          >
            <Printer className="w-3.5 h-3.5" />
            <span>Print B&amp;W</span>
          </button>
          <button
            type="button"
            onClick={onExportWorkbook}
            title="Export Full Workbook [Alt+E]"
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md transition-colors whitespace-nowrap"
          >
            <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-700" />
            <span>Full Workbook</span>
          </button>
        </div>
      </div>

      {subTab === 'plan_vs_billing' ? (
        <div className="space-y-4">
          {/* Date & Reason Filter Bar */}
          <div className="no-print bg-white border border-slate-200 rounded-lg px-4 py-2.5 flex flex-wrap items-center justify-between gap-3 text-xs">
            <div className="flex flex-wrap items-center gap-2">
              <span className="inline-flex items-center gap-1 font-semibold text-slate-700">
                <Calendar className="w-3.5 h-3.5 text-blue-700" />
                Dispatch Date:
              </span>
              <select
                aria-label="Filter Plan vs Billing Date"
                value={planVsBilling.dateFilter}
                onChange={(e) => setSelectedDate(e.target.value)}
                className="px-2.5 py-1 border border-slate-300 rounded-md bg-white font-mono-num font-semibold text-slate-900"
              >
                <option value="ALL">All Dates ({archive.length} lines)</option>
                {planVsBilling.availableDates.map((d) => (
                  <option key={d} value={d}>
                    {formatDisplayDate(d)} ({d})
                  </option>
                ))}
              </select>

              <div className="flex items-center gap-1 p-0.5 bg-slate-100 rounded-md">
                {(
                  [
                    ['ALL', 'All Demands'],
                    ['VARIANCE_ONLY', 'Variance / Pending OBD'],
                    ['SHORT_ONLY', 'Variant Short Only'],
                  ] as const
                ).map(([fid, flbl]) => (
                  <button
                    key={fid}
                    type="button"
                    onClick={() => setReasonFilter(fid)}
                    className={`px-2.5 py-1 text-[11px] font-semibold rounded whitespace-nowrap ${
                      reasonFilter === fid
                        ? 'bg-white text-slate-900 shadow-xs'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    {flbl}
                  </button>
                ))}
              </div>
            </div>

            <div className="relative min-w-[210px] max-w-xs flex-1">
              <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
              <input
                type="text"
                value={search}
                onChange={(e) => setSearch(e.target.value)}
                placeholder="Search Vehicle, Reason, OBD, SKU..."
                className="w-full pl-8 pr-3 py-1.5 text-xs border border-slate-300 rounded-md"
              />
            </div>
          </div>

          {/* 5 KPI Cards */}
          <div className="bg-white border border-slate-200 rounded-lg grid grid-cols-2 lg:grid-cols-5 divide-y lg:divide-y-0 lg:divide-x divide-slate-200">
            <div className="p-3.5">
              <div className="text-[11px] font-medium text-slate-500">Original Order / Planned</div>
              <div className="text-lg font-bold font-mono-num text-slate-900 mt-0.5">
                {planVsBilling.totalPlannedBags.toLocaleString()}{' '}
                <span className="text-xs font-normal text-slate-500">
                  / {planVsBilling.totalOriginalOrderBags.toLocaleString()} b
                </span>
              </div>
              <div className="text-[11px] font-mono-num text-slate-500">
                {planVsBilling.totalPlannedMt.toFixed(2)} MT ({planVsBilling.totalDemands} demands)
              </div>
            </div>
            <div className="p-3.5">
              <div className="text-[11px] font-medium text-slate-500">Actual SAP Billed (OBD)</div>
              <div className="text-lg font-bold font-mono-num text-emerald-700 mt-0.5">
                {planVsBilling.totalActualBilledBags.toLocaleString()} b
              </div>
              <div className="text-[11px] font-mono-num text-emerald-700">
                {planVsBilling.totalActualBilledMt.toFixed(2)} MT · {planVsBilling.punchedDemands}/{planVsBilling.totalDemands} punched
              </div>
            </div>
            <div className="p-3.5">
              <div className="text-[11px] font-medium text-slate-500">Billing Variance vs Order</div>
              <div
                className={`text-lg font-bold font-mono-num mt-0.5 ${
                  planVsBilling.totalVarianceBags < 0 ? 'text-red-700' : 'text-emerald-700'
                }`}
              >
                {planVsBilling.totalVarianceBags > 0 ? `+${planVsBilling.totalVarianceBags}` : planVsBilling.totalVarianceBags} b
              </div>
              <div className="text-[11px] font-mono-num text-slate-500">
                {planVsBilling.totalVarianceMt > 0 ? `+${planVsBilling.totalVarianceMt}` : planVsBilling.totalVarianceMt} MT · {planVsBilling.pendingPunchDemands} OBD pending
              </div>
            </div>
            <div className="p-3.5">
              <div className="text-[11px] font-medium text-slate-500">Kanta Net Weight</div>
              <div className="text-lg font-bold font-mono-num text-slate-900 mt-0.5">
                {planVsBilling.totalKantaNetMt > 0 ? `${planVsBilling.totalKantaNetMt.toFixed(2)} MT` : '—'}
              </div>
              <div className="text-[11px] text-slate-500">
                Billing Efficiency: <strong className="font-mono-num">{planVsBilling.billingEfficiencyPct}%</strong>
              </div>
            </div>
            <div className="p-3.5">
              <div className="text-[11px] font-medium text-slate-500">Variant Short Total</div>
              <div
                className={`text-lg font-bold font-mono-num mt-0.5 ${
                  planVsBilling.totalVariantShortBags > 0 ? 'text-red-700' : 'text-emerald-700'
                }`}
              >
                {planVsBilling.totalVariantShortBags > 0
                  ? `−${planVsBilling.totalVariantShortBags.toLocaleString()} b`
                  : '0 Short'}
              </div>
              <div className="text-[11px] text-slate-500">
                {planVsBilling.skuShorts.filter((s) => s.shortVsOrderBags > 0 || s.fgAvailable < 0).length} SKU(s) affected
              </div>
            </div>
          </div>

          {/* Hard-Copy Target (e.g. 9000 -> 8500 -> 8400 = 600 Short) + Next-Day Carry-Forward & Day Close */}
          <div className="no-print bg-white border border-slate-200 rounded-lg p-3.5 space-y-3 text-xs">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="flex flex-wrap items-center gap-2">
                <h2 className="text-xs font-bold uppercase tracking-wide text-slate-800 flex items-center gap-1.5">
                  <Clock className="w-3.5 h-3.5 text-indigo-700" />
                  Hard-Copy Reconciliation &amp; Carry-Forward ({activeDateIso})
                </h2>
                {activeDayRecord?.locked ? (
                  <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-rose-100 border border-rose-300 text-rose-900 font-bold text-[10px]">
                    <Lock className="w-3 h-3" />
                    DAY CLOSED &amp; LOCKED
                  </span>
                ) : (
                  <span className="px-2 py-0.5 rounded bg-emerald-50 border border-emerald-200 text-emerald-800 font-semibold text-[10px]">
                    OPEN SHIFT
                  </span>
                )}
              </div>

              <div className="flex flex-wrap items-center gap-2">
                <label className="inline-flex items-center gap-1 text-[11px] text-slate-700">
                  <span className="font-semibold">Hard-Copy Bags:</span>
                  <input
                    type="number"
                    min={0}
                    disabled={Boolean(activeDayRecord?.locked)}
                    value={targetBagsDraft}
                    onChange={(e) => setTargetBagsDraft(e.target.value)}
                    onBlur={() => {
                      if (onSaveDayCloseTarget && !activeDayRecord?.locked) {
                        onSaveDayCloseTarget(
                          activeDateIso,
                          Math.max(0, Number(targetBagsDraft) || 0),
                          Math.max(0, Number(targetTrucksDraft) || 0)
                        );
                      }
                    }}
                    placeholder="e.g. 9000"
                    className="w-24 px-2 py-1 border border-slate-300 rounded font-mono-num font-bold bg-white disabled:bg-slate-100"
                  />
                </label>
                <label className="inline-flex items-center gap-1 text-[11px] text-slate-700">
                  <span className="font-semibold">Trucks:</span>
                  <input
                    type="number"
                    min={0}
                    disabled={Boolean(activeDayRecord?.locked)}
                    value={targetTrucksDraft}
                    onChange={(e) => setTargetTrucksDraft(e.target.value)}
                    onBlur={() => {
                      if (onSaveDayCloseTarget && !activeDayRecord?.locked) {
                        onSaveDayCloseTarget(
                          activeDateIso,
                          Math.max(0, Number(targetBagsDraft) || 0),
                          Math.max(0, Number(targetTrucksDraft) || 0)
                        );
                      }
                    }}
                    placeholder="e.g. 18"
                    className="w-16 px-2 py-1 border border-slate-300 rounded font-mono-num bg-white disabled:bg-slate-100"
                  />
                </label>
                {onSaveDayCloseTarget && !activeDayRecord?.locked && (
                  <button
                    type="button"
                    onClick={() =>
                      onSaveDayCloseTarget(
                        activeDateIso,
                        Math.max(0, Number(targetBagsDraft) || 0),
                        Math.max(0, Number(targetTrucksDraft) || 0)
                      )
                    }
                    className="px-2.5 py-1 text-[11px] font-semibold bg-slate-100 hover:bg-slate-200 border border-slate-300 rounded text-slate-800"
                  >
                    Save Target
                  </button>
                )}
              </div>
            </div>

            <div className="grid grid-cols-2 sm:grid-cols-5 gap-2">
              <div className="px-3 py-2 rounded border border-slate-200 bg-slate-50">
                <div className="text-[10px] font-semibold uppercase text-slate-500">Hard-Copy Target</div>
                <div className="text-sm font-bold font-mono-num text-slate-900 mt-0.5">
                  {reconciliationStats.hardCopyTargetBags > 0
                    ? `${reconciliationStats.hardCopyTargetBags.toLocaleString()} b`
                    : 'Not Set'}
                </div>
              </div>
              <div className="px-3 py-2 rounded border border-blue-200 bg-blue-50/70">
                <div className="text-[10px] font-semibold uppercase text-blue-700">Entered in App</div>
                <div className="text-sm font-bold font-mono-num text-blue-950 mt-0.5">
                  {reconciliationStats.enteredPlannedBags.toLocaleString()} b
                </div>
                {reconciliationStats.entryShortBags > 0 && (
                  <div className="text-[10px] font-mono-num text-amber-800">
                    Entry Gap: {reconciliationStats.entryShortBags.toLocaleString()} b
                  </div>
                )}
              </div>
              <div className="px-3 py-2 rounded border border-emerald-200 bg-emerald-50/70">
                <div className="text-[10px] font-semibold uppercase text-emerald-700">SAP Billed (OBD)</div>
                <div className="text-sm font-bold font-mono-num text-emerald-950 mt-0.5">
                  {reconciliationStats.billedBags.toLocaleString()} b
                </div>
                {reconciliationStats.planToBillingCutBags > 0 && (
                  <div className="text-[10px] font-mono-num text-amber-800">
                    Plan Cut / Unpunched: {reconciliationStats.planToBillingCutBags.toLocaleString()} b
                  </div>
                )}
              </div>
              <div className="px-3 py-2 rounded border border-amber-300 bg-amber-50">
                <div className="text-[10px] font-semibold uppercase text-amber-800">Total Short / Carry-Fwd</div>
                <div className="text-sm font-bold font-mono-num text-red-700 mt-0.5">
                  {reconciliationStats.totalCarryForwardShort.toLocaleString()} b
                </div>
                <div className="text-[10px] text-amber-900">
                  {reconciliationStats.unpunchedHoldIds.length} unpunched / hold truck(s)
                </div>
              </div>
              <div className="px-3 py-2 rounded border border-indigo-200 bg-indigo-50/70">
                <div className="text-[10px] font-semibold uppercase text-indigo-800">Yesterday CF Cleared</div>
                <div className="text-sm font-bold font-mono-num text-indigo-950 mt-0.5">
                  {reconciliationStats.yesterdayClearedBags.toLocaleString()} b
                </div>
                <div className="text-[10px] text-indigo-800">
                  {reconciliationStats.yesterdayClearedDemands} carry-fwd demand(s)
                </div>
              </div>
            </div>

            {/* Day Close & Rollover Controls */}
            <div className="pt-2 border-t border-slate-200 flex flex-wrap items-center justify-between gap-2">
              <input
                type="text"
                disabled={Boolean(activeDayRecord?.locked)}
                value={closeDayNote}
                onChange={(e) => setCloseDayNote(e.target.value)}
                placeholder="Shift Closing Remark (e.g. 500 b hold for truck arrival, 100 b PA50 short)..."
                className="flex-1 min-w-[240px] px-2.5 py-1.5 text-xs border border-slate-300 rounded bg-white disabled:bg-slate-100"
              />
              {activeDayRecord?.locked ? (
                onUnlockDayClose && (
                  <button
                    type="button"
                    onClick={() => onUnlockDayClose(activeDateIso)}
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-rose-900 bg-rose-50 hover:bg-rose-100 border border-rose-300 rounded-md"
                  >
                    <Unlock className="w-3.5 h-3.5" />
                    Unlock Closed Day (PIN)
                  </button>
                )
              ) : (
                onCloseDayAndRollover && (
                  <button
                    type="button"
                    onClick={() =>
                      onCloseDayAndRollover({
                        dateIso: activeDateIso,
                        targetBags: Math.max(0, Number(targetBagsDraft) || 0),
                        targetTrucks: Math.max(0, Number(targetTrucksDraft) || 0),
                        autoPostponeIds: reconciliationStats.unpunchedHoldIds,
                        notes: closeDayNote.trim(),
                      })
                    }
                    className="inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-semibold text-white bg-slate-900 hover:bg-slate-800 rounded-md whitespace-nowrap"
                  >
                    <Lock className="w-3.5 h-3.5" />
                    Close Day &amp; Rollover ({reconciliationStats.unpunchedHoldIds.length} Pending)
                  </button>
                )
              )}
            </div>

            {/* Exact Queue of Unpunched / Postponed / Cut Demands for Next-Day Action */}
            {reconciliationStats.queueRows.length > 0 && (
              <div className="pt-2 border-t border-slate-200 space-y-1.5">
                <div className="text-[11px] font-bold text-slate-800">
                  Carry-Forward / Pending / Cut Demands ({reconciliationStats.queueRows.length}) — Kis Party / Gaadi ka Kitna Baki Hai:
                </div>
                <div className="max-h-44 overflow-y-auto border border-slate-200 rounded divide-y divide-slate-100">
                  {reconciliationStats.queueRows.map((qr) => {
                    const m = getDemandMetaEntry(demandMeta, qr.demandId);
                    const isHold = isHoldPlaceholderVehicle(qr.vehicleNo);
                    const isPostponed = m?.carryForwardStatus === 'POSTPONED_HOLD';
                    const cutBags = Math.max(0, qr.plannedBags - qr.actualBilledBags);
                    return (
                      <div
                        key={qr.demandId}
                        className="px-3 py-1.5 flex flex-wrap items-center justify-between gap-2 text-[11px] hover:bg-slate-50"
                      >
                        <div className="flex flex-wrap items-center gap-2">
                          <span className="font-mono-num font-bold text-slate-900">{qr.demandId}</span>
                          <span className="font-mono-num font-semibold text-blue-900">{qr.vehicleNo}</span>
                          <span className="text-slate-500">Route {qr.route || 'ALL'}</span>
                          {isPostponed && (
                            <span className="px-1.5 py-0.2 rounded bg-amber-100 border border-amber-300 text-amber-950 font-bold text-[10px]">
                              POSTPONED · {m?.carryForwardReason || 'Next Day'}
                            </span>
                          )}
                          {!qr.isPunched && (
                            <span className="font-mono-num font-bold text-red-700">
                              Unpunched: {qr.plannedBags.toLocaleString()} b
                            </span>
                          )}
                          {qr.isPunched && cutBags > 0 && (
                            <span className="font-mono-num font-bold text-amber-800">
                              Billing Cut: −{cutBags.toLocaleString()} b
                            </span>
                          )}
                        </div>
                        <div className="flex items-center gap-1.5">
                          {cfReassignId === qr.demandId && onReassignHoldVehicle ? (
                            <form
                              onSubmit={(e) => {
                                e.preventDefault();
                                const clean = cfReassignVeh.trim().toUpperCase().replace(/\s+/g, '');
                                if (!clean) return;
                                onReassignHoldVehicle(qr.demandId, clean);
                                setCfReassignId(null);
                                setCfReassignVeh('');
                              }}
                              className="inline-flex items-center gap-1"
                            >
                              <input
                                type="text"
                                autoFocus
                                value={cfReassignVeh}
                                onChange={(e) => setCfReassignVeh(e.target.value.toUpperCase())}
                                placeholder="Real Gaadi No"
                                className="w-28 px-1.5 py-0.5 border border-emerald-500 rounded font-mono-num uppercase bg-white"
                              />
                              <button
                                type="submit"
                                className="px-2 py-0.5 bg-emerald-700 text-white rounded font-semibold"
                              >
                                Assign
                              </button>
                              <button
                                type="button"
                                onClick={() => setCfReassignId(null)}
                                className="text-slate-500 p-0.5"
                              >
                                <X className="w-3 h-3" />
                              </button>
                            </form>
                          ) : (
                            <>
                              {(isHold || isPostponed) && onReassignHoldVehicle && (
                                <button
                                  type="button"
                                  onClick={() => {
                                    setCfReassignId(qr.demandId);
                                    setCfReassignVeh('');
                                  }}
                                  className="px-2 py-0.5 font-semibold text-emerald-900 bg-emerald-50 border border-emerald-300 rounded hover:bg-emerald-100"
                                >
                                  <Truck className="w-3 h-3 inline mr-1" />
                                  Assign Real Gaadi
                                </button>
                              )}
                              {!qr.isPunched && onTogglePostponeDemand && (
                                <button
                                  type="button"
                                  onClick={() =>
                                    onTogglePostponeDemand(
                                      qr.demandId,
                                      isPostponed ? 'ACTIVE' : 'POSTPONED_HOLD',
                                      isPostponed ? undefined : 'Postponed Next Day'
                                    )
                                  }
                                  className="px-2 py-0.5 font-semibold text-amber-900 bg-amber-50 border border-amber-300 rounded hover:bg-amber-100"
                                >
                                  {isPostponed ? 'Resume Active' : 'Postpone'}
                                </button>
                              )}
                              {onLoadDemand && (
                                <button
                                  type="button"
                                  onClick={() => onLoadDemand(qr.demandId)}
                                  className="px-2 py-0.5 font-semibold text-blue-800 bg-blue-50 border border-blue-200 rounded hover:bg-blue-100"
                                >
                                  Open
                                </button>
                              )}
                            </>
                          )}
                        </div>
                      </div>
                    );
                  })}
                </div>
              </div>
            )}
          </div>

          {/* Demand-by-Demand Planning vs Actual Billing Table */}
          <div className="print-bw bg-white border border-slate-200 rounded-lg overflow-x-auto">
            <table className="w-full border-collapse text-xs">
              <thead>
                <tr className="bg-[#1F4E78] text-white">
                  <th className="px-2.5 py-2.5 text-left font-semibold border-r border-white/15">Date / Demand</th>
                  <th className="px-2.5 py-2.5 text-left font-semibold border-r border-white/15">Gaadi / Route</th>
                  <th className="px-2.5 py-2.5 text-left font-semibold border-r border-white/15">SAP OBD</th>
                  <th className="px-2.5 py-2.5 text-right font-semibold border-r border-white/15">Order Qty</th>
                  <th className="px-2.5 py-2.5 text-right font-semibold border-r border-white/15">Planned</th>
                  <th className="px-2.5 py-2.5 text-right font-semibold border-r border-white/15">Actual Billed</th>
                  <th className="px-2.5 py-2.5 text-right font-semibold border-r border-white/15">Variance</th>
                  <th className="px-2.5 py-2.5 text-left font-semibold border-r border-white/15">Variance Reason &amp; Note</th>
                  <th className="px-2.5 py-2.5 text-left font-semibold">Variant Short Details</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200">
                {visibleReportRows.map((r) => {
                  const theme = getDemandColorTheme(r.colorCode);
                  const presetHit = (DAILY_VARIANCE_REASON_PRESETS as readonly string[]).includes(
                    r.varianceReason
                  );
                  return (
                    <tr key={r.demandId} className="hover:bg-slate-50 align-top">
                      <td className="px-2.5 py-2 whitespace-nowrap border-r border-slate-200">
                        <div className="font-mono-num text-[10px] text-slate-500">{r.dateIso}</div>
                        {onLoadDemand ? (
                          <button
                            type="button"
                            onClick={() => onLoadDemand(r.demandId)}
                            className="font-mono-num font-bold text-blue-700 hover:underline"
                          >
                            {r.demandId}
                          </button>
                        ) : (
                          <span className="font-mono-num font-bold text-slate-900">{r.demandId}</span>
                        )}
                      </td>
                      <td className="px-2.5 py-2 whitespace-nowrap border-r border-slate-200">
                        <div className="flex items-center gap-1.5">
                          <span
                            className="px-1.5 py-0.5 rounded text-[10px] font-bold font-mono-num"
                            style={{ backgroundColor: theme.rowFill, color: theme.rowFont }}
                          >
                            {r.colorCode}
                          </span>
                          <span className="font-mono-num font-semibold text-slate-900">{r.vehicleNo}</span>
                        </div>
                        <div className="text-[10px] text-slate-500 mt-0.5">
                          Route {r.route}
                          {r.freightAmount > 0 ? ` · ₹${r.freightAmount.toLocaleString()}` : ''}
                        </div>
                      </td>
                      <td className="px-2.5 py-2 font-mono-num whitespace-nowrap border-r border-slate-200">
                        {r.sapObdNo ? (
                          <CopyableValue value={r.sapObdNo} label="SAP OBD" nowrap />
                        ) : (
                          <span className="text-[11px] font-semibold text-amber-700">OBD Pending</span>
                        )}
                        <div className="text-[10px] text-slate-500">{r.status}</div>
                      </td>
                      <td className="px-2.5 py-2 text-right font-mono-num border-r border-slate-200 whitespace-nowrap">
                        <div className="font-semibold text-slate-900">{r.originalOrderBags} b</div>
                        <div className="text-[10px] text-slate-500">{r.originalOrderMt.toFixed(2)} MT</div>
                      </td>
                      <td className="px-2.5 py-2 text-right font-mono-num border-r border-slate-200 whitespace-nowrap">
                        <div className="font-semibold text-blue-800">{r.plannedBags} b</div>
                        <div className="text-[10px] text-slate-500">{r.plannedMt.toFixed(2)} MT</div>
                      </td>
                      <td className="px-2.5 py-2 text-right font-mono-num border-r border-slate-200 whitespace-nowrap">
                        <div
                          className={`font-bold ${
                            r.actualBilledBags > 0 ? 'text-emerald-700' : 'text-amber-700'
                          }`}
                        >
                          {r.actualBilledBags} b
                        </div>
                        <div className="text-[10px] text-slate-500">
                          {r.actualBilledMt.toFixed(2)} MT
                          {r.kantaNetMt > 0 ? ` · K:${r.kantaNetMt.toFixed(2)}T` : ''}
                        </div>
                      </td>
                      <td
                        className={`px-2.5 py-2 text-right font-mono-num font-bold border-r border-slate-200 whitespace-nowrap ${
                          r.varianceBags < 0
                            ? 'text-red-700'
                            : r.varianceBags > 0
                            ? 'text-blue-700'
                            : 'text-emerald-700'
                        }`}
                      >
                        <div>
                          {r.varianceBags > 0 ? `+${r.varianceBags}` : r.varianceBags} b
                        </div>
                        <div className="text-[10px] font-normal">
                          {r.varianceMt > 0 ? `+${r.varianceMt.toFixed(2)}` : r.varianceMt.toFixed(2)} MT
                        </div>
                      </td>
                      <td className="px-2.5 py-2 border-r border-slate-200 min-w-[220px]">
                        {onUpdateLogisticsMeta ? (
                          <div className="space-y-1">
                            <select
                              aria-label={`Variance reason for ${r.demandId}`}
                              value={presetHit ? r.varianceReason : 'CUSTOM'}
                              onChange={(e) => {
                                const val = e.target.value;
                                onUpdateLogisticsMeta(r.demandId, {
                                  varianceReason: val === 'CUSTOM' ? r.varianceReason : val,
                                });
                              }}
                              className="w-full px-2 py-1 text-[11px] font-semibold border border-slate-300 rounded bg-white text-slate-800"
                            >
                              {DAILY_VARIANCE_REASON_PRESETS.map((p) => (
                                <option key={p} value={p}>
                                  {p}
                                </option>
                              ))}
                              {!presetHit && <option value="CUSTOM">{r.varianceReason}</option>}
                            </select>
                            <input
                              type="text"
                              value={r.varianceNote}
                              onChange={(e) =>
                                onUpdateLogisticsMeta(r.demandId, { varianceNote: e.target.value })
                              }
                              placeholder="Optional remark / party or SKU short note..."
                              className="w-full px-2 py-1 text-[11px] border border-slate-200 rounded bg-amber-50/40 text-slate-700"
                            />
                          </div>
                        ) : (
                          <div>
                            <div className="font-semibold text-slate-800">{r.varianceReason}</div>
                            {r.varianceNote && (
                              <div className="text-[10px] text-slate-500">{r.varianceNote}</div>
                            )}
                          </div>
                        )}
                      </td>
                      <td className="px-2.5 py-2 min-w-[190px]">
                        {r.variantShortItems.length === 0 ? (
                          <span className="inline-flex items-center gap-1 text-[11px] font-semibold text-emerald-700">
                            <CheckCircle2 className="w-3 h-3" />
                            No Variant Short
                          </span>
                        ) : (
                          <div className="space-y-1">
                            {r.variantShortItems.map((vs) => (
                              <div
                                key={vs.materialCode}
                                className="px-2 py-1 rounded bg-red-50 border border-red-200 text-[10px] text-red-950 flex items-center justify-between gap-2"
                              >
                                <span className="truncate font-medium">
                                  <span className="font-mono-num font-bold">{vs.materialCode}</span> ·{' '}
                                  {vs.productDescription}
                                </span>
                                <span className="font-mono-num font-bold text-red-700 whitespace-nowrap">
                                  −{vs.shortBags}b
                                </span>
                              </div>
                            ))}
                          </div>
                        )}
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>

          {/* Daily SKU-Level Variant Short Summary */}
          {planVsBilling.skuShorts.length > 0 && (
            <div className="print-bw bg-white border border-slate-200 rounded-lg overflow-hidden">
              <div className="px-4 py-2.5 bg-slate-50 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2">
                <h2 className="text-xs font-semibold uppercase tracking-wide text-slate-800 flex items-center gap-1.5">
                  <AlertTriangle className="w-3.5 h-3.5 text-amber-600" />
                  Daily SKU-Wise Variant Short &amp; Billed Summary ({planVsBilling.skuShorts.length} SKUs)
                </h2>
                <span className="text-[11px] text-slate-500">
                  Shows Demand cuts (Order vs Planned) + Live FG Stock balance per variant
                </span>
              </div>
              <div className="overflow-x-auto max-h-[300px]">
                <table className="w-full border-collapse text-xs">
                  <thead className="sticky top-0 bg-slate-100 text-slate-700 border-b border-slate-200">
                    <tr>
                      <th className="px-3 py-2 text-left font-semibold">Material Code</th>
                      <th className="px-3 py-2 text-left font-semibold">Product Description</th>
                      <th className="px-3 py-2 text-right font-semibold">Demands</th>
                      <th className="px-3 py-2 text-right font-semibold">Order Qty</th>
                      <th className="px-3 py-2 text-right font-semibold">Planned</th>
                      <th className="px-3 py-2 text-right font-semibold">Actual Billed</th>
                      <th className="px-3 py-2 text-right font-semibold">Cut / Short</th>
                      <th className="px-3 py-2 text-right font-semibold">FG Bal</th>
                      <th className="px-3 py-2 text-left font-semibold">Status</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-200">
                    {planVsBilling.skuShorts.map((s) => {
                      const isShortRow = s.shortVsOrderBags > 0 || (fgStock.length > 0 && s.fgAvailable < 0);
                      return (
                        <tr key={s.materialCode} className={isShortRow ? 'bg-red-50/50' : 'hover:bg-slate-50'}>
                          <td className="px-3 py-1.5 font-mono-num font-semibold text-slate-900 whitespace-nowrap">
                            {s.materialCode}
                          </td>
                          <td className="px-3 py-1.5 text-slate-800">{s.productDescription}</td>
                          <td className="px-3 py-1.5 text-right font-mono-num text-slate-600">
                            {s.demandsCount}
                          </td>
                          <td className="px-3 py-1.5 text-right font-mono-num font-semibold">
                            {s.originalOrderBags.toLocaleString()}
                          </td>
                          <td className="px-3 py-1.5 text-right font-mono-num text-blue-800 font-semibold">
                            {s.plannedBags.toLocaleString()}
                          </td>
                          <td className="px-3 py-1.5 text-right font-mono-num text-emerald-700 font-bold">
                            {s.actualBilledBags.toLocaleString()}
                          </td>
                          <td
                            className={`px-3 py-1.5 text-right font-mono-num font-bold ${
                              s.shortVsOrderBags > 0 ? 'text-red-700' : 'text-slate-400'
                            }`}
                          >
                            {s.shortVsOrderBags > 0 ? `−${s.shortVsOrderBags}` : '0'}
                          </td>
                          <td
                            className={`px-3 py-1.5 text-right font-mono-num font-semibold ${
                              fgStock.length > 0 && s.fgAvailable < 0 ? 'text-red-700' : 'text-slate-600'
                            }`}
                          >
                            {fgStock.length > 0 ? s.fgAvailable.toLocaleString() : '—'}
                          </td>
                          <td
                            className={`px-3 py-1.5 font-semibold whitespace-nowrap ${
                              isShortRow ? 'text-red-700' : 'text-emerald-700'
                            }`}
                          >
                            {s.statusLabel}
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            </div>
          )}
        </div>
      ) : (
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
      )}
    </div>
  );
});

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

export const ProductTallyView: React.FC<ProductTallyViewProps> = React.memo(({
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
            title="Print B&W [Ctrl+P]"
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md transition-colors whitespace-nowrap"
          >
            <Printer className="w-3.5 h-3.5" />
            <span>Print B&amp;W</span>
            <kbd className="hidden sm:inline-block px-1 text-[10px] font-mono-num opacity-70 bg-slate-100 border border-slate-300 rounded">
              Ctrl+P
            </kbd>
          </button>
          <button
            type="button"
            onClick={onExportTallyExcel}
            title="Export Product Tally .xlsx [Ctrl+Alt+E]"
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-white bg-rose-700 hover:bg-rose-800 rounded-md transition-colors whitespace-nowrap"
          >
            <FileSpreadsheet className="w-3.5 h-3.5" />
            <span>Export Tally .xlsx</span>
            <kbd className="hidden sm:inline-block px-1 text-[10px] font-mono-num bg-rose-800 text-rose-100 border border-rose-500 rounded">
              Ctrl+Alt+E
            </kbd>
          </button>
          <button
            type="button"
            onClick={onExportWorkbook}
            title="Export Full Workbook [Alt+E]"
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md transition-colors whitespace-nowrap"
          >
            <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-700" />
            <span>Full Workbook</span>
            <kbd className="hidden sm:inline-block px-1 text-[10px] font-mono-num opacity-70 bg-slate-100 border border-slate-300 rounded">
              Alt+E
            </kbd>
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
});

/* =========================================================
   10. REMAINING OPEN BALANCE (Remaining_Open_Balance)
   ========================================================= */
interface RemainingBalanceViewProps {
  rows: RemainingBalanceRow[];
  cleanedData?: CleanedOrderRow[];
  onDeductArchived: () => void;
  onQuickAddSkippedTokens?: (tokens: string[]) => void;
  onOpenSkippedDrawer?: () => void;
  activeVehicleLabel?: string;
}

export const RemainingBalanceView: React.FC<RemainingBalanceViewProps> = React.memo(({
  rows,
  cleanedData = [],
  onDeductArchived,
  onQuickAddSkippedTokens,
  onOpenSkippedDrawer,
  activeVehicleLabel,
}) => {
  const [filterAlert, setFilterAlert] = useState<'ALL' | RemainingBalanceRow['alert']>('ALL');
  const [ageFilter, setAgeFilter] = useState<'ALL' | 'FRESH' | 'AGING' | 'URGENT'>('ALL');
  const [search, setSearch] = useState('');
  const deferredSearch = useDeferredValue(search);
  const [remPage, setRemPage] = useState(1);
  const [showAllRem, setShowAllRem] = useState(false);
  const [selectedSkipKeys, setSelectedSkipKeys] = useState<Set<string>>(new Set());

  useEffect(() => {
    setRemPage(1);
  }, [filterAlert, ageFilter, deferredSearch]);

  const orderAgeLookup = useMemo(() => {
    const map = new Map<string, number>();
    for (const c of cleanedData) {
      const age = computeOrderAgeDays(c.orderDate);
      if (age === null) continue;
      const key = `${c.drCode.trim().toUpperCase()}||${c.salesOrder.trim().toUpperCase()}||${c.productCode.trim().toUpperCase()}`;
      const prev = map.get(key);
      if (prev === undefined || age > prev) {
        map.set(key, age);
      }
    }
    return map;
  }, [cleanedData]);

  const getRowAgeDays = (r: RemainingBalanceRow): number | null => {
    const key = `${r.drCode.trim().toUpperCase()}||${r.salesOrder.trim().toUpperCase()}||${r.materialCode.trim().toUpperCase()}`;
    return orderAgeLookup.get(key) ?? null;
  };

  const counts = useMemo(() => {
    let over = 0;
    let full = 0;
    let avail = 0;
    let fresh = 0;
    let aging = 0;
    let urgent = 0;
    for (const r of rows) {
      if (r.alert === 'OVER PLANNED!') over += 1;
      else if (r.alert === 'FULLY PLANNED') full += 1;
      else avail += 1;
      const key = `${r.drCode.trim().toUpperCase()}||${r.salesOrder.trim().toUpperCase()}||${r.materialCode.trim().toUpperCase()}`;
      const age = orderAgeLookup.get(key);
      if (age !== undefined) {
        if (age <= 1) fresh += 1;
        else if (age <= 3) aging += 1;
        else urgent += 1;
      }
    }
    return { over, full, avail, fresh, aging, urgent };
  }, [rows, orderAgeLookup]);

  const filtered = useMemo(() => {
    const q = deferredSearch.trim().toLowerCase();
    return rows.filter((r) => {
      if (filterAlert !== 'ALL' && r.alert !== filterAlert) return false;
      if (ageFilter !== 'ALL') {
        const key = `${r.drCode.trim().toUpperCase()}||${r.salesOrder.trim().toUpperCase()}||${r.materialCode.trim().toUpperCase()}`;
        const age = orderAgeLookup.get(key);
        if (age === undefined) return false;
        if (ageFilter === 'FRESH' && age > 1) return false;
        if (ageFilter === 'AGING' && (age < 2 || age > 3)) return false;
        if (ageFilter === 'URGENT' && age < 4) return false;
      }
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
  }, [rows, filterAlert, ageFilter, orderAgeLookup, deferredSearch]);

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

          {(counts.fresh > 0 || counts.aging > 0 || counts.urgent > 0) && (
            <div className="flex items-center gap-1 p-1 bg-slate-100 rounded-md text-[11px]">
              <button
                type="button"
                onClick={() => setAgeFilter('ALL')}
                className={`px-2 py-0.5 font-semibold rounded transition-colors ${
                  ageFilter === 'ALL'
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                All Age
              </button>
              <button
                type="button"
                onClick={() => setAgeFilter((v) => (v === 'FRESH' ? 'ALL' : 'FRESH'))}
                className={`px-2 py-0.5 font-semibold rounded transition-colors ${
                  ageFilter === 'FRESH'
                    ? 'bg-emerald-700 text-white'
                    : 'bg-emerald-50 text-emerald-800 hover:bg-emerald-100'
                }`}
              >
                0–1d Fresh ({counts.fresh})
              </button>
              <button
                type="button"
                onClick={() => setAgeFilter((v) => (v === 'AGING' ? 'ALL' : 'AGING'))}
                className={`px-2 py-0.5 font-semibold rounded transition-colors ${
                  ageFilter === 'AGING'
                    ? 'bg-amber-600 text-white'
                    : 'bg-amber-50 text-amber-900 hover:bg-amber-100'
                }`}
              >
                2–3d Aging ({counts.aging})
              </button>
              <button
                type="button"
                onClick={() => setAgeFilter((v) => (v === 'URGENT' ? 'ALL' : 'URGENT'))}
                className={`px-2 py-0.5 font-semibold rounded transition-colors ${
                  ageFilter === 'URGENT'
                    ? 'bg-red-700 text-white'
                    : 'bg-red-50 text-red-800 hover:bg-red-100'
                }`}
              >
                4+d Urgent ({counts.urgent})
              </button>
            </div>
          )}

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

          {onOpenSkippedDrawer && (
            <button
              type="button"
              onClick={onOpenSkippedDrawer}
              title="Open Fast Skipped Orders Drawer [Ctrl+Alt+S]"
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-amber-900 bg-amber-50 border border-amber-300 hover:bg-amber-100 rounded-md transition-colors whitespace-nowrap"
            >
              <Plus className="w-3.5 h-3.5" />
              <span>Fast Skipped Drawer</span>
              <kbd className="hidden sm:inline-block px-1 text-[10px] font-mono-num bg-white border border-amber-200 rounded">
                Ctrl+Alt+S
              </kbd>
            </button>
          )}

          {onQuickAddSkippedTokens && selectedSkipKeys.size > 0 && (
            <button
              type="button"
              onClick={() => {
                const tokens = Array.from(
                  new Set(
                    filtered
                      .filter((r) =>
                        selectedSkipKeys.has(`${r.drCode}_${r.salesOrder}_${r.materialCode}_${r.sr}`)
                      )
                      .map((r) => r.salesOrder || r.drCode)
                      .filter(Boolean)
                  )
                );
                if (tokens.length > 0) {
                  onQuickAddSkippedTokens(tokens);
                  setSelectedSkipKeys(new Set());
                }
              }}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-emerald-700 hover:bg-emerald-800 rounded-md transition-colors whitespace-nowrap"
            >
              <Plus className="w-3.5 h-3.5" />
              Add Selected ({selectedSkipKeys.size}) {activeVehicleLabel ? `→ ${activeVehicleLabel}` : 'to Demand'}
            </button>
          )}

          <button
            type="button"
            onClick={onDeductArchived}
            title="Deduct Archived Qty from Pending Orders [Alt+D]"
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md transition-colors whitespace-nowrap"
          >
            <MinusCircle className="w-3.5 h-3.5" />
            <span>6. Deduct Archived Qty</span>
            <kbd className="hidden sm:inline-block px-1 text-[10px] font-mono-num opacity-70 bg-slate-100 border border-slate-300 rounded">
              Alt+D
            </kbd>
          </button>
        </div>
      </div>

      <div className="print-bw bg-white border border-slate-200 rounded-lg overflow-x-auto">
        <table className="w-full border-collapse text-xs">
          <thead>
            <tr className="bg-[#1F4E78] text-white">
              {onQuickAddSkippedTokens && (
                <th className="no-print px-2 py-2.5 text-center border-r border-white/15 w-8">
                  <input
                    type="checkbox"
                    aria-label="Select all available rows"
                    checked={
                      renderedFiltered.some((r) => r.alert === 'BALANCE AVAILABLE') &&
                      renderedFiltered
                        .filter((r) => r.alert === 'BALANCE AVAILABLE')
                        .every((r) =>
                          selectedSkipKeys.has(`${r.drCode}_${r.salesOrder}_${r.materialCode}_${r.sr}`)
                        )
                    }
                    onChange={(e) => {
                      if (e.target.checked) {
                        setSelectedSkipKeys(
                          new Set(
                            renderedFiltered
                              .filter((r) => r.alert === 'BALANCE AVAILABLE')
                              .map((r) => `${r.drCode}_${r.salesOrder}_${r.materialCode}_${r.sr}`)
                          )
                        );
                      } else {
                        setSelectedSkipKeys(new Set());
                      }
                    }}
                    className="rounded border-white/40"
                  />
                </th>
              )}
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
              <th className="px-2.5 py-2.5 text-left font-semibold min-w-[150px]">Alert / Action</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-200">
            {renderedFiltered.map((row) => {
              const isOver = row.alert === 'OVER PLANNED!';
              const isAvail = row.alert === 'BALANCE AVAILABLE';
              const rowKey = `${row.drCode}_${row.salesOrder}_${row.materialCode}_${row.sr}`;
              return (
                <tr
                  key={rowKey}
                  className={isOver ? 'bg-red-100/80 text-red-950' : 'hover:bg-slate-50'}
                >
                  {onQuickAddSkippedTokens && (
                    <td className="no-print px-2 py-2 text-center">
                      {isAvail && (
                        <input
                          type="checkbox"
                          checked={selectedSkipKeys.has(rowKey)}
                          onChange={() => {
                            setSelectedSkipKeys((prev) => {
                              const next = new Set(prev);
                              if (next.has(rowKey)) next.delete(rowKey);
                              else next.add(rowKey);
                              return next;
                            });
                          }}
                          className="rounded border-slate-300 text-blue-700"
                        />
                      )}
                    </td>
                  )}
                  <td className="px-2.5 py-2 text-center font-mono-num">{row.sr}</td>
                  <td className="px-2.5 py-2 text-center font-mono-num">{row.route || '—'}</td>
                  <td className="px-2.5 py-2 font-mono-num font-medium whitespace-nowrap">
                    <CopyableValue value={row.drCode} label="DR Code" nowrap />
                  </td>
                  <td className="px-2.5 py-2 font-mono-num whitespace-nowrap">
                    <CopyableValue value={row.salesOrder} label="Sales Order" iconAlwaysVisible nowrap className="font-semibold" />
                  </td>
                  <td className="px-2.5 py-2">
                    <div className="flex flex-wrap items-center gap-1.5">
                      <CopyableValue value={row.partyName} label="Party Name" />
                      {(() => {
                        const age = getRowAgeDays(row);
                        if (age === null) return null;
                        return (
                          <span
                            className={`px-1.5 py-0.5 rounded text-[10px] font-mono-num font-bold ${
                              age >= 4
                                ? 'bg-red-100 text-red-800 border border-red-200'
                                : age >= 2
                                ? 'bg-amber-100 text-amber-900 border border-amber-200'
                                : 'bg-emerald-100 text-emerald-800 border border-emerald-200'
                            }`}
                          >
                            {age}d
                          </span>
                        );
                      })()}
                    </div>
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
                    <div className="inline-flex items-center gap-2">
                      <span>{row.alert}</span>
                      {onQuickAddSkippedTokens && isAvail && (
                        <button
                          type="button"
                          onClick={() => onQuickAddSkippedTokens([row.salesOrder || row.drCode])}
                          title={
                            activeVehicleLabel
                              ? `Add SO ${row.salesOrder || row.drCode} directly to ${activeVehicleLabel}`
                              : 'Queue this skipped order in Quick Input / Active Demand'
                          }
                          className="no-print inline-flex items-center gap-0.5 px-2 py-0.5 text-[10px] font-bold text-white bg-emerald-700 hover:bg-emerald-800 rounded"
                        >
                          <Plus className="w-2.5 h-2.5" />
                          Add
                        </button>
                      )}
                    </div>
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
});

/* =========================================================
   CLEANED DATA / PENDING ORDERS (Cleaned_Data)
   ========================================================= */
interface CleanedDataViewProps {
  rows: CleanedOrderRow[];
  isDemoData: boolean;
  lastFileName?: string;
  pendingDiff?: PendingDiffSummary | null;
  archive?: ArchiveRecord[];
  effectiveFgStock?: FgStockItem[];
  opsConfig?: WorkspaceOpsConfig;
  fgDeductionMode?: FgDeductionMode;
  defaultBagWeightKg?: number;
  onJumpToRoutePlanner?: (route: string) => void;
  onToast?: (tone: ToastNotice['type'], title: string, message?: string) => void;
  onOpenPendingDiff?: () => void;
  onTriggerImport: () => void;
  onDownloadTemplate: () => void;
  onLoadSampleData: () => void;
  onClearCleanedData: () => void;
  onDeductArchived: () => void;
  onManualCleanSalesOrders?: () => void;
  onOpenSapSummary?: (tab: 'routes' | 'summary' | 'mapping') => void;
  onOpenPasteVa05?: () => void;
}

export const CleanedDataView: React.FC<CleanedDataViewProps> = React.memo(({
  rows,
  isDemoData,
  lastFileName = '',
  pendingDiff = null,
  archive = [],
  effectiveFgStock = [],
  opsConfig,
  fgDeductionMode = 'UNPUNCHED',
  defaultBagWeightKg = 50,
  onJumpToRoutePlanner,
  onToast,
  onOpenPendingDiff,
  onTriggerImport,
  onDownloadTemplate,
  onLoadSampleData,
  onClearCleanedData,
  onDeductArchived,
  onManualCleanSalesOrders,
  onOpenSapSummary,
  onOpenPasteVa05,
}) => {
  const [search, setSearch] = useState('');
  const deferredSearch = useDeferredValue(search);
  const [routeSelected, setRouteSelected] = useState('ALL');
  const [overdueOnly, setOverdueOnly] = useState(false);
  const [cleanPage, setCleanPage] = useState(1);
  const [showAllClean, setShowAllClean] = useState(false);

  useEffect(() => {
    setCleanPage(1);
  }, [routeSelected, deferredSearch, overdueOnly]);

  const overdue3PlusCount = useMemo(
    () =>
      rows.filter((r) => {
        if ((Number(r.openQuantity) || 0) <= 0) return false;
        const age = computeOrderAgeDays(r.orderDate);
        return age !== null && age >= 3;
      }).length,
    [rows]
  );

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
      if (overdueOnly) {
        const age = computeOrderAgeDays(r.orderDate);
        if ((Number(r.openQuantity) || 0) <= 0 || age === null || age < 3) return false;
      }
      if (!q) return true;
      return (
        r.salesOrder.toLowerCase().includes(q) ||
        (r.orderDate || '').toLowerCase().includes(q) ||
        formatDisplayDate(r.orderDate || '').toLowerCase().includes(q) ||
        r.drCode.toLowerCase().includes(q) ||
        r.agency.toLowerCase().includes(q) ||
        r.partyName.toLowerCase().includes(q) ||
        r.productCode.toLowerCase().includes(q) ||
        r.productDescription.toLowerCase().includes(q) ||
        (r.lineItemNo || '').toLowerCase().includes(q) ||
        (r.distributionChannel || '').toLowerCase().includes(q) ||
        (r.plantCode || '').toLowerCase().includes(q) ||
        (r.posCode || '').toLowerCase().includes(q) ||
        (r.channel || '').toLowerCase().includes(q)
      );
    });
  }, [rows, deferredSearch, routeSelected, overdueOnly]);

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

  const hasCreditColumns = useMemo(
    () =>
      rows.some(
        (r) =>
          Boolean(r.creditBlock?.trim()) ||
          (Number(r.overdueDays) || 0) > 0 ||
          (Number(r.overdueAmount) || 0) > 0
      ),
    [rows]
  );

  const creditAlertCount = useMemo(
    () =>
      filtered.filter(
        (r) =>
          Boolean(r.creditBlock?.trim()) ||
          (Number(r.overdueDays) || 0) > 0 ||
          (Number(r.overdueAmount) || 0) > 0
      ).length,
    [filtered]
  );

  const missingRouteCount = useMemo(
    () => rows.filter((r) => (r.route || '').trim() === '#').length,
    [rows]
  );

  return (
    <div className="space-y-4">
      <div className="no-print bg-white border border-slate-200 rounded-lg px-4 py-3 flex flex-wrap items-center justify-between gap-3">
        <div>
          <h1 className="text-base font-semibold text-slate-900">
            Cleaned Data — SAP Pending Orders
          </h1>
          <div className="flex flex-wrap items-center gap-2 text-xs text-slate-500 mt-0.5">
            <span>
              {filtered.length} rows shown · Open Quantity total: <strong className="font-mono-num text-slate-800">{totalOpen.toLocaleString()}</strong>
              {creditAlertCount > 0 ? ` · ${creditAlertCount} Credit/Overdue Alert(s)` : ''}
            </span>
            {lastFileName && (
              <span className="px-1.5 py-0.5 rounded bg-slate-100 text-slate-700 font-mono-num text-[10px]">
                File: {lastFileName}
              </span>
            )}
            {pendingDiff && (pendingDiff.addedCount > 0 || pendingDiff.removedCount > 0 || pendingDiff.changedCount > 0) && (
              <button
                type="button"
                onClick={onOpenPendingDiff}
                className="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-blue-50 border border-blue-200 hover:bg-blue-100 text-[10px] font-semibold text-blue-900"
                title="View newly added & closed SAP orders from last file sync"
              >
                <span className="text-emerald-700">+{pendingDiff.addedCount} new (+{pendingDiff.addedQty.toLocaleString()})</span>
                <span>·</span>
                <span className="text-rose-700">-{pendingDiff.removedCount} closed (-{pendingDiff.removedQty.toLocaleString()})</span>
              </button>
            )}
          </div>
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

          {overdue3PlusCount > 0 && (
            <button
              type="button"
              onClick={() => setOverdueOnly((v) => !v)}
              className={`inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-semibold rounded-md border transition-colors whitespace-nowrap ${
                overdueOnly
                  ? 'bg-red-700 text-white border-red-700'
                  : 'bg-amber-50 text-amber-950 border-amber-300 hover:bg-amber-100'
              }`}
              title="Filter pending sales orders older than 3+ days"
            >
              <Clock className="w-3.5 h-3.5" />
              3+d Overdue ({overdue3PlusCount})
            </button>
          )}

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
              const hdr = ['Sales Order', 'SO Date', 'Dist. Chl', 'Plant', 'Sold-to Party (DR)', 'Sold to Party Name', 'Route', 'Agency', 'Product', 'Item #', 'Product Description', 'Open Quantity', 'Channel / POS'].join('\t');
              const body = filtered
                .map((r) =>
                  [r.salesOrder, r.orderDate ? formatDisplayDate(r.orderDate) : '', r.distributionChannel || '', r.plantCode || '', r.drCode, r.partyName, r.route, r.agency, r.productCode, r.lineItemNo || '', r.productDescription, r.openQuantity, formatDispatchChannelLabel(r.channel, r.posCode)].join('\t')
                )
                .join('\n');
              return `${hdr}\n${body}`;
            }}
            label="Copy Table"
            copiedLabel="Copied"
            toastLabel="Pending Orders Table (TSV)"
            disabled={filtered.length === 0}
          />

          {onOpenPasteVa05 && (
            <button
              type="button"
              onClick={onOpenPasteVa05}
              title="SAP VA05 ya Excel se 1-20 nayi rows Ctrl+C karke seedhe paste & merge karein (bina poori file re-upload kiye)"
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-blue-900 bg-blue-50 border border-blue-300 hover:bg-blue-100 rounded-md transition-colors whitespace-nowrap"
            >
              <ClipboardPaste className="w-3.5 h-3.5 text-blue-700" />
              Paste VA05 Rows
            </button>
          )}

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
            title="Deduct Archived Qty [Alt+D]"
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md transition-colors whitespace-nowrap"
          >
            <MinusCircle className="w-3.5 h-3.5" />
            <span>Deduct Archived</span>
            <kbd className="px-1 text-[10px] font-mono-num bg-slate-100 border border-slate-300 rounded">
              Alt+D
            </kbd>
          </button>

          {onManualCleanSalesOrders && rows.length > 0 && (
            <button
              type="button"
              onClick={onManualCleanSalesOrders}
              title="Manual Sale Order Clean: 0 qty / junk rows hatayein, duplicate partial SO clean karein, aur route/date normalize karein"
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-teal-900 bg-teal-50 border border-teal-300 hover:bg-teal-100 rounded-md transition-colors whitespace-nowrap"
            >
              <Sparkles className="w-3.5 h-3.5 text-teal-700" />
              <span>Sale Order Clean</span>
            </button>
          )}

          {onOpenSapSummary && (
            <>
              {rows.length > 0 && missingRouteCount > 0 && (
                <button
                  type="button"
                  onClick={() => onOpenSapSummary('routes')}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-amber-950 bg-amber-100 border border-amber-400 hover:bg-amber-200 rounded-md transition-colors whitespace-nowrap"
                >
                  <Pencil className="w-3.5 h-3.5" />
                  Fix {missingRouteCount} Route(s) (#)
                </button>
              )}
              {rows.length > 0 && (
                <button
                  type="button"
                  onClick={() => onOpenSapSummary('summary')}
                  title="View Nestle Route & OpenMarket (03) Summary Report + Export"
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-emerald-900 bg-emerald-50 border border-emerald-300 hover:bg-emerald-100 rounded-md transition-colors whitespace-nowrap"
                >
                  <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-700" />
                  Summary Report
                </button>
              )}
              <button
                type="button"
                onClick={() => onOpenSapSummary('mapping')}
                title="SAP Column Mapping & Partial-Dispatch Duplicate Rule"
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-slate-700 bg-slate-50 border border-slate-300 hover:bg-slate-100 rounded-md transition-colors whitespace-nowrap"
              >
                <SlidersHorizontal className="w-3.5 h-3.5 text-slate-600" />
                Col Map / Rules
              </button>
            </>
          )}

          <button
            type="button"
            onClick={onTriggerImport}
            title="Import Pending File [Alt+I]"
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md transition-colors whitespace-nowrap"
          >
            <Upload className="w-3.5 h-3.5" />
            <span>11. Import File</span>
            <kbd className="px-1 text-[10px] font-mono-num bg-blue-900/50 border border-blue-400/50 text-white rounded">
              Alt+I
            </kbd>
          </button>
        </div>
      </div>

      {rows.length > 0 && opsConfig && (
        <PendingOrderSummaryPanel
          allRows={rows}
          filteredRows={filtered}
          isFiltered={
            filtered.length !== rows.length ||
            routeSelected !== 'ALL' ||
            overdueOnly ||
            deferredSearch.trim() !== ''
          }
          archive={archive}
          effectiveFgStock={effectiveFgStock}
          opsConfig={opsConfig}
          fgDeductionMode={fgDeductionMode}
          defaultBagWeightKg={defaultBagWeightKg}
          onSelectRouteFilter={(rt) => setRouteSelected((cur) => (cur === rt ? 'ALL' : rt))}
          onJumpToRoutePlanner={onJumpToRoutePlanner}
          onToast={onToast}
        />
      )}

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
              title="Import Pending File [Alt+I]"
              className="inline-flex items-center gap-1.5 px-4 py-2 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md transition-colors whitespace-nowrap"
            >
              <Upload className="w-3.5 h-3.5" />
              <span>11. Import Pending File</span>
              <kbd className="px-1 text-[10px] font-mono-num bg-blue-900/50 border border-blue-400/50 text-white rounded">
                Alt+I
              </kbd>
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
                <th className="px-2.5 py-2.5 text-center font-semibold border-r border-white/15 whitespace-nowrap">SO Date</th>
                <th className="px-2.5 py-2.5 text-center font-semibold border-r border-white/15 whitespace-nowrap">Dist. Chl</th>
                <th className="px-2.5 py-2.5 text-center font-semibold border-r border-white/15 whitespace-nowrap">Plant</th>
                <th className="px-3 py-2.5 text-left font-semibold border-r border-white/15 min-w-[110px] whitespace-nowrap">Sold-to Party (DR)</th>
                <th className="px-3 py-2.5 text-left font-semibold border-r border-white/15 min-w-[215px]">Sold to Party Name</th>
                <th className="px-3 py-2.5 text-center font-semibold border-r border-white/15 whitespace-nowrap">Route</th>
                <th className="px-3 py-2.5 text-center font-semibold border-r border-white/15 whitespace-nowrap">Agency</th>
                <th className="px-3 py-2.5 text-left font-semibold border-r border-white/15 min-w-[115px] whitespace-nowrap">Product</th>
                <th className="px-2 py-2.5 text-center font-semibold border-r border-white/15 whitespace-nowrap">Item #</th>
                <th className="px-3 py-2.5 text-left font-semibold border-r border-white/15 min-w-[195px]">Product Description</th>
                <th className="px-3 py-2.5 text-right font-semibold border-r border-white/15 whitespace-nowrap">Open Quantity</th>
                <th className="px-3 py-2.5 text-left font-semibold min-w-[125px] whitespace-nowrap">Channel / POS</th>
                {hasCreditColumns && (
                  <th className="px-3 py-2.5 text-left font-semibold min-w-[150px] whitespace-nowrap">Credit / Overdue</th>
                )}
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-200">
              {renderedCleanRows.map((row, idx) => {
                const rowNumber = showAllClean
                  ? idx + 1
                  : (safeCleanPage - 1) * CLEAN_PAGE_SIZE + idx + 1;
                const hasCreditFlag =
                  Boolean(row.creditBlock?.trim()) ||
                  (Number(row.overdueDays) || 0) > 0 ||
                  (Number(row.overdueAmount) || 0) > 0;
                return (
                <tr
                  key={row.id}
                  className={
                    row.openQuantity <= 0
                      ? 'bg-slate-50 text-slate-400'
                      : hasCreditFlag
                      ? 'bg-red-50/40 hover:bg-red-50/70'
                      : 'hover:bg-slate-50'
                  }
                >
                  <td className="px-3 py-2 text-center font-mono-num text-slate-400">{rowNumber}</td>
                  <td className="px-3 py-2 font-mono-num font-medium whitespace-nowrap">
                    <CopyableValue value={row.salesOrder} label="Sales Order" iconAlwaysVisible nowrap className="font-semibold" />
                  </td>
                  <td className="px-2.5 py-2 text-center font-mono-num text-[11px] font-medium text-slate-700 whitespace-nowrap">
                    <div className="inline-flex items-center gap-1">
                      <span>{row.orderDate ? formatDisplayDate(row.orderDate) : '—'}</span>
                      {(() => {
                        const age = computeOrderAgeDays(row.orderDate);
                        if (age === null || age < 3 || row.openQuantity <= 0) return null;
                        return (
                          <span
                            className={`px-1 py-0.2 rounded text-[9px] font-bold ${
                              age >= 7
                                ? 'bg-red-100 text-red-800 border border-red-300'
                                : 'bg-amber-100 text-amber-900 border border-amber-300'
                            }`}
                          >
                            {age}d
                          </span>
                        );
                      })()}
                    </div>
                  </td>
                  <td className="px-2.5 py-2 text-center font-mono-num text-[11px] font-medium text-slate-700 whitespace-nowrap">
                    {row.distributionChannel || '—'}
                  </td>
                  <td className="px-2.5 py-2 text-center font-mono-num text-[11px] font-semibold text-slate-700 whitespace-nowrap">
                    {row.plantCode || '—'}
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
                  <td className="px-2 py-2 text-center font-mono-num text-[11px] text-slate-700 whitespace-nowrap">
                    {row.lineItemNo ? `#${row.lineItemNo}` : '—'}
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
                  {hasCreditColumns && (
                    <td className="px-3 py-2 whitespace-nowrap text-[11px]">
                      {hasCreditFlag ? (
                        <span className="inline-flex items-center gap-1 px-1.5 py-0.5 rounded bg-red-100 text-red-900 border border-red-300 font-semibold">
                          {row.creditBlock?.trim() || 'Overdue'}
                          {(Number(row.overdueDays) || 0) > 0 ? ` · ${row.overdueDays}d` : ''}
                          {(Number(row.overdueAmount) || 0) > 0
                            ? ` · ₹${Number(row.overdueAmount).toLocaleString()}`
                            : ''}
                        </span>
                      ) : (
                        <span className="text-slate-400">Clear</span>
                      )}
                    </td>
                  )}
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
});
