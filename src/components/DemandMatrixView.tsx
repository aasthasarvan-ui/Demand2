import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  ArrowDown,
  ArrowRightLeft,
  ArrowUp,
  BookmarkPlus,
  Check,
  CheckCircle2,
  ClipboardList,
  Clock,
  Copy,
  Download,
  ExternalLink,
  Factory,
  FileSpreadsheet,
  GitFork,
  Layers,
  List,
  Lock,
  MessageSquareText,
  Pencil,
  Plus,
  Printer,
  QrCode,
  Save,
  Scale,
  ScanLine,
  Send,
  Trash2,
  Truck,
  Undo2,
  Unlock,
  X,
} from 'lucide-react';
import {
  AdjacentRoutePair,
  AgencyRule,
  ArchiveRecord,
  CleanedOrderRow,
  DemandLogisticsMeta,
  DemandMatrixData,
  DockStageId,
  FgDeductionMode,
  FgProductionReceipt,
  FgStockItem,
  MillPipelineBatch,
  OverQtyInfo,
  VariantShortageInfo,
  VehicleDirectoryEntry,
} from '../types/demand';
import { copyTextToClipboard, uniqueNonEmpty } from '../utils/clipboard';
import { getDemandColorTheme } from '../utils/colorEngine';
import {
  buildOrderPlanKey,
  buildPartyTransporterDispatchSummary,
  buildPlannedQtyMap,
  buildSapVl01nGridText,
  buildSapVl01nVbsScript,
  computeMatrixVariantShortages,
  computeMatrixWeightSummary,
  computeOverOpenQtyMap,
  extractAgency,
  formatDispatchChannelLabel,
  formatDisplayDate,
  isArchiveDeducted,
  normalizeSkuKey,
  routeMatches,
} from '../utils/demandEngine';
import {
  buildWhatsAppDispatchSlip,
  buildWhatsAppShareUrl,
  computeElapsedLabel,
  enrichVariantShortagesWithPipeline,
  suggestUnderLoadTopupParties,
} from '../utils/opsEngine';
import {
  computeDemandQrFingerprint,
  generateDemandDownloadQr,
  renderModulesToSvgDataUrl,
} from '../utils/demandQr';
import { CopyableValue, QuickCopyButton } from './CopyableValue';

const TRUCK_CAPACITY_PRESETS = [0, 9, 12, 16, 20, 25, 30];
const DOCK_STAGES: Array<{ id: DockStageId; label: string }> = [
  { id: 'PLANNED', label: '1. Planned' },
  { id: 'GATE_IN', label: '2. Gate In' },
  { id: 'LOADING', label: '3. Loading' },
  { id: 'KANTA', label: '4. Kanta' },
  { id: 'OUT', label: '5. Dispatched Out' },
];

interface DemandMatrixTableProps {
  matrix: DemandMatrixData;
  cleanedData: CleanedOrderRow[];
  archive?: ArchiveRecord[];
  fgStock?: FgStockItem[];
  fgDeductionMode?: FgDeductionMode;
  fgBaselineAt?: string;
  logisticsMeta?: DemandLogisticsMeta;
  defaultBagWeightKg?: number;
  editable?: boolean;
  onQuantityChange?: (rowIndex: number, prodKey: string, newQty: number) => void;
  onSalesOrderChange?: (rowIndex: number, newSo: string) => void;
  onMoveRow?: (rowIndex: number, direction: -1 | 1) => void;
  onDeleteRow?: (rowIndex: number) => void;
  onDeleteColumn?: (prodKey: string) => void;
  selectedRows?: Set<number>;
  onToggleRowSelect?: (rowIndex: number) => void;
  compact?: boolean;
  showUniqueQr?: boolean;
  onOpenQrDownload?: () => void;
}

export const DemandMatrixTable: React.FC<DemandMatrixTableProps> = React.memo(({
  matrix,
  cleanedData,
  archive = [],
  fgStock = [],
  fgDeductionMode = 'UNPUNCHED',
  fgBaselineAt = '',
  logisticsMeta,
  defaultBagWeightKg = 50,
  editable = false,
  onQuantityChange,
  onSalesOrderChange,
  onMoveRow,
  onDeleteRow,
  onDeleteColumn,
  selectedRows,
  onToggleRowSelect,
  compact = false,
  showUniqueQr = false,
  onOpenQrDownload,
}) => {
  const [editingSoRowIdx, setEditingSoRowIdx] = useState<number | null>(null);
  const [editingSoDraft, setEditingSoDraft] = useState('');
  const [inlineQrUrl, setInlineQrUrl] = useState('');

  const [inlineQrError, setInlineQrError] = useState(false);

  useEffect(() => {
    setEditingSoRowIdx(null);
    setEditingSoDraft('');
  }, [matrix.demandId]);

  const qrFingerprint = useMemo(
    () => (matrix.isMultiDemand ? '' : computeDemandQrFingerprint(matrix)),
    [matrix]
  );

  useEffect(() => {
    if (!showUniqueQr || matrix.isMultiDemand) {
      setInlineQrUrl('');
      setInlineQrError(false);
      return;
    }
    let cancelled = false;
    setInlineQrError(false);
    const obd =
      archive.find(
        (r) =>
          r.demandId.trim().toUpperCase() === matrix.demandId.trim().toUpperCase() &&
          r.sapObdNo?.trim()
      )?.sapObdNo || '';
    void generateDemandDownloadQr({
      matrix,
      obdNo: obd,
      logisticsMeta,
    })
      .then((res) => {
        if (cancelled) return;
        const url =
          res.dataUrl ||
          (res.modules.length > 0 ? renderModulesToSvgDataUrl(res.modules, 2) : '');
        setInlineQrUrl(url);
        setInlineQrError(!url && Boolean(res.errorMessage));
      })
      .catch(() => {
        if (!cancelled) {
          setInlineQrUrl('');
          setInlineQrError(true);
        }
      });
    return () => {
      cancelled = true;
    };
  }, [showUniqueQr, matrix, archive, logisticsMeta]);

  const theme = useMemo(() => getDemandColorTheme(matrix.colorCode), [matrix.colorCode]);

  const overQtyMap: Map<string, OverQtyInfo> = useMemo(
    () => computeOverOpenQtyMap(matrix, cleanedData, archive),
    [matrix, cleanedData, archive]
  );

  const variantShortages = useMemo(
    () =>
      computeMatrixVariantShortages({
        matrix,
        fgStock,
        archive,
        fgDeductionMode,
        fgBaselineAt,
        defaultBagWeightKg,
      }),
    [matrix, fgStock, archive, fgDeductionMode, fgBaselineAt, defaultBagWeightKg]
  );

  const shortVariantsOnly = useMemo(
    () => variantShortages.filter((v) => v.isShort),
    [variantShortages]
  );

  const shortageByNormSku = useMemo(() => {
    const m = new Map<string, { avail: number | null; short: number; isShort: boolean }>();
    variantShortages.forEach((v) => {
      m.set(normalizeSkuKey(v.materialCode), {
        avail: v.fgAvailableForDemand,
        short: v.shortageQty,
        isShort: v.isShort,
      });
    });
    return m;
  }, [variantShortages]);

  const weightSummary = useMemo(
    () =>
      computeMatrixWeightSummary(
        matrix,
        defaultBagWeightKg,
        logisticsMeta?.truckCapacityMt || 0
      ),
    [matrix, defaultBagWeightKg, logisticsMeta?.truckCapacityMt]
  );

  const hasGatePassInfo = Boolean(
    logisticsMeta &&
      (logisticsMeta.driverName.trim() ||
        logisticsMeta.driverMobile.trim() ||
        logisticsMeta.transporterName.trim() ||
        logisticsMeta.lrChallanNo.trim())
  );

  const { rowTotals, colTotals, grandTotal, multiSoCount } = useMemo(() => {
    const rTotals: number[] = [];
    const cTotals: number[] = matrix.products.map(() => 0);
    let gTotal = 0;
    let mSo = 0;

    matrix.rows.forEach((row) => {
      if (row.multiSoCount >= 2) mSo += 1;
      let rSum = 0;
      matrix.products.forEach((prod, pIdx) => {
        const val = Number(row.quantities[prod.key]) || 0;
        rSum += val;
        cTotals[pIdx] += val;
      });
      rTotals.push(rSum);
      gTotal += rSum;
    });

    return { rowTotals: rTotals, colTotals: cTotals, grandTotal: gTotal, multiSoCount: mSo };
  }, [matrix]);

  const uniqueMatrixSalesOrders = useMemo(
    () => uniqueNonEmpty(matrix.rows.map((r) => r.salesOrder)),
    [matrix.rows]
  );

  const uniqueMatrixDrCodes = useMemo(
    () => uniqueNonEmpty(matrix.rows.map((r) => r.drCode)),
    [matrix.rows]
  );

  const hasAnyRowRemark = useMemo(
    () =>
      matrix.rows.some(
        (row) =>
          Boolean(row.isManual) ||
          row.multiSoCount >= 2 ||
          Boolean(row.channel && row.channel !== 'STANDARD') ||
          Boolean(row.posCode)
      ),
    [matrix.rows]
  );

  return (
    <div className="print-bw gd-demand-matrix-print bg-white border border-slate-200 rounded-lg overflow-hidden">
      {/* Matrix Header Metadata Band (Exact VBA Rows 1-2) */}
      <div
        className="gd-matrix-meta-bar px-4 py-3 border-b border-slate-200 flex flex-wrap items-center justify-between gap-x-6 gap-y-2 text-xs"
        style={{ backgroundColor: theme.rowFill, color: theme.rowFont }}
      >
        <div className="flex flex-wrap items-center gap-x-4 gap-y-1 font-medium">
          <span className="inline-flex items-center gap-1">
            Vehicle No:{' '}
            <CopyableValue
              value={matrix.vehicleNo}
              label="Vehicle No"
              className="font-mono-num font-bold"
            />
          </span>
          <span aria-hidden="true">·</span>
          <span>
            Route: <strong className="font-mono-num font-bold">{matrix.route || 'ALL'}</strong>
          </span>
          <span aria-hidden="true">·</span>
          <span>
            Date:{' '}
            <strong className="font-mono-num font-bold">
              {formatDisplayDate(matrix.dateTime)}
            </strong>
          </span>
          <span aria-hidden="true">·</span>
          <span>
            Est. Weight:{' '}
            <strong
              className={`font-mono-num font-bold ${
                weightSummary.isOverloaded ? 'text-red-700 underline' : ''
              }`}
            >
              {weightSummary.totalMt.toFixed(2)} MT
              {weightSummary.capacityMt > 0 ? ` / ${weightSummary.capacityMt} MT` : ''}
            </strong>
          </span>
          {(matrix.planChannel || matrix.posCode) && (
            <>
              <span aria-hidden="true">·</span>
              <span>
                Plan:{' '}
                <strong className="font-mono-num font-bold">
                  {formatDispatchChannelLabel(matrix.planChannel, matrix.posCode)}
                </strong>
              </span>
            </>
          )}
        </div>

        <div className="flex flex-wrap items-center gap-x-4 gap-y-1 font-medium">
          <span className="inline-flex items-center gap-1.5">
            <span
              className="inline-block w-3 h-3 rounded-xs border border-black/25 shrink-0 no-print"
              style={{ backgroundColor: theme.headerFill }}
            />
            Colour Code: <strong className="font-mono-num font-bold">{matrix.colorCode}</strong>
          </span>
          <span aria-hidden="true">·</span>
          <span className="inline-flex items-center gap-1">
            Demand ID:{' '}
            <CopyableValue
              value={matrix.demandId}
              label="Demand ID"
              nowrap
              className="font-mono-num font-bold"
            />
          </span>
          {showUniqueQr && !matrix.isMultiDemand && (inlineQrUrl || inlineQrError) && (
            <button
              type="button"
              onClick={onOpenQrDownload}
              title={
                inlineQrError
                  ? `QR Limit exceeded — click to open Demand QR options`
                  : `Unique QR #${qrFingerprint} — Scan karne par yeh exact Demand (.xlsx) turant download ho jayegi`
              }
              className="inline-flex items-center gap-1.5 bg-white border border-slate-300 rounded px-1.5 py-1 text-left shadow-xs hover:border-blue-500 transition-colors"
            >
              {inlineQrUrl ? (
                <img
                  src={inlineQrUrl}
                  alt={`QR ${matrix.demandId}`}
                  className="w-12 h-12 object-contain shrink-0"
                />
              ) : (
                <span className="w-12 h-12 flex items-center justify-center text-[9px] font-bold text-amber-700 bg-amber-50 rounded border border-amber-200 text-center leading-tight px-1">
                  QR Limit
                </span>
              )}
              <span className="leading-tight text-[9px] text-slate-700 font-mono-num">
                <span className="block font-bold text-slate-900">
                  {inlineQrUrl ? 'Scan → .xlsx' : 'QR Options'}
                </span>
                <span className="block text-slate-500">#{qrFingerprint}</span>
              </span>
            </button>
          )}
        </div>
      </div>

      {/* Printable Driver / Transporter / Gate Pass Strip */}
      {hasGatePassInfo && logisticsMeta && (
        <div className="px-4 py-2 bg-slate-50/90 border-b border-slate-200 flex flex-wrap items-center gap-x-5 gap-y-1 text-xs text-slate-800">
          {logisticsMeta.driverName.trim() && (
            <span>
              Driver: <strong className="font-semibold">{logisticsMeta.driverName.trim()}</strong>
            </span>
          )}
          {logisticsMeta.driverMobile.trim() && (
            <span className="inline-flex items-center gap-1">
              Mobile:{' '}
              <CopyableValue
                value={logisticsMeta.driverMobile.trim()}
                label="Driver Mobile"
                className="font-mono-num font-semibold"
              />
            </span>
          )}
          {logisticsMeta.transporterName.trim() && (
            <span>
              Transporter:{' '}
              <strong className="font-semibold">{logisticsMeta.transporterName.trim()}</strong>
            </span>
          )}
          {logisticsMeta.lrChallanNo.trim() && (
            <span className="inline-flex items-center gap-1">
              LR / Gate Pass:{' '}
              <CopyableValue
                value={logisticsMeta.lrChallanNo.trim()}
                label="LR / Gate Pass"
                className="font-mono-num font-semibold"
              />
            </span>
          )}
        </div>
      )}

      {/* Alert Summary Line (only shown when alerts exist) */}
      {(multiSoCount > 0 ||
        overQtyMap.size > 0 ||
        weightSummary.isOverloaded ||
        shortVariantsOnly.length > 0) && (
        <div className="px-4 py-2 bg-slate-50 border-b border-slate-200 space-y-1.5 text-xs">
          <div className="flex flex-wrap items-center gap-4">
            {weightSummary.isOverloaded && (
              <span className="inline-flex items-center gap-1.5 text-red-800 font-semibold">
                <AlertTriangle className="w-3.5 h-3.5 text-red-600 shrink-0" />
                TRUCK OVERLOAD: {weightSummary.totalMt.toFixed(2)} MT exceeds {weightSummary.capacityMt}{' '}
                MT limit by +{weightSummary.overloadMt.toFixed(2)} MT ({weightSummary.utilizationPct}%)
              </span>
            )}
            {multiSoCount > 0 && (
              <span className="inline-flex items-center gap-1.5 text-amber-800 font-medium">
                <AlertTriangle className="w-3.5 h-3.5 text-amber-600 shrink-0" />
                {multiSoCount} row(s) with 2+ Sales Orders — verify SO before SAP punch
              </span>
            )}
            {overQtyMap.size > 0 && (
              <span className="inline-flex items-center gap-1.5 text-red-800 font-medium">
                <AlertTriangle className="w-3.5 h-3.5 text-red-600 shrink-0" />
                {overQtyMap.size} cell(s) exceed Cleaned Data Open Quantity
              </span>
            )}
          </div>
          {shortVariantsOnly.length > 0 && (
            <div className="flex flex-wrap items-center gap-x-4 gap-y-1 text-red-800 font-medium">
              <span className="inline-flex items-center gap-1.5 font-semibold">
                <AlertTriangle className="w-3.5 h-3.5 text-red-600 shrink-0" />
                FG Stock Short Variants ({shortVariantsOnly.length}):
              </span>
              {shortVariantsOnly.map((v) => (
                <span key={v.materialCode} className="font-mono-num">
                  {v.productDescription} ({v.materialCode}): Need {v.demandQty} / FG Avail{' '}
                  {v.fgAvailableForDemand ?? 0}{' '}
                  <strong className="text-red-700">(SHORT −{v.shortageQty})</strong>
                </span>
              ))}
            </div>
          )}
        </div>
      )}

      {/* High-Density Pivot Table */}
      <div className="overflow-x-auto">
        <table className="w-full border-collapse text-xs">
          <thead>
            {/* Row 3: Material Codes */}
            <tr style={{ backgroundColor: theme.rowFill, color: theme.rowFont }}>
              <th
                colSpan={7}
                className="px-2.5 py-1.5 text-right font-semibold border-b border-r border-slate-300/80 whitespace-nowrap"
              >
                Material Code →
              </th>
              {matrix.products.map((prod) => (
                <th
                  key={`mc_${prod.key}`}
                  className="gd-col-sku-code px-2 py-1.5 text-center font-mono-num font-semibold border-b border-r border-slate-300/80 whitespace-nowrap"
                >
                  <div className="inline-flex items-center justify-center gap-1">
                    <CopyableValue
                      value={prod.materialCode}
                      label="Material Code"
                      className="font-mono-num font-semibold"
                    />
                    {editable && onDeleteColumn && (
                      <button
                        type="button"
                        onClick={() => onDeleteColumn(prod.key)}
                        title={`Delete column ${prod.materialCode} (${prod.productDescription})`}
                        aria-label={`Delete column ${prod.materialCode}`}
                        className="no-print p-0.5 rounded hover:bg-red-200/90 text-red-800 transition-colors"
                      >
                        <X className="w-3 h-3" />
                      </button>
                    )}
                  </div>
                </th>
              ))}
              <th className="gd-col-total px-2.5 py-1.5 border-b border-r border-slate-300/80" />
              <th
                className={`gd-col-remark px-2.5 py-1.5 border-b border-slate-300/80 ${
                  hasAnyRowRemark ? '' : 'gd-remark-empty'
                }`}
              />
            </tr>

            {/* Row 4: Column Titles & Product Descriptions */}
            <tr style={{ backgroundColor: theme.headerFill, color: '#ffffff' }}>
              <th className="gd-col-sr px-2 py-2.5 text-center font-semibold border-b border-r border-white/20 min-w-[54px]">
                SR
              </th>
              <th className="gd-col-veh px-2.5 py-2.5 text-left font-semibold border-b border-r border-white/20 min-w-[118px] whitespace-nowrap">
                Vehicle No
              </th>
              <th className="gd-col-route px-2 py-2.5 text-center font-semibold border-b border-r border-white/20 min-w-[68px] whitespace-nowrap">
                Route
              </th>
              <th className="gd-col-ag px-2 py-2.5 text-center font-semibold border-b border-r border-white/20 min-w-[72px] whitespace-nowrap">
                AG No
              </th>
              <th className="gd-col-dr px-2.5 py-2.5 text-left font-semibold border-b border-r border-white/20 min-w-[125px] whitespace-nowrap">
                <div className="inline-flex items-center gap-1.5">
                  <span>DR Code</span>
                  {uniqueMatrixDrCodes.length > 0 && (
                    <button
                      type="button"
                      onClick={() =>
                        void copyTextToClipboard(
                          uniqueMatrixDrCodes.join('\n'),
                          `All DR Codes (${uniqueMatrixDrCodes.length})`
                        )
                      }
                      title={`Copy all ${uniqueMatrixDrCodes.length} unique DR Codes in this demand`}
                      className="no-print p-0.5 rounded bg-white/15 hover:bg-white/30 text-white transition-colors"
                    >
                      <Copy className="w-3 h-3" />
                    </button>
                  )}
                </div>
              </th>
              <th className="gd-col-so px-2.5 py-2.5 text-left font-semibold border-b border-r border-white/20 min-w-[145px] whitespace-nowrap">
                <div className="inline-flex items-center gap-1.5">
                  <span>Sales Order</span>
                  {uniqueMatrixSalesOrders.length > 0 && (
                    <button
                      type="button"
                      onClick={() =>
                        void copyTextToClipboard(
                          uniqueMatrixSalesOrders.join('\n'),
                          `All Sales Orders (${uniqueMatrixSalesOrders.length})`
                        )
                      }
                      title={`Copy all ${uniqueMatrixSalesOrders.length} Sales Orders in this table (1 per line for SAP)`}
                      className="no-print p-0.5 rounded bg-white/15 hover:bg-white/30 text-white transition-colors"
                    >
                      <Copy className="w-3 h-3" />
                    </button>
                  )}
                </div>
              </th>
              <th className="gd-col-party px-2.5 py-2.5 text-left font-semibold border-b border-r border-white/20 min-w-[225px]">
                Farmer / Party Name
              </th>
              {matrix.products.map((prod) => (
                <th
                  key={`pd_${prod.key}`}
                  className="gd-col-sku-desc px-2.5 py-2 text-center font-semibold border-b border-r border-white/20 min-w-[112px] leading-snug whitespace-normal"
                >
                  {prod.productDescription}
                </th>
              ))}
              <th className="gd-col-total px-2.5 py-2.5 text-right font-semibold border-b border-r border-white/20 min-w-[76px] whitespace-nowrap">
                TOTAL
              </th>
              <th
                className={`gd-col-remark px-2.5 py-2.5 text-left font-semibold border-b border-white/20 min-w-[195px] whitespace-nowrap ${
                  hasAnyRowRemark ? '' : 'gd-remark-empty'
                }`}
              >
                SO Alert / Remark
              </th>
            </tr>
          </thead>

          <tbody>
            {matrix.rows.map((row, rIdx) => {
              const isMultiSo = row.multiSoCount >= 2;
              const rowTheme =
                matrix.isMultiDemand && row.colorCode
                  ? getDemandColorTheme(row.colorCode)
                  : theme;
              const rowBg = isMultiSo ? 'rgb(255, 242, 204)' : rowTheme.rowFill;
              const rowColor = isMultiSo ? 'rgb(120, 53, 15)' : rowTheme.rowFont;

              return (
                <tr
                  key={`${row.orderKey}_${rIdx}`}
                  data-demand-row="true"
                  style={{ backgroundColor: rowBg, color: rowColor }}
                  className="border-b border-slate-300/70"
                >
                  <td
                    className={`gd-col-sr px-2 ${
                      compact ? 'py-1.5' : 'py-2'
                    } text-center font-mono-num border-r border-slate-300/70 whitespace-nowrap`}
                  >
                    <div className="inline-flex items-center gap-1">
                      {editable && onToggleRowSelect && matrix.rows.length > 1 && (
                        <input
                          type="checkbox"
                          checked={selectedRows?.has(rIdx) ?? false}
                          onChange={() => onToggleRowSelect(rIdx)}
                          aria-label={`Select row ${rIdx + 1} (${row.partyName}) for truck split`}
                          title="Select row to split onto a new truck"
                          className="no-print w-3.5 h-3.5 rounded border-slate-400 text-blue-700 focus:ring-blue-600 cursor-pointer"
                        />
                      )}
                      <span>{rIdx + 1}</span>
                      {editable && onMoveRow && (
                        <span className="no-print inline-flex items-center gap-0.5 ml-0.5">
                          <button
                            type="button"
                            disabled={rIdx === 0}
                            onClick={() => onMoveRow(rIdx, -1)}
                            title="Move row up in loading sequence"
                            className="p-0.5 rounded hover:bg-black/10 disabled:opacity-25"
                          >
                            <ArrowUp className="w-3 h-3" />
                          </button>
                          <button
                            type="button"
                            disabled={rIdx === matrix.rows.length - 1}
                            onClick={() => onMoveRow(rIdx, 1)}
                            title="Move row down in loading sequence"
                            className="p-0.5 rounded hover:bg-black/10 disabled:opacity-25"
                          >
                            <ArrowDown className="w-3 h-3" />
                          </button>
                          {onDeleteRow && (
                            <button
                              type="button"
                              onClick={() => onDeleteRow(rIdx)}
                              title={`Delete row (${row.partyName})`}
                              aria-label={`Delete row ${rIdx + 1}`}
                              className="p-0.5 rounded hover:bg-red-200/80 text-red-800"
                            >
                              <Trash2 className="w-3 h-3" />
                            </button>
                          )}
                        </span>
                      )}
                    </div>
                  </td>
                  <td className="gd-col-veh px-2.5 py-1.5 font-mono-num font-medium border-r border-slate-300/70 whitespace-nowrap">
                    <CopyableValue value={row.vehicleNo} label="Vehicle No" />
                  </td>
                  <td className="gd-col-route px-2 py-1.5 text-center font-mono-num border-r border-slate-300/70 whitespace-nowrap">
                    {row.route || '—'}
                  </td>
                  <td className="gd-col-ag px-2 py-1.5 text-center font-mono-num font-semibold border-r border-slate-300/70 whitespace-nowrap">
                    <CopyableValue value={row.agNo} label="AG No" />
                  </td>
                  <td className="gd-col-dr px-2.5 py-1.5 font-mono-num border-r border-slate-300/70 whitespace-nowrap">
                    <CopyableValue value={row.drCode} label="DR Code" />
                  </td>
                  <td className="gd-col-so px-2.5 py-1.5 font-mono-num border-r border-slate-300/70 whitespace-nowrap">
                    {editable && onSalesOrderChange && editingSoRowIdx === rIdx ? (
                      <form
                        className="inline-flex items-center gap-1"
                        onSubmit={(e) => {
                          e.preventDefault();
                          onSalesOrderChange(rIdx, editingSoDraft);
                          setEditingSoRowIdx(null);
                        }}
                      >
                        <input
                          type="text"
                          autoFocus
                          value={editingSoDraft}
                          onChange={(e) => setEditingSoDraft(e.target.value.toUpperCase())}
                          onKeyDown={(e) => {
                            if (e.key === 'Escape') {
                              setEditingSoRowIdx(null);
                            }
                          }}
                          placeholder="Sales Order"
                          className="w-28 px-1.5 py-0.5 text-xs font-mono-num uppercase bg-white text-slate-900 border border-blue-500 rounded focus:outline-none focus:ring-1 focus:ring-blue-600"
                        />
                        <button
                          type="submit"
                          title="Save Sales Order"
                          className="p-0.5 rounded bg-blue-700 text-white hover:bg-blue-800"
                        >
                          <Check className="w-3 h-3" />
                        </button>
                        <button
                          type="button"
                          onClick={() => setEditingSoRowIdx(null)}
                          title="Cancel"
                          className="p-0.5 rounded text-slate-600 hover:bg-black/10"
                        >
                          <X className="w-3 h-3" />
                        </button>
                      </form>
                    ) : (
                      <div className="inline-flex items-center gap-1.5">
                        <CopyableValue
                          value={row.salesOrder}
                          label="Sales Order"
                          iconAlwaysVisible
                          className="font-mono-num font-semibold"
                          title={
                            isMultiSo
                              ? `Click to copy SO ${row.salesOrder} (Party has ${row.multiSoCount} SOs: ${row.multiSoList.join(', ')})`
                              : `Click to copy Sales Order: ${row.salesOrder}`
                          }
                        />
                        {editable && onSalesOrderChange && (
                          <button
                            type="button"
                            onClick={() => {
                              setEditingSoRowIdx(rIdx);
                              setEditingSoDraft(row.salesOrder || '');
                            }}
                            title="Edit Sales Order No"
                            aria-label={`Edit Sales Order for ${row.partyName}`}
                            className="no-print p-0.5 rounded text-slate-500 hover:text-blue-800 hover:bg-white/70 transition-colors"
                          >
                            <Pencil className="w-3 h-3" />
                          </button>
                        )}
                      </div>
                    )}
                  </td>
                  <td className="gd-col-party px-2.5 py-1.5 font-medium border-r border-slate-300/70">
                    <CopyableValue value={row.partyName} label="Party Name" />
                  </td>

                  {matrix.products.map((prod) => {
                    const qty = Number(row.quantities[prod.key]) || 0;
                    const overInfo = overQtyMap.get(`${rIdx}::${prod.key}`);

                    return (
                      <td
                        key={`${rIdx}_${prod.key}`}
                        className="gd-col-sku-cell p-0 border-r border-slate-300/70 text-right align-middle"
                        style={
                          overInfo
                            ? {
                                backgroundColor: 'rgb(255, 199, 206)',
                                color: 'rgb(156, 0, 6)',
                              }
                            : undefined
                        }
                        title={
                          overInfo
                            ? `OVER OPEN QTY! Demand: ${overInfo.demandQty} | Cleaned Data Open Qty: ${overInfo.openAvail}`
                            : undefined
                        }
                      >
                        {editable && onQuantityChange ? (
                          <>
                            <input
                              type="number"
                              min={0}
                              step={1}
                              aria-label={`Qty for ${row.partyName} ${prod.productDescription}`}
                              value={qty === 0 ? '' : qty}
                              placeholder="0"
                              onChange={(e) => {
                                const parsed =
                                  e.target.value === '' ? 0 : Math.max(0, Number(e.target.value));
                                onQuantityChange(rIdx, prod.key, Number.isNaN(parsed) ? 0 : parsed);
                              }}
                              className={`gd-screen-only-input w-full h-full px-2 py-1.5 text-right font-mono-num bg-transparent focus:bg-white focus:text-slate-900 focus:outline-none focus:ring-2 focus:ring-inset focus:ring-blue-600 ${
                                overInfo ? 'font-bold text-red-900' : ''
                              }`}
                            />
                            <span
                              className={`gd-print-only font-mono-num ${
                                overInfo ? 'font-bold' : ''
                              }`}
                            >
                              {qty > 0 ? qty : ''}
                            </span>
                          </>
                        ) : (
                          <div
                            className={`px-2 py-1.5 font-mono-num ${
                              overInfo ? 'font-bold' : ''
                            }`}
                          >
                            {qty > 0 ? qty : ''}
                          </div>
                        )}
                      </td>
                    );
                  })}

                  <td className="gd-col-total px-2.5 py-1.5 text-right font-mono-num font-bold border-r border-slate-300/70">
                    {rowTotals[rIdx]}
                  </td>
                  <td
                    className={`gd-col-remark px-2.5 py-1.5 font-semibold whitespace-normal leading-snug ${
                      hasAnyRowRemark ? '' : 'gd-remark-empty'
                    }`}
                  >
                    <div className="flex flex-wrap items-center gap-1.5">
                      {row.isManual && (
                        <span className="inline-flex items-center px-1.5 py-0.5 text-[10px] font-bold uppercase tracking-wide rounded bg-indigo-100 text-indigo-800 border border-indigo-200">
                          Manual
                        </span>
                      )}
                      {(row.channel && row.channel !== 'STANDARD') || row.posCode ? (
                        <span
                          className={`inline-flex items-center px-1.5 py-0.5 text-[10px] font-bold rounded border ${
                            row.channel === 'OPEN_MARKET'
                              ? 'bg-emerald-100 text-emerald-900 border-emerald-300'
                              : row.channel === 'POS'
                              ? 'bg-sky-100 text-sky-900 border-sky-300'
                              : 'bg-slate-100 text-slate-800 border-slate-300'
                          }`}
                        >
                          {formatDispatchChannelLabel(row.channel, row.posCode)}
                        </span>
                      ) : null}
                      {isMultiSo && (
                        <span
                          title={`Sales Orders: ${row.multiSoList.join(', ')}`}
                          className="text-amber-900"
                        >
                          {row.multiSoCount} SALES ORDERS (Check SO!)
                        </span>
                      )}
                    </div>
                  </td>
                </tr>
              );
            })}

            {/* Bottom TOTAL Row */}
            <tr
              data-demand-row="true"
              style={{ backgroundColor: theme.rowFill, color: theme.rowFont }}
              className="font-bold border-t-2 border-slate-400"
            >
              <td
                colSpan={7}
                className="px-3 py-2 text-right uppercase tracking-wide border-r border-slate-300/80"
              >
                TOTAL
              </td>
              {matrix.products.map((prod, pIdx) => {
                const st = shortageByNormSku.get(normalizeSkuKey(prod.materialCode));
                return (
                  <td
                    key={`tot_${prod.key}`}
                    className={`gd-col-sku-cell px-2 py-2 text-right font-mono-num border-r border-slate-300/80 ${
                      st?.isShort ? 'bg-red-100 text-red-900' : ''
                    }`}
                    title={
                      st?.isShort
                        ? `FG Stock Short: Avail ${st.avail ?? 0}, Demand ${colTotals[pIdx]}, Short -${st.short}`
                        : st && st.avail !== null
                        ? `FG Stock OK: Avail ${st.avail}`
                        : undefined
                    }
                  >
                    <div>{colTotals[pIdx]}</div>
                    {st && st.avail !== null && (
                      <div
                        className={`text-[10px] font-semibold leading-tight no-print ${
                          st.isShort ? 'text-red-700' : 'text-emerald-800'
                        }`}
                      >
                        {st.isShort ? `SHORT -${st.short}` : `FG:${st.avail}`}
                      </div>
                    )}
                  </td>
                );
              })}
              <td className="gd-col-total px-2.5 py-2 text-right font-mono-num border-r border-slate-300/80">
                {grandTotal}
              </td>
              <td
                className={`gd-col-remark px-2.5 py-2 ${
                  hasAnyRowRemark ? '' : 'gd-remark-empty'
                }`}
              />
            </tr>
          </tbody>
        </table>
      </div>
    </div>
  );
});

interface DemandViewPageProps {
  matrix: DemandMatrixData | null;
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  fgStock?: FgStockItem[];
  openingFgStock?: FgStockItem[];
  productionReceipts?: FgProductionReceipt[];
  millPipeline?: MillPipelineBatch[];
  vehicleDirectory?: VehicleDirectoryEntry[];
  adjacentRoutePairs?: AdjacentRoutePair[];
  agencyRules?: Record<string, AgencyRule>;
  materialSlocs?: Record<string, string>;
  fgDeductionMode?: FgDeductionMode;
  fgBaselineAt?: string;
  logisticsMeta?: DemandLogisticsMeta;
  defaultBagWeightKg: number;
  onUpdateLogisticsMeta: (demandId: string, patch: Partial<DemandLogisticsMeta>) => void;
  onChangeDefaultBagWeightKg: (kg: number) => void;
  hasUnsavedEdits: boolean;
  autoSaveEnabled: boolean;
  canUndo: boolean;
  onToggleAutoSave: () => void;
  onUndo: () => void;
  onQuantityChange: (rowIndex: number, prodKey: string, newQty: number) => void;
  onSalesOrderChange: (rowIndex: number, newSo: string) => void;
  onMoveRow: (rowIndex: number, direction: -1 | 1) => void;
  onDeleteRow: (rowIndex: number) => void;
  onDeleteColumn: (prodKey: string) => void;
  onRenameVehicleNo: (newVehicleNo: string) => void;
  onAppendParties: (rawParties: string) => boolean;
  onOpenManualModal: () => void;
  onOpenManualExcelModal?: () => void;
  onSplitRowsToTruck: (rowIndices: number[], newVehicleNo: string) => boolean;
  onSaveEditedDemand: () => void;
  onExportSapPunch: () => void;
  onOpenRowWise: () => void;
  onOpenMarkObdModal: () => void;
  onGoToQuickInput: () => void;
  onExportCurrentSheet: () => void;
  onExportWorkbook: () => void;
  onOpenReverseLoading?: () => void;
  onOpenA5Challan?: () => void;
  onOpenBatchChallan?: () => void;
  onOpenQrDownload?: () => void;
  onOpenQrScanner?: () => void;
  showQrOnDemands?: boolean;
  onToggleShowQrOnDemands?: () => void;
  onOpenDowngradeModal?: () => void;
  onOpenBorrowStockModal?: () => void;
  onApplyFairRationing?: (shortages: VariantShortageInfo[]) => void;
  onSaveMilkRunTemplate?: (name: string) => void;
}

export const DemandViewPage: React.FC<DemandViewPageProps> = ({
  matrix,
  cleanedData,
  archive,
  fgStock = [],
  openingFgStock,
  productionReceipts = [],
  millPipeline = [],
  vehicleDirectory = [],
  adjacentRoutePairs = [],
  agencyRules = {},
  materialSlocs = {},
  fgDeductionMode = 'UNPUNCHED',
  fgBaselineAt = '',
  logisticsMeta,
  defaultBagWeightKg,
  onUpdateLogisticsMeta,
  onChangeDefaultBagWeightKg,
  hasUnsavedEdits,
  autoSaveEnabled,
  canUndo,
  onToggleAutoSave,
  onUndo,
  onQuantityChange,
  onSalesOrderChange,
  onMoveRow,
  onDeleteRow,
  onDeleteColumn,
  onRenameVehicleNo,
  onAppendParties,
  onOpenManualModal,
  onOpenManualExcelModal,
  onSplitRowsToTruck,
  onSaveEditedDemand,
  onExportSapPunch,
  onOpenRowWise,
  onOpenMarkObdModal,
  onGoToQuickInput,
  onExportCurrentSheet,
  onExportWorkbook,
  onOpenReverseLoading,
  onOpenA5Challan,
  onOpenBatchChallan,
  onOpenQrDownload,
  onOpenQrScanner,
  showQrOnDemands = true,
  onToggleShowQrOnDemands,
  onOpenDowngradeModal,
  onOpenBorrowStockModal,
  onApplyFairRationing,
  onSaveMilkRunTemplate,
}) => {
  const [showAddPartyBar, setShowAddPartyBar] = useState(false);
  const [skippedPartySearch, setSkippedPartySearch] = useState('');
  const [skippedRouteOnly, setSkippedRouteOnly] = useState(false);
  const [showGatePassBar, setShowGatePassBar] = useState(false);
  const [showTemplateBar, setShowTemplateBar] = useState(false);
  const [templateNameDraft, setTemplateNameDraft] = useState('');
  const [addPartyInput, setAddPartyInput] = useState('');
  const [editingVehicle, setEditingVehicle] = useState(false);
  const [vehicleDraft, setVehicleDraft] = useState('');
  const [copiedSlip, setCopiedSlip] = useState(false);
  const [copiedPartyUpdate, setCopiedPartyUpdate] = useState(false);
  const [selectedRows, setSelectedRows] = useState<Set<number>>(new Set());
  const [splitVehicleDraft, setSplitVehicleDraft] = useState('');
  const [kantaGuardWarning, setKantaGuardWarning] = useState('');
  const printAreaRef = useRef<HTMLDivElement | null>(null);

  const demandArchiveMeta = useMemo(() => {
    if (!matrix) return { isPunched: false, obdNo: '' };
    const idUp = matrix.demandId.trim().toUpperCase();
    let isPunched = false;
    let obdNo = '';
    for (const r of archive) {
      if (r.demandId.trim().toUpperCase() !== idUp) continue;
      if ((r.sapObdNo || '').trim()) {
        obdNo = r.sapObdNo.trim();
        isPunched = true;
      }
      if ((r.status || '').toUpperCase().includes('PUNCHED')) {
        isPunched = true;
      }
    }
    return { isPunched, obdNo };
  }, [matrix, archive]);

  const isAutoLockTriggered =
    demandArchiveMeta.isPunched || logisticsMeta?.dockStage === 'OUT';
  const isDemandLocked = Boolean(
    matrix &&
      !matrix.isMultiDemand &&
      (logisticsMeta?.isLocked === true ||
        (logisticsMeta?.isLocked !== false && isAutoLockTriggered))
  );

  const weightSummary = useMemo(
    () =>
      computeMatrixWeightSummary(
        matrix,
        defaultBagWeightKg,
        logisticsMeta?.truckCapacityMt || 0
      ),
    [matrix, defaultBagWeightKg, logisticsMeta?.truckCapacityMt]
  );

  const enrichedShortages = useMemo(() => {
    if (!matrix) return [];
    const raw = computeMatrixVariantShortages({
      matrix,
      fgStock,
      archive,
      fgDeductionMode,
      fgBaselineAt,
      defaultBagWeightKg,
    });
    return enrichVariantShortagesWithPipeline({
      variants: raw,
      openingFgStock: openingFgStock ?? fgStock,
      productionReceipts,
      millPipeline,
    });
  }, [
    matrix,
    fgStock,
    openingFgStock,
    productionReceipts,
    millPipeline,
    archive,
    fgDeductionMode,
    fgBaselineAt,
    defaultBagWeightKg,
  ]);

  const shortVariantsOnly = useMemo(
    () => enrichedShortages.filter((v) => v.isShort),
    [enrichedShortages]
  );

  const maxBagsLimit = Number(logisticsMeta?.maxBags) || 0;
  const isBagSpaceOverloaded = maxBagsLimit > 0 && weightSummary.totalBags > maxBagsLimit;

  const kantaNetMt = Number(logisticsMeta?.kantaNetMt) || 0;
  const kantaVarianceKg =
    kantaNetMt > 0 ? Math.round((kantaNetMt - weightSummary.totalMt) * 1000) : 0;
  const kantaVarianceBags =
    kantaNetMt > 0 ? Math.round(kantaVarianceKg / Math.max(1, defaultBagWeightKg)) : 0;
  const dockElapsedLabel = computeElapsedLabel(logisticsMeta?.stageUpdatedAt);

  const computeAndApplyA4PrintScale = () => {
    const wrapper = printAreaRef.current;
    if (!wrapper) return;
    wrapper.classList.add('gd-measuring-print');
    wrapper.style.removeProperty('--print-fit-scale');
    wrapper.style.removeProperty('--print-row-pad-y');
    wrapper.style.removeProperty('--print-font-pt');

    try {
      const table = wrapper.querySelector('table');
      const contentWidth = Math.max(
        wrapper.scrollWidth,
        table ? table.scrollWidth : 0
      );
      const contentHeight = wrapper.scrollHeight;
      // A4 Landscape (297x210mm) minus 5mm margins = 287x200mm (~1084x755 CSS px at 96dpi)
      const targetW = 1045;
      const targetH = 710;
      const scaleX = contentWidth <= targetW ? 1 : targetW / Math.max(contentWidth, 1);
      const scaleY = contentHeight <= targetH ? 1 : targetH / Math.max(contentHeight, 1);
      const fitScale = Math.max(0.58, Math.min(1, scaleX, scaleY));
      wrapper.style.setProperty('--print-fit-scale', fitScale.toFixed(3));

      // Fill empty bottom page space on short/medium demands with comfortable font & row breathing
      const scaledHeight = contentHeight * fitScale;
      const rowCount = Math.max(1, (matrix?.rows.length || 1) + 1);
      if (scaledHeight < 580) {
        const sparePx = (645 / fitScale) - contentHeight;
        const padY = Math.min(16, Math.max(5, Math.floor(5 + sparePx / (rowCount * 2.1))));
        wrapper.style.setProperty('--print-row-pad-y', `${padY}px`);
        wrapper.style.setProperty(
          '--print-font-pt',
          contentWidth <= 980 && scaledHeight < 460 ? '11pt' : '10.5pt'
        );
      } else {
        wrapper.style.setProperty('--print-row-pad-y', '5px');
        wrapper.style.setProperty('--print-font-pt', '10pt');
      }
    } finally {
      wrapper.classList.remove('gd-measuring-print');
    }
  };

  const resetA4PrintScale = () => {
    const wrapper = printAreaRef.current;
    if (wrapper) {
      wrapper.classList.remove('gd-measuring-print');
      wrapper.style.removeProperty('--print-fit-scale');
      wrapper.style.removeProperty('--print-row-pad-y');
      wrapper.style.removeProperty('--print-font-pt');
    }
  };

  useEffect(() => {
    const onBeforePrint = () => computeAndApplyA4PrintScale();
    const onAfterPrint = () => resetA4PrintScale();
    window.addEventListener('beforeprint', onBeforePrint);
    window.addEventListener('afterprint', onAfterPrint);
    return () => {
      window.removeEventListener('beforeprint', onBeforePrint);
      window.removeEventListener('afterprint', onAfterPrint);
    };
  }, [matrix?.demandId, matrix?.rows.length, matrix?.products.length]);

  const handlePrintA4SinglePage = () => {
    computeAndApplyA4PrintScale();
    window.print();
    setTimeout(resetA4PrintScale, 600);
  };

  useEffect(() => {
    setSelectedRows(new Set());
    setSplitVehicleDraft('');
  }, [matrix?.demandId, matrix?.rows.length]);

  const handleToggleRowSelect = (rowIndex: number) => {
    setSelectedRows((prev) => {
      const next = new Set(prev);
      if (next.has(rowIndex)) next.delete(rowIndex);
      else next.add(rowIndex);
      return next;
    });
  };

  const quickUnplannedParties = useMemo(() => {
    if (!showAddPartyBar || !matrix) return [];
    const targetIdUp = matrix.demandId.trim().toUpperCase();
    const isDeducted = archive.some(
      (r) => r.demandId.trim().toUpperCase() === targetIdUp && isArchiveDeducted(r)
    );
    const plannedMap = buildPlannedQtyMap(archive, matrix.demandId);
    if (!isDeducted) {
      for (const row of matrix.rows) {
        for (const prod of matrix.products) {
          const q = Number(row.quantities[prod.key]) || 0;
          if (q > 0 && prod.materialCode) {
            const pk = buildOrderPlanKey(
              row.drCode,
              row.salesOrder,
              prod.materialCode,
              row.agNo,
              row.posCode || '',
              row.partyName
            );
            if (pk) plannedMap.set(pk, (plannedMap.get(pk) || 0) + q);
          }
        }
      }
    }

    const map = new Map<
      string,
      {
        token: string;
        agNo: string;
        drCode: string;
        salesOrder: string;
        partyName: string;
        route: string;
        availQty: number;
      }
    >();
    for (const row of cleanedData) {
      if (row.openQuantity <= 0) continue;
      if (
        skippedRouteOnly &&
        matrix.route &&
        matrix.route !== 'ALL' &&
        matrix.route !== 'MULTI' &&
        !routeMatches(row.route, matrix.route)
      ) {
        continue;
      }
      const dr = row.drCode.trim().toUpperCase();
      const so = row.salesOrder.trim().toUpperCase();
      const mat = row.productCode.trim().toUpperCase();
      const planKey = buildOrderPlanKey(dr, so, mat, row.agency, row.posCode || '', row.partyName);
      const already = planKey ? plannedMap.get(planKey) || 0 : 0;
      let avail = 0;
      if (already >= row.openQuantity) {
        if (planKey) plannedMap.set(planKey, already - row.openQuantity);
      } else {
        avail = row.openQuantity - already;
        if (planKey) plannedMap.set(planKey, 0);
      }
      if (avail <= 0) continue;
      const ag = extractAgency(row.agency, row.partyName);
      const token = ag || row.posCode || dr || so;
      const key = `${token}||${dr}||${so}`;
      const prev = map.get(key);
      if (prev) prev.availQty += avail;
      else {
        map.set(key, {
          token,
          agNo: ag,
          drCode: dr,
          salesOrder: so,
          partyName: row.partyName,
          route: row.route,
          availQty: avail,
        });
      }
    }
    const q = skippedPartySearch.trim().toLowerCase();
    const list = Array.from(map.values());
    if (!q) return list;
    return list.filter(
      (p) =>
        p.token.toLowerCase().includes(q) ||
        p.agNo.toLowerCase().includes(q) ||
        p.drCode.toLowerCase().includes(q) ||
        p.salesOrder.toLowerCase().includes(q) ||
        p.partyName.toLowerCase().includes(q) ||
        p.route.toLowerCase().includes(q)
    );
  }, [showAddPartyBar, matrix, cleanedData, archive, skippedPartySearch, skippedRouteOnly]);

  const uniqueSalesOrders = useMemo(
    () => (matrix ? uniqueNonEmpty(matrix.rows.map((r) => r.salesOrder)) : []),
    [matrix]
  );

  const uniqueDrCodes = useMemo(
    () => (matrix ? uniqueNonEmpty(matrix.rows.map((r) => r.drCode)) : []),
    [matrix]
  );

  const buildMatrixTsv = () => {
    if (!matrix) return '';
    const matCodeRow = ['', '', '', '', '', '', 'Material Code', ...matrix.products.map((p) => p.materialCode), '', ''].join('\t');
    const headerRow = [
      'SR',
      'Vehicle No',
      'Route',
      'AG No',
      'DR Code',
      'Sales Order',
      'Farmer / Party Name',
      ...matrix.products.map((p) => p.productDescription),
      'TOTAL',
      'SO Alert / Remark',
    ].join('\t');
    const bodyRows = matrix.rows.map((row, rIdx) => {
      const vals = matrix.products.map((p) => Number(row.quantities[p.key]) || 0);
      const total = vals.reduce((s, n) => s + n, 0);
      const remarks: string[] = [];
      if (row.multiSoCount >= 2) remarks.push(`${row.multiSoCount} SALES ORDERS`);
      if (row.isManual) remarks.push('MANUAL');
      if ((row.channel && row.channel !== 'STANDARD') || row.posCode) {
        remarks.push(formatDispatchChannelLabel(row.channel, row.posCode));
      }
      return [
        rIdx + 1,
        row.vehicleNo,
        row.route,
        row.agNo,
        row.drCode,
        row.salesOrder,
        row.partyName,
        ...vals.map((v) => (v > 0 ? v : '')),
        total,
        remarks.join(' | '),
      ].join('\t');
    });
    return [matCodeRow, headerRow, ...bodyRows].join('\n');
  };

  const matrixUnderLoadTopups = useMemo(() => {
    if (!matrix || matrix.isMultiDemand) return [];
    const capMt = Number(logisticsMeta?.truckCapacityMt) || 0;
    if (capMt <= 0 || weightSummary.totalMt <= 0 || weightSummary.utilizationPct >= 90) return [];
    const excludedTokens: string[] = [];
    for (const row of matrix.rows) {
      if (row.drCode) excludedTokens.push(row.drCode);
      if (row.agNo) excludedTokens.push(row.agNo);
      if (row.posCode) excludedTokens.push(row.posCode);
    }
    return suggestUnderLoadTopupParties({
      cleanedData,
      archive,
      excludedDrTokens: excludedTokens,
      capacityMt: capMt,
      currentMt: weightSummary.totalMt,
      routeFilter: matrix.route === 'ALL' || matrix.route === 'MULTI' ? '' : matrix.route,
      adjacentRoutePairs,
      defaultBagWeightKg,
      agencyRules,
      maxResults: 5,
    });
  }, [
    matrix,
    logisticsMeta?.truckCapacityMt,
    weightSummary.totalMt,
    weightSummary.utilizationPct,
    cleanedData,
    archive,
    adjacentRoutePairs,
    defaultBagWeightKg,
    agencyRules,
  ]);

  const whatsAppDispatchUrl = useMemo(() => {
    if (!matrix) return '';
    const archStatus =
      archive.find((r) => r.demandId.trim().toUpperCase() === matrix.demandId.trim().toUpperCase())
        ?.status || 'Planned';
    const text = buildWhatsAppDispatchSlip({
      matrix,
      meta: logisticsMeta,
      defaultBagWeightKg,
      statusLabel: archStatus,
    });
    return buildWhatsAppShareUrl(logisticsMeta?.driverMobile || '', text);
  }, [matrix, archive, logisticsMeta, defaultBagWeightKg]);

  const handleCopySlip = async () => {
    if (!matrix) return;
    const archStatus =
      archive.find((r) => r.demandId.trim().toUpperCase() === matrix.demandId.trim().toUpperCase())
        ?.status || 'Planned';
    const ok = await copyTextToClipboard(
      buildWhatsAppDispatchSlip({
        matrix,
        meta: logisticsMeta,
        defaultBagWeightKg,
        statusLabel: archStatus,
      }),
      'WhatsApp Dispatch Slip'
    );
    if (ok) {
      setCopiedSlip(true);
      setTimeout(() => setCopiedSlip(false), 1800);
    }
  };

  const handleCopyPartyDispatchUpdate = async () => {
    if (!matrix) return;
    const msg = buildPartyTransporterDispatchSummary({
      matrix,
      meta: logisticsMeta,
      obdNo: demandArchiveMeta.obdNo,
      defaultBagWeightKg,
    });
    const ok = await copyTextToClipboard(msg, 'Party / Transporter Dispatch Update');
    if (ok) {
      setCopiedPartyUpdate(true);
      setTimeout(() => setCopiedPartyUpdate(false), 1800);
    }
  };

  const handleDownloadSapVbs = () => {
    if (!matrix) return;
    const scriptText = buildSapVl01nVbsScript(matrix, materialSlocs);
    const blob = new Blob([scriptText], { type: 'text/plain;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `SAP_VL01N_${matrix.vehicleNo || matrix.demandId}_${matrix.demandId}.vbs`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  };

  if (!matrix) {
    return (
      <div className="bg-white border border-slate-200 rounded-lg p-12 text-center">
        <h2 className="text-lg font-semibold text-slate-900">No Active Demand Loaded</h2>
        <p className="text-sm text-slate-500 mt-1.5 max-w-md mx-auto">
          Generate a new vehicle demand in Quick Input or load a previously saved demand from the
          Archive to edit quantities and create an SAP punch list.
        </p>
        <button
          type="button"
          onClick={onGoToQuickInput}
          className="mt-5 px-4 py-2 text-sm font-medium text-white bg-blue-700 hover:bg-blue-800 rounded-md transition-colors whitespace-nowrap"
        >
          Go to Quick Input
        </button>
      </div>
    );
  }

  return (
    <div className="space-y-4">
      <div className="no-print bg-white border border-slate-200 rounded-lg px-4 py-3 space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div className="min-w-0">
            <h1 className="text-base font-semibold text-slate-900">
              Demand View{matrix.isMultiDemand ? ' (Multi-Demand Preview)' : ' (Editable Matrix)'}
            </h1>
            <p className="text-xs text-slate-500 mt-0.5">
              {matrix.isMultiDemand
                ? 'Read-only multi-demand preview. Load a single demand from Preview Saved Demand to edit.'
                : hasUnsavedEdits
                ? autoSaveEnabled
                  ? 'Syncing changes… (if total qty is 0, enter qty or use 7. Delete Demand & Sync).'
                  : 'Unsaved changes — click 2. Save Edited Demand to update Archive and sync all sheets.'
                : autoSaveEnabled
                ? 'Auto-Save & Sync ON — qty edits, row moves, and row/column deletes automatically update Archive & all sheets.'
                : 'Manual Save mode — edit quantities, reorder/delete rows or columns, then click 2. Save Edited Demand.'}
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2 shrink-0">
            {!matrix.isMultiDemand && (
              <>
                <button
                  type="button"
                  onClick={() =>
                    onUpdateLogisticsMeta(matrix.demandId, {
                      isLocked: !isDemandLocked,
                      lockedAt: !isDemandLocked ? new Date().toISOString() : undefined,
                      lockedReason: !isDemandLocked
                        ? demandArchiveMeta.isPunched
                          ? 'SAP Punched'
                          : 'Operator Lock'
                        : undefined,
                    })
                  }
                  title={
                    isDemandLocked
                      ? 'Demand locked against accidental edits — click to Unlock'
                      : 'Lock this demand so quantities or rows cannot be edited accidentally'
                  }
                  className={`inline-flex items-center gap-1.5 px-3 py-2 text-xs font-semibold rounded-md border transition-colors whitespace-nowrap shrink-0 ${
                    isDemandLocked
                      ? 'bg-amber-100 text-amber-950 border-amber-400 hover:bg-amber-200'
                      : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
                  }`}
                >
                  {isDemandLocked ? (
                    <Lock className="w-3.5 h-3.5 text-amber-700" />
                  ) : (
                    <Unlock className="w-3.5 h-3.5 text-slate-500" />
                  )}
                  {isDemandLocked ? 'Locked (Unlock)' : 'Lock Edits'}
                </button>
                <button
                  type="button"
                  onClick={onToggleAutoSave}
                  title="Automatically save Demand View edits into Archive and sync all sheets"
                  className={`inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium rounded-md border transition-colors whitespace-nowrap shrink-0 ${
                    autoSaveEnabled
                      ? 'bg-emerald-50 text-emerald-800 border-emerald-300 hover:bg-emerald-100'
                      : 'bg-white text-slate-600 border-slate-300 hover:bg-slate-50'
                  }`}
                >
                  <CheckCircle2 className="w-3.5 h-3.5" />
                  Auto-Save: {autoSaveEnabled ? 'ON' : 'OFF'}
                </button>
                {canUndo && !isDemandLocked && (
                  <button
                    type="button"
                    onClick={onUndo}
                    title="Undo last edit, row delete, or column delete"
                    className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md transition-colors whitespace-nowrap shrink-0"
                  >
                    <Undo2 className="w-3.5 h-3.5" />
                    Undo
                  </button>
                )}
                <button
                  type="button"
                  disabled={isDemandLocked}
                  onClick={onSaveEditedDemand}
                  className={`inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold rounded-md transition-colors whitespace-nowrap shrink-0 disabled:opacity-45 disabled:cursor-not-allowed ${
                    hasUnsavedEdits
                      ? 'bg-blue-700 text-white hover:bg-blue-800'
                      : 'bg-slate-900 text-white hover:bg-slate-800'
                  }`}
                >
                  <Save className="w-3.5 h-3.5" />
                  2. Save Edited Demand
                </button>
              </>
            )}
            <button
              type="button"
              onClick={onOpenRowWise}
              className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-teal-800 bg-teal-50 border border-teal-300 hover:bg-teal-100 rounded-md transition-colors whitespace-nowrap shrink-0"
            >
              <List className="w-3.5 h-3.5" />
              Row-Wise
            </button>
            <button
              type="button"
              onClick={onExportSapPunch}
              className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md transition-colors whitespace-nowrap shrink-0"
            >
              <ClipboardList className="w-3.5 h-3.5" />
              4. SAP Punch List
            </button>
            {!matrix.isMultiDemand && (
              <button
                type="button"
                onClick={onOpenMarkObdModal}
                className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md transition-colors whitespace-nowrap shrink-0"
              >
                <CheckCircle2 className="w-3.5 h-3.5" />
                9. Mark OBD
              </button>
            )}
            <QuickCopyButton
              getText={() => uniqueDrCodes.join('\n')}
              label={`Copy DRs (${uniqueDrCodes.length})`}
              copiedLabel={`Copied ${uniqueDrCodes.length} DRs`}
              toastLabel={`DR Codes (${uniqueDrCodes.length})`}
              title="Copy all unique DR Codes in this demand together (1 per line)"
              disabled={uniqueDrCodes.length === 0}
              tone="blue"
            />
            <QuickCopyButton
              getText={() => uniqueSalesOrders.join('\n')}
              label={`Copy SOs (${uniqueSalesOrders.length})`}
              copiedLabel={`Copied ${uniqueSalesOrders.length} SOs`}
              toastLabel={`Sales Orders (${uniqueSalesOrders.length})`}
              title="Copy all unique Sales Orders in this demand (1 per line — ready to paste into SAP VL10B)"
              disabled={uniqueSalesOrders.length === 0}
              tone="amber"
            />
            <QuickCopyButton
              getText={buildMatrixTsv}
              label="Copy Matrix"
              copiedLabel="Matrix Copied"
              toastLabel="Demand Matrix (Excel TSV)"
              title="Copy full demand matrix table as tab-separated text for Excel paste"
            />
            <QuickCopyButton
              getText={() => buildSapVl01nGridText(matrix, materialSlocs)}
              label="VL01N Grid"
              copiedLabel="VL01N Copied"
              toastLabel="SAP VL01N Grid (SO + Material + Qty + SLoc)"
              title="Copy Sales Order + Material Code + Qty + SLoc TSV grid ready for SAP VL01N / Excel"
              tone="blue"
            />
            <button
              type="button"
              onClick={handleDownloadSapVbs}
              title="Download SAP GUI .vbs script to open VL01N automatically for each Sales Order on Windows"
              className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-indigo-900 bg-indigo-50 border border-indigo-300 hover:bg-indigo-100 rounded-md transition-colors whitespace-nowrap shrink-0"
            >
              <Download className="w-3.5 h-3.5 text-indigo-700" />
              SAP .vbs
            </button>
            <button
              type="button"
              onClick={() => void handleCopyPartyDispatchUpdate()}
              title="Copy Party / Transporter Dispatch Confirmation message with OBD No, Driver & Bags"
              className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-sky-900 bg-sky-50 border border-sky-300 hover:bg-sky-100 rounded-md transition-colors whitespace-nowrap shrink-0"
            >
              {copiedPartyUpdate ? (
                <Check className="w-3.5 h-3.5 text-emerald-600" />
              ) : (
                <Send className="w-3.5 h-3.5 text-sky-700" />
              )}
              {copiedPartyUpdate ? 'Party Update Copied' : 'Party Dispatch'}
            </button>
            <button
              type="button"
              onClick={handleCopySlip}
              className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md transition-colors whitespace-nowrap shrink-0"
            >
              {copiedSlip ? (
                <Check className="w-3.5 h-3.5 text-emerald-600" />
              ) : (
                <MessageSquareText className="w-3.5 h-3.5 text-emerald-700" />
              )}
              {copiedSlip ? 'Slip Copied' : 'WhatsApp Slip'}
            </button>
            {whatsAppDispatchUrl && (
              <a
                href={whatsAppDispatchUrl}
                target="_blank"
                rel="noopener noreferrer"
                title={
                  logisticsMeta?.driverMobile
                    ? `Send Dispatch Slip directly on WhatsApp to ${logisticsMeta.driverMobile}`
                    : 'Open WhatsApp with Dispatch Slip pre-filled'
                }
                className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-semibold text-white bg-emerald-700 hover:bg-emerald-800 rounded-md transition-colors whitespace-nowrap shrink-0"
              >
                <ExternalLink className="w-3.5 h-3.5" />
                Send WhatsApp
              </a>
            )}
            {onOpenReverseLoading && (
              <button
                type="button"
                onClick={onOpenReverseLoading}
                title="Generate LIFO Reverse Unloading-Order Loading Slip grouped by Godown SLoc"
                className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-amber-900 bg-amber-50 border border-amber-300 hover:bg-amber-100 rounded-md transition-colors whitespace-nowrap shrink-0"
              >
                <Layers className="w-3.5 h-3.5 text-amber-700" />
                LIFO Loader Slip
              </button>
            )}
            {onToggleShowQrOnDemands && !matrix.isMultiDemand && (
              <button
                type="button"
                onClick={onToggleShowQrOnDemands}
                title="Har Demand sheet aur print par unique QR code dikhana hai ya hide rakhna hai toggle karein"
                className={`inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium rounded-md border transition-colors whitespace-nowrap shrink-0 ${
                  showQrOnDemands
                    ? 'bg-emerald-50 text-emerald-800 border-emerald-300 hover:bg-emerald-100'
                    : 'bg-white text-slate-600 border-slate-300 hover:bg-slate-50'
                }`}
              >
                <QrCode className="w-3.5 h-3.5" />
                Sheet QR: {showQrOnDemands ? 'ON' : 'OFF'}
              </button>
            )}
            {onOpenQrDownload && (
              <button
                type="button"
                onClick={onOpenQrDownload}
                title="Generate Scannable Demand QR Code — scan karte hi Demand .xlsx download ho jayegi"
                className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-semibold text-blue-900 bg-blue-50 border border-blue-300 hover:bg-blue-100 rounded-md transition-colors whitespace-nowrap shrink-0"
              >
                <QrCode className="w-3.5 h-3.5 text-blue-700" />
                Demand QR (Scan &amp; Download)
              </button>
            )}
            {onOpenQrScanner && (
              <button
                type="button"
                onClick={onOpenQrScanner}
                title="Scan Demand QR via Camera or Image for Gate Stage / Excel Download"
                className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-semibold text-sky-900 bg-sky-50 border border-sky-300 hover:bg-sky-100 rounded-md transition-colors whitespace-nowrap shrink-0"
              >
                <ScanLine className="w-3.5 h-3.5 text-sky-700" />
                Scan QR
              </button>
            )}
            {onOpenA5Challan && (
              <button
                type="button"
                onClick={onOpenA5Challan}
                title="Printable A5 Driver Gate Challan with Barcode & 2D QR"
                className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-slate-800 bg-slate-50 border border-slate-300 hover:bg-slate-100 rounded-md transition-colors whitespace-nowrap shrink-0"
              >
                <QrCode className="w-3.5 h-3.5 text-blue-700" />
                A5 Challan (QR)
              </button>
            )}
            {onOpenBatchChallan && (
              <button
                type="button"
                onClick={onOpenBatchChallan}
                title="Print Batch A5 Driver Gate Challans for all trucks"
                className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-slate-800 bg-white border border-slate-300 hover:bg-slate-50 rounded-md transition-colors whitespace-nowrap shrink-0"
              >
                <Printer className="w-3.5 h-3.5 text-slate-700" />
                Batch A5
              </button>
            )}
            {!matrix.isMultiDemand && onOpenDowngradeModal && (
              <button
                type="button"
                disabled={isDemandLocked}
                onClick={onOpenDowngradeModal}
                title="What-If Truck Resize / Downgrade Simulator"
                className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-indigo-800 bg-indigo-50 border border-indigo-200 hover:bg-indigo-100 rounded-md transition-colors whitespace-nowrap shrink-0 disabled:opacity-45 disabled:cursor-not-allowed"
              >
                <Scale className="w-3.5 h-3.5" />
                Resize Truck
              </button>
            )}
            {!matrix.isMultiDemand && onSaveMilkRunTemplate && (
              <button
                type="button"
                onClick={() => {
                  setTemplateNameDraft(`${matrix.route || 'MIX'} Weekly Run`);
                  setShowTemplateBar((v) => !v);
                }}
                title="Save party sequence as recurring Weekly Milk-Run Template"
                className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md transition-colors whitespace-nowrap shrink-0"
              >
                <BookmarkPlus className="w-3.5 h-3.5 text-teal-700" />
                Save Template
              </button>
            )}
            <button
              type="button"
              onClick={handlePrintA4SinglePage}
              title="Auto-fit this single demand onto 1 A4 Landscape B&W page"
              className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md transition-colors whitespace-nowrap shrink-0"
            >
              <Printer className="w-3.5 h-3.5" />
              Print A4 (1 Page)
            </button>
            <button
              type="button"
              onClick={onExportCurrentSheet}
              className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md transition-colors whitespace-nowrap shrink-0"
            >
              <Download className="w-3.5 h-3.5 text-blue-700" />
              Sheet .xlsx
            </button>
            <button
              type="button"
              onClick={onExportWorkbook}
              className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md transition-colors whitespace-nowrap shrink-0"
            >
              <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-700" />
              Full Workbook .xlsx
            </button>
          </div>
        </div>

        {/* Save Weekly Milk-Run Template inline prompt */}
        {!matrix.isMultiDemand && showTemplateBar && onSaveMilkRunTemplate && (
          <form
            onSubmit={(e) => {
              e.preventDefault();
              if (!templateNameDraft.trim()) return;
              onSaveMilkRunTemplate(templateNameDraft.trim());
              setShowTemplateBar(false);
            }}
            className="pt-2 border-t border-slate-100 flex flex-wrap items-center gap-2 text-xs bg-teal-50/50 -mx-4 px-4 py-2"
          >
            <span className="font-semibold text-teal-900">Save Milk-Run Template:</span>
            <input
              type="text"
              value={templateNameDraft}
              onChange={(e) => setTemplateNameDraft(e.target.value)}
              placeholder="e.g. Monday Route R04 Run"
              className="px-2.5 py-1 border border-teal-300 rounded bg-white w-64"
            />
            <button
              type="submit"
              className="px-3 py-1 font-semibold text-white bg-teal-700 hover:bg-teal-800 rounded"
            >
              Save ({matrix.rows.length} stops)
            </button>
            <button
              type="button"
              onClick={() => setShowTemplateBar(false)}
              className="px-2 py-1 text-slate-600 hover:text-slate-900"
            >
              Cancel
            </button>
          </form>
        )}

        {!matrix.isMultiDemand && isDemandLocked && (
          <div className="p-2.5 rounded-md bg-amber-50 border border-amber-300 flex flex-wrap items-center justify-between gap-2 text-xs text-amber-950">
            <div className="flex items-center gap-2 font-medium">
              <Lock className="w-4 h-4 text-amber-700 shrink-0" />
              <span>
                <strong>Demand Edit-Locked:</strong>{' '}
                {demandArchiveMeta.isPunched
                  ? `SAP OBD punched${demandArchiveMeta.obdNo ? ` (${demandArchiveMeta.obdNo})` : ''}`
                  : logisticsMeta?.dockStage === 'OUT'
                  ? 'Truck Dispatched Gate OUT'
                  : 'Manually locked by operator'}{' '}
                — quantities, rows &amp; vehicle edits blocked to avoid SAP mismatch.
              </span>
            </div>
            <button
              type="button"
              onClick={() =>
                onUpdateLogisticsMeta(matrix.demandId, {
                  isLocked: false,
                  lockedAt: undefined,
                  lockedReason: undefined,
                })
              }
              className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold text-amber-900 bg-white border border-amber-300 hover:bg-amber-100 rounded"
            >
              <Unlock className="w-3 h-3" />
              Unlock to Edit
            </button>
          </div>
        )}

        {/* Truck Weight (MT), Body Bag Space & Short-Stock Recovery Bar */}
        <div
          className={`pt-2.5 border-t border-slate-100 flex flex-wrap items-center justify-between gap-3 text-xs ${
            weightSummary.isOverloaded || isBagSpaceOverloaded
              ? 'bg-red-50/70 -mx-4 px-4 py-2.5 border-y border-red-200'
              : ''
          }`}
        >
          <div className="flex flex-wrap items-center gap-x-4 gap-y-1">
            <span className="inline-flex items-center gap-1.5 font-semibold text-slate-900">
              <Scale
                className={`w-3.5 h-3.5 ${
                  weightSummary.isOverloaded || isBagSpaceOverloaded ? 'text-red-600' : 'text-blue-700'
                }`}
              />
              Load Weight:
              <span
                className={`font-mono-num ${
                  weightSummary.isOverloaded ? 'text-red-700 font-bold' : 'text-slate-900'
                }`}
              >
                {weightSummary.totalBags.toLocaleString()} units · {weightSummary.totalMt.toFixed(2)} MT
              </span>
            </span>
            {weightSummary.capacityMt > 0 && (
              <span
                className={`font-mono-num font-medium ${
                  weightSummary.isOverloaded
                    ? 'text-red-700 font-bold'
                    : weightSummary.utilizationPct >= 90
                    ? 'text-amber-700'
                    : 'text-emerald-700'
                }`}
              >
                {weightSummary.isOverloaded
                  ? `OVERLOAD +${weightSummary.overloadMt.toFixed(2)} MT (${weightSummary.utilizationPct}%)`
                  : `${weightSummary.utilizationPct}% of ${weightSummary.capacityMt} MT`}
              </span>
            )}
            {maxBagsLimit > 0 && (
              <span
                className={`font-mono-num font-medium ${
                  isBagSpaceOverloaded ? 'text-red-700 font-bold' : 'text-slate-600'
                }`}
              >
                · Body: {weightSummary.totalBags}/{maxBagsLimit} bags
                {isBagSpaceOverloaded ? ` (+${weightSummary.totalBags - maxBagsLimit} OVER)` : ''}
              </span>
            )}
            {kantaNetMt > 0 && (
              <span
                className={`font-mono-num font-semibold px-2 py-0.5 rounded border ${
                  Math.abs(kantaVarianceKg) > 100
                    ? 'bg-amber-50 border-amber-300 text-amber-900'
                    : 'bg-emerald-50 border-emerald-200 text-emerald-800'
                }`}
              >
                Kanta: {kantaNetMt.toFixed(2)} MT ({kantaVarianceKg >= 0 ? '+' : ''}
                {kantaVarianceKg} kg / {kantaVarianceBags >= 0 ? '+' : ''}
                {kantaVarianceBags} bags)
              </span>
            )}
          </div>

          {!matrix.isMultiDemand && (
            <div className="flex flex-wrap items-center gap-2.5">
              {shortVariantsOnly.length > 0 && onApplyFairRationing && (
                <button
                  type="button"
                  disabled={isDemandLocked}
                  onClick={() => onApplyFairRationing(shortVariantsOnly)}
                  title="Proportionally scale short SKUs across dealers so total fits ready FG Stock & log reductions in Partial Materials"
                  className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold text-amber-900 bg-amber-100 hover:bg-amber-200 border border-amber-300 rounded disabled:opacity-45 disabled:cursor-not-allowed"
                >
                  <Scale className="w-3 h-3" />
                  Fair Ration ({shortVariantsOnly.length} Short)
                </button>
              )}
              {shortVariantsOnly.length > 0 && onOpenBorrowStockModal && (
                <button
                  type="button"
                  disabled={isDemandLocked}
                  onClick={onOpenBorrowStockModal}
                  title="Borrow/Swap short material from another un-punched demand"
                  className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold text-blue-900 bg-blue-50 hover:bg-blue-100 border border-blue-300 rounded disabled:opacity-45 disabled:cursor-not-allowed"
                >
                  <ArrowRightLeft className="w-3 h-3" />
                  Borrow / Swap Stock
                </button>
              )}
              <label className="inline-flex items-center gap-1.5 text-slate-600">
                <span>Cap:</span>
                <select
                  aria-label="Truck capacity in Metric Tons"
                  disabled={isDemandLocked}
                  value={logisticsMeta?.truckCapacityMt || 0}
                  onChange={(e) =>
                    onUpdateLogisticsMeta(matrix.demandId, {
                      truckCapacityMt: Math.max(0, Number(e.target.value) || 0),
                    })
                  }
                  className="px-2 py-1 text-xs font-mono-num bg-white border border-slate-300 rounded focus:outline-none focus:ring-2 focus:ring-blue-600 disabled:opacity-50 disabled:cursor-not-allowed"
                >
                  {TRUCK_CAPACITY_PRESETS.map((mt) => (
                    <option key={mt} value={mt}>
                      {mt === 0 ? 'No MT Limit' : `${mt} MT`}
                    </option>
                  ))}
                </select>
              </label>

              <label className="inline-flex items-center gap-1.5 text-slate-600">
                <span>Max Bags:</span>
                <input
                  type="number"
                  min={0}
                  step={10}
                  disabled={isDemandLocked}
                  aria-label="Truck body max bags capacity"
                  value={logisticsMeta?.maxBags || 0}
                  onChange={(e) =>
                    onUpdateLogisticsMeta(matrix.demandId, {
                      maxBags: Math.max(0, Number(e.target.value) || 0),
                    })
                  }
                  className="w-16 px-2 py-1 text-xs font-mono-num bg-white border border-slate-300 rounded focus:outline-none focus:ring-2 focus:ring-blue-600 disabled:opacity-50 disabled:cursor-not-allowed"
                />
              </label>

              <label className="inline-flex items-center gap-1.5 text-slate-600">
                <span>Pack:</span>
                <select
                  aria-label="Default unit weight in kg"
                  disabled={isDemandLocked}
                  value={defaultBagWeightKg}
                  onChange={(e) => onChangeDefaultBagWeightKg(Number(e.target.value) || 50)}
                  className="px-2 py-1 text-xs font-mono-num bg-white border border-slate-300 rounded focus:outline-none focus:ring-2 focus:ring-blue-600 disabled:opacity-50 disabled:cursor-not-allowed"
                >
                  {[10, 20, 25, 40, 45, 50, 100].map((kg) => (
                    <option key={kg} value={kg}>
                      {kg} kg
                    </option>
                  ))}
                </select>
              </label>
            </div>
          )}
        </div>

        {/* Godown Dock Stage & Mill Pipeline Hold Strip */}
        {!matrix.isMultiDemand && (
          <div className="pt-2.5 border-t border-slate-100 flex flex-wrap items-center justify-between gap-3 text-xs">
            <div className="flex flex-wrap items-center gap-1.5">
              <span className="inline-flex items-center gap-1 text-[11px] font-semibold text-slate-600 mr-1">
                <Clock className="w-3.5 h-3.5 text-slate-500" />
                Dock Stage:
              </span>
              {DOCK_STAGES.map((st) => {
                const currentStage = logisticsMeta?.dockStage || 'PLANNED';
                const active = currentStage === st.id;
                return (
                  <button
                    key={st.id}
                    type="button"
                    onClick={() => {
                      if (
                        st.id === 'OUT' &&
                        kantaNetMt > 0 &&
                        Math.abs(kantaVarianceKg) > 250 &&
                        !(logisticsMeta?.kantaOverrideReason || '').trim()
                      ) {
                        setKantaGuardWarning(
                          `Kanta Gate Lock: Net Weight variance ${
                            kantaVarianceKg > 0 ? `+${kantaVarianceKg}` : kantaVarianceKg
                          } kg (> ±250 kg). Override Reason likhkar hi Gaadi OUT karein!`
                        );
                        setShowGatePassBar(true);
                        return;
                      }
                      setKantaGuardWarning('');
                      onUpdateLogisticsMeta(matrix.demandId, {
                        dockStage: st.id,
                        stageUpdatedAt: new Date().toISOString(),
                      });
                    }}
                    className={`px-2 py-1 rounded text-[11px] font-medium border transition-colors ${
                      active
                        ? st.id === 'OUT'
                          ? 'bg-emerald-700 text-white border-emerald-700'
                          : 'bg-slate-900 text-white border-slate-900'
                        : 'bg-white text-slate-600 border-slate-200 hover:bg-slate-50'
                    }`}
                  >
                    {st.label}
                  </button>
                );
              })}
              {dockElapsedLabel && (
                <span className="ml-1 px-2 py-0.5 rounded bg-slate-100 text-slate-700 font-mono-num text-[11px]">
                  Detention: {dockElapsedLabel}
                </span>
              )}
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <label className="inline-flex items-center gap-1.5 cursor-pointer px-2.5 py-1 rounded border border-amber-200 bg-amber-50/70 text-amber-900 font-medium">
                <input
                  type="checkbox"
                  disabled={isDemandLocked}
                  checked={Boolean(logisticsMeta?.holdForMillBatch)}
                  onChange={(e) =>
                    onUpdateLogisticsMeta(matrix.demandId, {
                      holdForMillBatch: e.target.checked,
                    })
                  }
                  className="rounded border-amber-400 text-amber-700 disabled:opacity-50"
                />
                <Factory className="w-3.5 h-3.5 text-amber-700" />
                <span>Hold for Mill Batch</span>
              </label>
              {logisticsMeta?.holdForMillBatch && (
                <input
                  type="text"
                  disabled={isDemandLocked}
                  value={logisticsMeta?.holdMillEta || ''}
                  onChange={(e) =>
                    onUpdateLogisticsMeta(matrix.demandId, { holdMillEta: e.target.value })
                  }
                  placeholder="Mill Batch ETA (e.g. 15:30)"
                  className="px-2.5 py-1 text-xs font-mono-num border border-amber-300 rounded w-44 bg-white disabled:opacity-50"
                />
              )}
            </div>
          </div>
        )}

        {!matrix.isMultiDemand && (kantaGuardWarning || (kantaNetMt > 0 && Math.abs(kantaVarianceKg) > 250)) && (
          <div className="p-2.5 rounded-md bg-red-50 border border-red-300 flex flex-wrap items-center justify-between gap-2 text-xs">
            <div className="text-red-900 font-medium">
              <strong>Kanta Misload Guard Alert:</strong>{' '}
              {kantaGuardWarning ||
                `Planned (${weightSummary.totalMt.toFixed(2)} MT) vs Kanta (${kantaNetMt.toFixed(
                  2
                )} MT) variance ${kantaVarianceKg > 0 ? `+${kantaVarianceKg}` : kantaVarianceKg} kg.`}
            </div>
            <input
              type="text"
              maxLength={120}
              value={logisticsMeta?.kantaOverrideReason || ''}
              onChange={(e) => {
                onUpdateLogisticsMeta(matrix.demandId, { kantaOverrideReason: e.target.value });
                if (e.target.value.trim()) setKantaGuardWarning('');
              }}
              placeholder="Override reason for Kanta variance (e.g. Bag moisture/recheck OK)"
              className="px-2.5 py-1 border border-red-300 rounded bg-white text-xs min-w-[260px] flex-1 max-w-sm"
            />
          </div>
        )}

        {/* Secondary Dispatch Tools: + Add Party, Driver/Gate Pass Details & Change Gaadi No */}
        {!matrix.isMultiDemand && (
          <div className="pt-2.5 border-t border-slate-100 flex flex-wrap items-center justify-between gap-3">
            <div className="flex flex-wrap items-center gap-2">
              <button
                type="button"
                disabled={isDemandLocked}
                onClick={() => setShowAddPartyBar((v) => !v)}
                className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium rounded-md border transition-colors whitespace-nowrap disabled:opacity-45 disabled:cursor-not-allowed ${
                  showAddPartyBar
                    ? 'bg-blue-50 text-blue-800 border-blue-300'
                    : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
                }`}
              >
                <Plus className="w-3.5 h-3.5" />
                Add Skipped Agency / Order (Same Code)
              </button>

              <button
                type="button"
                disabled={isDemandLocked}
                onClick={onOpenManualModal}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-indigo-800 bg-indigo-50 border border-indigo-300 hover:bg-indigo-100 rounded-md transition-colors whitespace-nowrap disabled:opacity-45 disabled:cursor-not-allowed"
              >
                <Plus className="w-3.5 h-3.5" />
                Manual / POS / Open Market
              </button>

              {onOpenManualExcelModal && (
                <button
                  type="button"
                  disabled={isDemandLocked}
                  onClick={onOpenManualExcelModal}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-teal-800 bg-teal-50 border border-teal-300 hover:bg-teal-100 rounded-md transition-colors whitespace-nowrap disabled:opacity-45 disabled:cursor-not-allowed"
                >
                  <FileSpreadsheet className="w-3.5 h-3.5" />
                  + Manual Excel
                </button>
              )}

              <button
                type="button"
                onClick={() => setShowGatePassBar((v) => !v)}
                className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium rounded-md border transition-colors whitespace-nowrap ${
                  showGatePassBar ||
                  Boolean(
                    logisticsMeta?.driverName ||
                      logisticsMeta?.transporterName ||
                      logisticsMeta?.lrChallanNo ||
                      logisticsMeta?.kantaNetMt ||
                      logisticsMeta?.freightAmount
                  )
                    ? 'bg-emerald-50 text-emerald-800 border-emerald-300'
                    : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
                }`}
              >
                <Truck className="w-3.5 h-3.5" />
                Driver / Kanta / Freight Details
              </button>

              {!editingVehicle ? (
                <button
                  type="button"
                  disabled={isDemandLocked}
                  onClick={() => {
                    setVehicleDraft(matrix.vehicleNo);
                    setEditingVehicle(true);
                  }}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md transition-colors whitespace-nowrap disabled:opacity-45 disabled:cursor-not-allowed"
                >
                  <Pencil className="w-3.5 h-3.5 text-slate-500" />
                  Change Gaadi No ({matrix.vehicleNo})
                </button>
              ) : (
                <form
                  className="inline-flex items-center gap-1.5"
                  onSubmit={(e) => {
                    e.preventDefault();
                    const trimmed = vehicleDraft.trim().toUpperCase();
                    if (trimmed && trimmed !== matrix.vehicleNo) {
                      onRenameVehicleNo(trimmed);
                    }
                    setEditingVehicle(false);
                  }}
                >
                  <input
                    type="text"
                    autoFocus
                    value={vehicleDraft}
                    onChange={(e) => setVehicleDraft(e.target.value.toUpperCase())}
                    placeholder="New Gaadi No"
                    className="px-2.5 py-1 text-xs font-mono-num uppercase border border-blue-400 rounded-md w-36 focus:outline-none focus:ring-2 focus:ring-blue-600"
                  />
                  <button
                    type="submit"
                    className="px-2.5 py-1 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md"
                  >
                    Update
                  </button>
                  <button
                    type="button"
                    onClick={() => setEditingVehicle(false)}
                    className="px-2 py-1 text-xs text-slate-600 hover:text-slate-900"
                  >
                    Cancel
                  </button>
                </form>
              )}
            </div>

            <div className="text-xs text-slate-500 font-mono-num">
              {matrix.rows.length} rows · {matrix.products.length} materials
              {matrix.rows.length > 1 && selectedRows.size === 0
                ? ' · tick checkboxes to split rows onto another truck'
                : ''}
            </div>
          </div>
        )}

        {!matrix.isMultiDemand && matrixUnderLoadTopups.length > 0 && (
          <div className="pt-2.5 border-t border-slate-100 flex flex-wrap items-center gap-1.5 text-[11px] bg-emerald-50/70 -mx-4 px-4 py-2">
            <span className="font-semibold text-emerald-900">
              Under-Load Top-up ({(weightSummary.capacityMt - weightSummary.totalMt).toFixed(2)} MT free on {weightSummary.capacityMt}T):
            </span>
            {matrixUnderLoadTopups.map((c) => (
              <button
                key={`${c.drCode}_${c.token}`}
                type="button"
                disabled={isDemandLocked}
                onClick={() => onAppendParties(c.token)}
                title={`Add ${c.partyName} (${c.route || '—'}) to ${matrix.vehicleNo}`}
                className="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-white border border-emerald-300 text-emerald-900 hover:bg-emerald-100 font-mono-num font-medium disabled:opacity-45 disabled:cursor-not-allowed"
              >
                <Plus className="w-3 h-3" />
                {c.token} · {c.availMt.toFixed(2)}T ({c.availBags}b
                {c.isAdjacentRoute ? ` · Adj ${c.route}` : c.route ? ` · ${c.route}` : ''})
              </button>
            ))}
          </div>
        )}

        {/* Expandable Driver / Transporter / Gate Pass / Kanta / Freight Details Bar */}
        {!matrix.isMultiDemand && showGatePassBar && (
          <div className="pt-2.5 border-t border-slate-100 space-y-2.5">
            {vehicleDirectory.length > 0 && (
              <div className="flex flex-wrap items-center gap-2 text-xs">
                <span className="text-slate-600 font-medium">Auto-fill from Vehicle Master:</span>
                <select
                  aria-label="Auto-fill driver and freight from Vehicle Master"
                  value=""
                  onChange={(e) => {
                    const entry = vehicleDirectory.find((v) => v.id === e.target.value);
                    if (!entry) return;
                    const estFreight =
                      entry.freightMode === 'PER_MT'
                        ? Math.round(entry.freightRate * weightSummary.totalMt)
                        : entry.freightRate;
                    onUpdateLogisticsMeta(matrix.demandId, {
                      driverName: entry.driverName,
                      driverMobile: entry.driverMobile,
                      transporterName: entry.transporterName,
                      truckCapacityMt: entry.defaultCapacityMt || logisticsMeta?.truckCapacityMt || 0,
                      maxBags: entry.maxBags || logisticsMeta?.maxBags || 0,
                      freightAmount: estFreight || logisticsMeta?.freightAmount || 0,
                    });
                  }}
                  className="px-2.5 py-1 border border-slate-300 rounded bg-white font-mono-num text-xs"
                >
                  <option value="">-- Choose Saved Vehicle ({vehicleDirectory.length}) --</option>
                  {vehicleDirectory.map((v) => (
                    <option key={v.id} value={v.id}>
                      {v.vehicleNo} · {v.transporterName} ({v.driverName})
                    </option>
                  ))}
                </select>
              </div>
            )}
            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-2.5">
              <div>
                <label className="block text-[11px] font-medium text-slate-600 mb-1">
                  Driver Name
                </label>
                <input
                  type="text"
                  maxLength={80}
                  value={logisticsMeta?.driverName || ''}
                  onChange={(e) =>
                    onUpdateLogisticsMeta(matrix.demandId, { driverName: e.target.value })
                  }
                  placeholder="e.g. Rajesh Kumar"
                  className="w-full px-2.5 py-1.5 text-xs border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
                />
              </div>
              <div>
                <label className="block text-[11px] font-medium text-slate-600 mb-1">
                  Driver Mobile
                </label>
                <input
                  type="tel"
                  maxLength={20}
                  value={logisticsMeta?.driverMobile || ''}
                  onChange={(e) =>
                    onUpdateLogisticsMeta(matrix.demandId, { driverMobile: e.target.value })
                  }
                  placeholder="e.g. 98120-XXXXX"
                  className="w-full px-2.5 py-1.5 text-xs font-mono-num border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
                />
              </div>
              <div>
                <label className="block text-[11px] font-medium text-slate-600 mb-1">
                  Transporter Name
                </label>
                <input
                  type="text"
                  maxLength={80}
                  value={logisticsMeta?.transporterName || ''}
                  onChange={(e) =>
                    onUpdateLogisticsMeta(matrix.demandId, { transporterName: e.target.value })
                  }
                  placeholder="e.g. Haryana Freight Lines"
                  className="w-full px-2.5 py-1.5 text-xs border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
                />
              </div>
              <div>
                <label className="block text-[11px] font-medium text-slate-600 mb-1">
                  LR / Challan / Gate Pass No
                </label>
                <input
                  type="text"
                  maxLength={50}
                  value={logisticsMeta?.lrChallanNo || ''}
                  onChange={(e) =>
                    onUpdateLogisticsMeta(matrix.demandId, { lrChallanNo: e.target.value })
                  }
                  placeholder="e.g. GP-2026-0412"
                  className="w-full px-2.5 py-1.5 text-xs font-mono-num border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
                />
              </div>
              <div>
                <label className="block text-[11px] font-medium text-slate-600 mb-1">
                  Kanta Net Weight (MT)
                </label>
                <input
                  type="number"
                  min={0}
                  step={0.01}
                  value={logisticsMeta?.kantaNetMt || ''}
                  onChange={(e) =>
                    onUpdateLogisticsMeta(matrix.demandId, {
                      kantaNetMt: Math.max(0, Number(e.target.value) || 0),
                    })
                  }
                  placeholder={`Planned: ${weightSummary.totalMt.toFixed(2)} MT`}
                  className="w-full px-2.5 py-1.5 text-xs font-mono-num border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
                />
              </div>
              <div>
                <label className="block text-[11px] font-medium text-slate-600 mb-1">
                  Kanta Parchi Slip No
                </label>
                <input
                  type="text"
                  maxLength={40}
                  value={logisticsMeta?.kantaSlipNo || ''}
                  onChange={(e) =>
                    onUpdateLogisticsMeta(matrix.demandId, { kantaSlipNo: e.target.value })
                  }
                  placeholder="e.g. WB-9041"
                  className="w-full px-2.5 py-1.5 text-xs font-mono-num border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
                />
              </div>
              <div>
                <label className="block text-[11px] font-medium text-slate-600 mb-1">
                  Estimated Freight (Rs)
                </label>
                <input
                  type="number"
                  min={0}
                  step={100}
                  value={logisticsMeta?.freightAmount || ''}
                  onChange={(e) =>
                    onUpdateLogisticsMeta(matrix.demandId, {
                      freightAmount: Math.max(0, Number(e.target.value) || 0),
                    })
                  }
                  placeholder="e.g. 14500"
                  className="w-full px-2.5 py-1.5 text-xs font-mono-num border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
                />
              </div>
              <div>
                <label className="block text-[11px] font-medium text-slate-600 mb-1">
                  Dispatch / Gate Note
                </label>
                <input
                  type="text"
                  maxLength={120}
                  value={logisticsMeta?.remarks || ''}
                  onChange={(e) =>
                    onUpdateLogisticsMeta(matrix.demandId, { remarks: e.target.value })
                  }
                  placeholder="e.g. Urgent morning drop"
                  className="w-full px-2.5 py-1.5 text-xs border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
                />
              </div>
            </div>
          </div>
        )}

        {/* Inline Split Selected Rows to New Truck Bar */}
        {!matrix.isMultiDemand && selectedRows.size > 0 && (
          <div className="pt-2.5 border-t border-slate-100 flex flex-wrap items-center justify-between gap-3 bg-indigo-50/60 -mx-4 px-4 py-2.5">
            <div className="flex items-center gap-2 text-xs font-medium text-indigo-950">
              <GitFork className="w-4 h-4 text-indigo-700 shrink-0" />
              <span>
                <strong className="font-mono-num">{selectedRows.size}</strong> row
                {selectedRows.size === 1 ? '' : 's'} selected to move from{' '}
                <strong className="font-mono-num">{matrix.vehicleNo}</strong> onto a new truck:
              </span>
            </div>
            <form
              className="flex flex-wrap items-center gap-2"
              onSubmit={(e) => {
                e.preventDefault();
                const cleanVeh = splitVehicleDraft.trim().toUpperCase();
                if (!cleanVeh) return;
                const indices = Array.from(selectedRows).sort((a, b) => a - b);
                const ok = onSplitRowsToTruck(indices, cleanVeh);
                if (ok) {
                  setSelectedRows(new Set());
                  setSplitVehicleDraft('');
                }
              }}
            >
              <input
                type="text"
                value={splitVehicleDraft}
                onChange={(e) => setSplitVehicleDraft(e.target.value.toUpperCase())}
                placeholder="New Gaadi No (e.g. HR38X2211)"
                className="px-2.5 py-1.5 text-xs font-mono-num uppercase bg-white border border-indigo-300 rounded-md w-52 focus:outline-none focus:ring-2 focus:ring-indigo-600"
              />
              <button
                type="submit"
                disabled={!splitVehicleDraft.trim()}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-indigo-700 hover:bg-indigo-800 rounded-md disabled:opacity-45 whitespace-nowrap"
              >
                <GitFork className="w-3.5 h-3.5" />
                Split to New Truck
              </button>
              <button
                type="button"
                onClick={() => setSelectedRows(new Set())}
                className="px-2.5 py-1.5 text-xs font-medium text-slate-600 hover:text-slate-900"
              >
                Clear
              </button>
            </form>
          </div>
        )}

        {/* Expandable + Add Skipped Agency / Unplanned Order Bar (Preserves Exact Colour Code & Demand ID) */}
        {!matrix.isMultiDemand && showAddPartyBar && (
          <div className="pt-3 border-t border-slate-100 space-y-2.5 bg-blue-50/40 -mx-4 px-4 py-3">
            <div className="flex flex-wrap items-center justify-between gap-2 text-xs">
              <div className="text-slate-800">
                <strong>Edit Same Demand:</strong> Adding or removing orders updates{' '}
                <span className="font-mono-num font-bold">{matrix.demandId}</span> with Colour{' '}
                <span className="font-mono-num font-bold">{matrix.colorCode}</span> unchanged on save.
              </div>
              {matrix.route && matrix.route !== 'ALL' && matrix.route !== 'MULTI' && (
                <label className="inline-flex items-center gap-1.5 text-slate-700 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={skippedRouteOnly}
                    onChange={(e) => setSkippedRouteOnly(e.target.checked)}
                    className="rounded border-slate-300 text-blue-700 focus:ring-blue-600"
                  />
                  Only Route {matrix.route}
                </label>
              )}
            </div>

            <form
              className="flex flex-wrap items-center gap-2"
              onSubmit={(e) => {
                e.preventDefault();
                if (!addPartyInput.trim()) return;
                const ok = onAppendParties(addPartyInput);
                if (ok) {
                  setAddPartyInput('');
                }
              }}
            >
              <input
                type="text"
                value={addPartyInput}
                onChange={(e) => setAddPartyInput(e.target.value)}
                placeholder="Type skipped AG No, DR Code, or Sales Order to add (e.g. 815 205)"
                className="flex-1 min-w-[240px] px-3 py-1.5 text-xs font-mono-num bg-white border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
              />
              <button
                type="submit"
                className="inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md whitespace-nowrap"
              >
                <Plus className="w-3.5 h-3.5" />
                Add to Same Demand ({matrix.colorCode})
              </button>
            </form>

            <div className="space-y-1.5">
              <div className="flex flex-wrap items-center justify-between gap-2 text-xs">
                <span className="font-semibold text-slate-700">
                  Skipped / Unplanned Pending Orders ({quickUnplannedParties.length} ready):
                </span>
                <input
                  type="text"
                  value={skippedPartySearch}
                  onChange={(e) => setSkippedPartySearch(e.target.value)}
                  placeholder="Search skipped AG, DR, SO, Party, Route..."
                  className="px-2.5 py-1 text-xs bg-white border border-slate-300 rounded-md w-60 focus:outline-none focus:ring-2 focus:ring-blue-600"
                />
              </div>

              {quickUnplannedParties.length === 0 ? (
                <div className="text-xs text-slate-500 bg-white border border-dashed border-slate-200 rounded px-3 py-2 text-center">
                  No skipped / unplanned pending orders match the current filter.
                </div>
              ) : (
                <div className="max-h-48 overflow-y-auto bg-white border border-slate-200 rounded-md divide-y divide-slate-100">
                  {quickUnplannedParties.map((p) => (
                    <div
                      key={`${p.token}_${p.drCode}_${p.salesOrder}`}
                      className="px-3 py-1.5 flex items-center justify-between gap-3 text-xs hover:bg-slate-50"
                    >
                      <div className="min-w-0 flex flex-wrap items-center gap-x-2.5 gap-y-0.5">
                        <span className="font-mono-num font-semibold text-slate-900">
                          {p.agNo ? `AG ${p.agNo}` : p.drCode}
                        </span>
                        <span className="text-slate-300">·</span>
                        <span className="font-mono-num text-slate-600">{p.drCode || '—'}</span>
                        <span className="text-slate-300">·</span>
                        <span className="font-mono-num text-slate-600">SO {p.salesOrder || '—'}</span>
                        <span className="text-slate-300">·</span>
                        <span className="font-medium text-slate-800 truncate max-w-[260px]">
                          {p.partyName}
                        </span>
                        <span className="text-slate-500 font-mono-num">({p.route || '—'})</span>
                      </div>
                      <div className="flex items-center gap-3 shrink-0">
                        <span className="font-mono-num font-semibold text-slate-900">
                          Qty {p.availQty}
                        </span>
                        <button
                          type="button"
                          onClick={() => onAppendParties(p.salesOrder || p.drCode || p.token)}
                          className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold text-blue-800 bg-blue-50 hover:bg-blue-100 border border-blue-200 rounded transition-colors whitespace-nowrap"
                        >
                          <Plus className="w-3 h-3" />
                          Add Order
                        </button>
                      </div>
                    </div>
                  ))}
                </div>
              )}
            </div>
          </div>
        )}
      </div>

      <div ref={printAreaRef} className="print-a4-single-page">
        <DemandMatrixTable
          matrix={matrix}
          cleanedData={cleanedData}
          archive={archive}
          fgStock={fgStock}
          fgDeductionMode={fgDeductionMode}
          fgBaselineAt={fgBaselineAt}
          logisticsMeta={logisticsMeta}
          defaultBagWeightKg={defaultBagWeightKg}
          editable={!matrix.isMultiDemand && !isDemandLocked}
          onQuantityChange={onQuantityChange}
          onSalesOrderChange={onSalesOrderChange}
          onMoveRow={onMoveRow}
          onDeleteRow={onDeleteRow}
          onDeleteColumn={onDeleteColumn}
          selectedRows={selectedRows}
          onToggleRowSelect={handleToggleRowSelect}
          showUniqueQr={showQrOnDemands}
          onOpenQrDownload={onOpenQrDownload}
        />
      </div>
    </div>
  );
};
