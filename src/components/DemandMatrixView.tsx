import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  ArrowDown,
  ArrowRightLeft,
  ArrowUp,
  BookmarkPlus,
  Bot,
  Check,
  CheckCircle2,
  ClipboardList,
  Clock,
  Copy,
  Download,
  ExternalLink,
  Factory,
  FileSpreadsheet,
  FileText,
  GitFork,
  GripVertical,
  History,
  Layers,
  Link2,
  List,
  Lock,
  MessageSquareText,
  PanelLeftOpen,
  PanelTop,
  Palette,
  Pencil,
  Play,
  Plus,
  Printer,
  QrCode,
  Receipt,
  Save,
  Scale,
  ScanLine,
  Scissors,
  Search,
  Send,
  ShieldAlert,
  ShieldCheck,
  SlidersHorizontal,
  Stamp,
  Trash2,
  Truck,
  Undo2,
  Unlock,
  Wrench,
  X,
} from 'lucide-react';
import {
  DispatchChannel,
  AdjacentRoutePair,
  AgencyRule,
  ArchiveRecord,
  CleanedOrderRow,
  CustomDemandFieldDef,
  CustomDispatchRule,
  CustomMessageTemplate,
  DayCloseRecord,
  DemandLogisticsMeta,
  DemandMatrixData,
  DockStageId,
  FgDeductionMode,
  FgProductionReceipt,
  FgStockItem,
  MillPipelineBatch,
  OverQtyInfo,
  PartyRouteMasterEntry,
  ShortNameAliases,
  VariantShortageInfo,
  VehicleDirectoryEntry,
  WorkspaceBrandingConfig,
} from '../types/demand';
import {
  getMaterialShortLabel,
  getPartyShortLabel,
  isHoldPlaceholderVehicle,
} from '../utils/dispatchExtras';
import { getDisplayBrandName } from '../utils/documentBranding';
import { copyTextToClipboard, uniqueNonEmpty } from '../utils/clipboard';
import {
  buildDemandDistChannelStyleMap,
  buildDemandPlantStyleMap,
  getDemandColorTheme,
  normalizeBadgePlantCode,
  normalizeDistChannelCode,
  splitRowPlantCodes,
} from '../utils/colorEngine';
import {
  buildOrderPlanKey,
  buildPartyTransporterDispatchSummary,
  buildPlannedQtyMap,
  buildSapVl01nGridText,
  buildSapVl01nVbsScript,
  computeMatrixCellOpenAvailMap,
  computeMatrixVariantShortages,
  computeMatrixWeightSummary,
  computeOverOpenQtyMap,
  enrichMatrixOrderMetadata,
  extractAgency,
  formatDispatchChannelLabel,
  formatDisplayDate,
  isArchiveDeducted,
  normalizeDateIso,
  normalizePlantCode,
  normalizeSkuKey,
  parseClipboardQuantityGrid,
  parseUnitWeightKg,
  routeMatches,
  summarizeRowPlants,
} from '../utils/demandEngine';
import {
  buildCreditAlertLookup,
  buildPartyDispatchWhatsAppText,
  buildTransporterDispatchMemo,
  buildWhatsAppDispatchSlip,
  buildWhatsAppShareUrl,
  computeElapsedLabel,
  CreditAlertInfo,
  enrichVariantShortagesWithPipeline,
  suggestUnderLoadTopupParties,
} from '../utils/opsEngine';
import {
  evaluateCustomRulesForMatrix,
  renderCustomTemplate,
} from '../utils/customBuilderEngine';
import {
  computeDemandQrFingerprint,
  generateDemandDownloadQr,
  renderModulesToSvgDataUrl,
} from '../utils/demandQr';
import { downloadDemandPdf } from '../utils/demandPdf';
import { fitDemandSheetForPrint, resetPrintableElementVars } from '../utils/printAutoFit';
import { buildKnownVehicleSuggestions } from '../utils/partyVehicleCatalog';
import {
  getSoCopyProgress,
  markSalesOrdersCopied,
  normalizeSalesOrderKey,
  useCopiedSalesOrders,
} from '../utils/soCopyTracker';
import { CopyableValue, QuickCopyButton } from './CopyableValue';
import { EditDemandMatrixRowModal, MatrixRowEditPayload } from './EditDemandLineModal';
import { TruckLoadGauge, TruckStageTrack, VerifiedStampBadge } from './VisualEffects';
import { playSoundFx } from '../utils/soundFx';
import {
  analyzeDemandSanityIssues,
  analyzeVa05DemandImpacts,
  evaluateAccuracyGate,
  loadAccuracyGateLock,
  saveAccuracyGateLock,
  Va05DemandImpact,
} from '../utils/sanityGuard';
import {
  buildDemandHideClassNames,
  clampPrintNum as clampNum,
  DEFAULT_DEMAND_PRINT_SETTINGS,
  DEMAND_FONT_FAMILY_OPTIONS,
  DEMAND_PRINT_SETTINGS_EVENT,
  DEMAND_PRINT_SETTINGS_STORAGE_KEY,
  DemandFontFamily,
  DemandPrintSettings,
  loadDemandPrintSettings,
  normalizeDemandFontFamily,
} from '../utils/demandPrintSettings';

export interface DemandHeaderEditPayload {
  vehicleNo: string;
  route: string;
  dateTime: string;
  planChannel: DispatchChannel;
  posCode: string;
  applyRouteToRows?: boolean;
}

export interface InlineMatrixRowPatch {
  vehicleNo?: string;
  route?: string;
  agNo?: string;
  drCode?: string;
  salesOrder?: string;
  orderDate?: string;
  distributionChannel?: string;
  plantCode?: string;
  partyName?: string;
  channel?: DispatchChannel;
  posCode?: string;
}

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
  onBatchQuantityUpdates?: (updates: Array<{ rowIndex: number; prodKey: string; newQty: number }>) => void;
  onSalesOrderChange?: (rowIndex: number, newSo: string) => void;
  onInlineRowFieldChange?: (rowIndex: number, patch: InlineMatrixRowPatch) => void;
  onFillRowFieldDown?: (startRowIndex: number, patch: InlineMatrixRowPatch) => void;
  onEditRow?: (rowIndex: number, payload: MatrixRowEditPayload) => void;
  onLoadDemand?: (demandId: string) => void;
  onMoveRow?: (rowIndex: number, direction: -1 | 1) => void;
  onReorderRow?: (fromIdx: number, toIdx: number) => void;
  onDeleteRow?: (rowIndex: number) => void;
  onDeleteColumn?: (prodKey: string) => void;
  onEditColumn?: (prodKey: string, nextMaterialCode: string, nextProductDescription: string) => void;
  selectedRows?: Set<number>;
  onToggleRowSelect?: (rowIndex: number) => void;
  compact?: boolean;
  freezePanes?: boolean;
  baselineMatrix?: DemandMatrixData | null;
  onOpenPartyHistory?: (target: { drCode?: string; agNo?: string; partyName?: string }) => void;
  showUniqueQr?: boolean;
  bwPrint?: boolean;
  partyRouteMaster?: PartyRouteMasterEntry[];
  onOpenQrDownload?: () => void;
  onOpenEditHeader?: () => void;
  onDeleteDemand?: () => void;
  branding?: WorkspaceBrandingConfig;
  customFields?: CustomDemandFieldDef[];
  shortNameAliases?: ShortNameAliases;
}

type InlineEditField = 'veh' | 'route' | 'ag' | 'dr' | 'so' | 'soDate' | 'distCh' | 'plant' | 'party' | 'remark';

export const DemandMatrixTable: React.FC<DemandMatrixTableProps> = React.memo(({
  matrix: rawMatrix,
  cleanedData,
  archive = [],
  fgStock = [],
  fgDeductionMode = 'UNPUNCHED',
  fgBaselineAt = '',
  logisticsMeta,
  defaultBagWeightKg = 50,
  editable = false,
  onQuantityChange,
  onBatchQuantityUpdates,
  onSalesOrderChange,
  onInlineRowFieldChange,
  onFillRowFieldDown,
  onEditRow,
  onLoadDemand,
  onMoveRow,
  onReorderRow,
  onDeleteRow,
  onDeleteColumn,
  onEditColumn,
  selectedRows,
  onToggleRowSelect,
  compact = false,
  freezePanes = false,
  baselineMatrix = null,
  onOpenPartyHistory,
  showUniqueQr = false,
  bwPrint = true,
  partyRouteMaster = [],
  onOpenQrDownload,
  onOpenEditHeader,
  onDeleteDemand,
  branding,
  customFields = [],
  shortNameAliases,
}) => {
  const matrix = useMemo(
    () => enrichMatrixOrderMetadata(rawMatrix, cleanedData, archive),
    [rawMatrix, cleanedData, archive]
  );
  const isMatrixObdPunched = useMemo(() => {
    if (matrix.isMultiDemand) return false;
    const idUp = matrix.demandId.trim().toUpperCase();
    return archive.some(
      (r) =>
        r.demandId.trim().toUpperCase() === idUp &&
        (Boolean((r.sapObdNo || '').trim()) ||
          (r.status || '').trim().toUpperCase().includes('PUNCHED'))
    );
  }, [matrix.isMultiDemand, matrix.demandId, archive]);
  const [editingCell, setEditingCell] = useState<{
    rowIndex: number;
    field: InlineEditField;
  } | null>(null);
  const [cellDraft, setCellDraft] = useState('');
  const [editingColKey, setEditingColKey] = useState<string | null>(null);
  const [colMatDraft, setColMatDraft] = useState('');
  const [colDescDraft, setColDescDraft] = useState('');
  const [channelDraft, setChannelDraft] = useState<DispatchChannel>('STANDARD');
  const [posDraft, setPosDraft] = useState('');
  const [editingModalRowIdx, setEditingModalRowIdx] = useState<number | null>(null);
  const [inlineQrUrl, setInlineQrUrl] = useState('');
  const [inlineQrError, setInlineQrError] = useState(false);
  const [dragRowIdx, setDragRowIdx] = useState<number | null>(null);
  const [dragOverIdx, setDragOverIdx] = useState<number | null>(null);
  const [focusPlantCode, setFocusPlantCode] = useState<string | null>(null);
  const [focusDistCh, setFocusDistCh] = useState<string | null>(null);
  const { copiedSos, markCopied, markManyCopied, resetCopied } = useCopiedSalesOrders();

  useEffect(() => {
    setEditingCell(null);
    setCellDraft('');
    setEditingColKey(null);
    setColMatDraft('');
    setColDescDraft('');
    setEditingModalRowIdx(null);
    setDragRowIdx(null);
    setDragOverIdx(null);
    setFocusPlantCode(null);
    setFocusDistCh(null);
  }, [matrix.demandId]);

  const canInlineEditField = editable && Boolean(onInlineRowFieldChange || onSalesOrderChange);

  const startInlineEdit = (
    rowIndex: number,
    field: InlineEditField,
    row: DemandMatrixData['rows'][number]
  ) => {
    setEditingCell({ rowIndex, field });
    if (field === 'veh') setCellDraft(row.vehicleNo || '');
    else if (field === 'route') setCellDraft(row.route || '');
    else if (field === 'ag') setCellDraft(row.agNo || '');
    else if (field === 'dr') setCellDraft(row.drCode || '');
    else if (field === 'so') setCellDraft(row.salesOrder || '');
    else if (field === 'soDate') {
      const iso = normalizeDateIso(row.orderDate) || (row.orderDate || '').trim();
      setCellDraft(iso);
    }
    else if (field === 'distCh') setCellDraft(row.distributionChannel || '');
    else if (field === 'plant')
      setCellDraft(summarizeRowPlants(row.plantCodes, row.quantities, row.plantCode));
    else if (field === 'party') setCellDraft(row.partyName || '');
    else if (field === 'remark') {
      setChannelDraft((row.channel || 'STANDARD') as DispatchChannel);
      setPosDraft(row.posCode || '');
    }
  };

  const commitInlineEdit = (rowIndex: number, field: InlineEditField) => {
    if (onInlineRowFieldChange) {
      if (field === 'veh') onInlineRowFieldChange(rowIndex, { vehicleNo: cellDraft });
      else if (field === 'route') onInlineRowFieldChange(rowIndex, { route: cellDraft });
      else if (field === 'ag') onInlineRowFieldChange(rowIndex, { agNo: cellDraft });
      else if (field === 'dr') onInlineRowFieldChange(rowIndex, { drCode: cellDraft });
      else if (field === 'so') onInlineRowFieldChange(rowIndex, { salesOrder: cellDraft });
      else if (field === 'soDate') {
        const iso = normalizeDateIso(cellDraft) || cellDraft.trim();
        onInlineRowFieldChange(rowIndex, { orderDate: iso });
      }
      else if (field === 'distCh') onInlineRowFieldChange(rowIndex, { distributionChannel: cellDraft });
      else if (field === 'plant') onInlineRowFieldChange(rowIndex, { plantCode: cellDraft });
      else if (field === 'party') onInlineRowFieldChange(rowIndex, { partyName: cellDraft });
      else if (field === 'remark') {
        onInlineRowFieldChange(rowIndex, {
          channel: channelDraft,
          posCode: channelDraft === 'POS' ? posDraft : '',
        });
      }
    } else if (field === 'so' && onSalesOrderChange) {
      onSalesOrderChange(rowIndex, cellDraft);
    }
    setEditingCell(null);
  };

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

  const cellOpenAvailMap = useMemo(
    () => (editable ? computeMatrixCellOpenAvailMap(matrix, cleanedData, archive) : new Map<string, number>()),
    [editable, matrix, cleanedData, archive]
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

  const activeHeaderCustomFields = useMemo(
    () =>
      customFields.filter(
        (cf) =>
          cf.enabled &&
          cf.showOnDemandHeader &&
          Boolean((logisticsMeta?.customValues?.[cf.id] || '').trim())
      ),
    [customFields, logisticsMeta?.customValues]
  );

  const hasGatePassInfo = Boolean(
    logisticsMeta &&
      (logisticsMeta.driverName.trim() ||
        logisticsMeta.driverMobile.trim() ||
        logisticsMeta.transporterName.trim() ||
        logisticsMeta.lrChallanNo.trim() ||
        activeHeaderCustomFields.length > 0)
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

  const soCopyProgress = useMemo(
    () => getSoCopyProgress(uniqueMatrixSalesOrders, copiedSos),
    [uniqueMatrixSalesOrders, copiedSos]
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

  const uniqueMatrixDrCodes = useMemo(
    () => uniqueNonEmpty(matrix.rows.map((r) => r.drCode)),
    [matrix.rows]
  );

  const plantStyleMap = useMemo(() => buildDemandPlantStyleMap(matrix.rows), [matrix.rows]);
  const distStyleMap = useMemo(() => buildDemandDistChannelStyleMap(matrix.rows), [matrix.rows]);

  const { plantLegendTotals, distLegendTotals } = useMemo(() => {
    const pTotals = new Map<string, number>();
    const dTotals = new Map<string, number>();
    matrix.rows.forEach((row) => {
      const distKey = normalizeDistChannelCode(row.distributionChannel);
      let rowSum = 0;
      matrix.products.forEach((prod) => {
        const q = Number(row.quantities[prod.key]) || 0;
        if (q <= 0) return;
        rowSum += q;
        const cellPlant = normalizeBadgePlantCode(row.plantCodes?.[prod.key] || row.plantCode);
        if (cellPlant && !cellPlant.includes('/')) {
          pTotals.set(cellPlant, (pTotals.get(cellPlant) || 0) + q);
        } else {
          const rowPlants = splitRowPlantCodes(row.plantCode);
          if (rowPlants.length === 1) {
            pTotals.set(rowPlants[0], (pTotals.get(rowPlants[0]) || 0) + q);
          }
        }
      });
      if (distKey && rowSum > 0) {
        dTotals.set(distKey, (dTotals.get(distKey) || 0) + rowSum);
      }
    });
    const plantLegendTotals = Array.from(plantStyleMap.values()).map((st) => ({
      style: st,
      qty: pTotals.get(st.code) || 0,
    }));
    const distLegendTotals = Array.from(distStyleMap.values()).map((st) => ({
      style: st,
      qty: dTotals.get(st.code) || 0,
    }));
    return { plantLegendTotals, distLegendTotals };
  }, [matrix.rows, matrix.products, plantStyleMap, distStyleMap]);

  const creditAlertLookup = useMemo(() => buildCreditAlertLookup(cleanedData), [cleanedData]);

  const rowCreditAlerts = useMemo(() => {
    const map = new Map<
      number,
      { alert: CreditAlertInfo; label: string; detail: string; isBlock: boolean }
    >();
    const hitParties: Array<{
      partyName: string;
      drCode: string;
      label: string;
      isBlock: boolean;
    }> = [];
    const seenParty = new Set<string>();
    matrix.rows.forEach((row, rIdx) => {
      const candidates = [row.drCode, row.agNo, row.posCode || '', row.salesOrder]
        .map((s) => (s || '').trim().toUpperCase())
        .filter(Boolean);
      let found: CreditAlertInfo | undefined;
      for (const tok of candidates) {
        const hit = creditAlertLookup.get(tok);
        if (hit) {
          found = hit;
          break;
        }
      }
      if (found) {
        const isBlock =
          Boolean(found.creditBlock) &&
          !found.creditBlock.toLowerCase().startsWith('overdue');
        const labelParts: string[] = [];
        if (found.creditBlock) labelParts.push(found.creditBlock);
        if (found.overdueDays > 0 && !found.creditBlock.includes(`${found.overdueDays}d`)) {
          labelParts.push(`OD ${found.overdueDays}d`);
        }
        const label = labelParts.join(' · ') || 'Credit Alert';
        const detail = `${label}${
          found.overdueAmount > 0
            ? ` · Overdue ₹${found.overdueAmount.toLocaleString('en-IN')}`
            : ''
        }`;
        map.set(rIdx, { alert: found, label, detail, isBlock });
        const partyKey = `${(row.drCode || row.agNo || row.partyName).toUpperCase()}||${label}`;
        if (!seenParty.has(partyKey)) {
          seenParty.add(partyKey);
          hitParties.push({
            partyName: row.partyName,
            drCode: row.drCode || row.agNo || row.salesOrder,
            label,
            isBlock,
          });
        }
      }
    });
    return { map, hitParties };
  }, [matrix.rows, creditAlertLookup]);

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

  const baselineRowByIndex = useMemo(() => {
    if (
      !baselineMatrix ||
      matrix.isMultiDemand ||
      baselineMatrix.demandId.trim().toUpperCase() !== matrix.demandId.trim().toUpperCase()
    ) {
      return null;
    }
    const occCount = new Map<string, number>();
    const baseByKey = new Map<string, DemandMatrixData['rows'][number]>();
    for (const bRow of baselineMatrix.rows) {
      const baseId = (bRow.orderKey || `${bRow.drCode}_${bRow.salesOrder}`).toUpperCase();
      const occ = occCount.get(baseId) || 0;
      occCount.set(baseId, occ + 1);
      baseByKey.set(`${baseId}__${occ}`, bRow);
    }
    const curOcc = new Map<string, number>();
    return matrix.rows.map((row) => {
      const baseId = (row.orderKey || `${row.drCode}_${row.salesOrder}`).toUpperCase();
      const occ = curOcc.get(baseId) || 0;
      curOcc.set(baseId, occ + 1);
      return baseByKey.get(`${baseId}__${occ}`) || null;
    });
  }, [baselineMatrix, matrix]);

  return (
    <div
      className={`${bwPrint ? 'print-bw ' : ''}gd-demand-matrix-print bg-white border border-slate-200 rounded-lg overflow-hidden`}
    >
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
          {!matrix.isMultiDemand && (() => {
            const st = logisticsMeta?.dockStage || 'PLANNED';
            const badgeCfg: Record<DockStageId, { label: string; cls: string }> = {
              PLANNED: { label: '1. Planned', cls: 'bg-slate-800 text-white border-slate-900' },
              GATE_IN: { label: '2. Gate In', cls: 'bg-sky-700 text-white border-sky-800' },
              LOADING: { label: '3. Loading', cls: 'bg-blue-700 text-white border-blue-800' },
              KANTA: { label: '4. At Kanta', cls: 'bg-amber-600 text-white border-amber-700' },
              OUT: { label: '5. Gate OUT', cls: 'bg-emerald-700 text-white border-emerald-800' },
            };
            const cfg = badgeCfg[st] || badgeCfg.PLANNED;
            return (
              <span
                className={`no-print inline-flex items-center gap-1 px-2 py-0.5 rounded border text-[10px] font-bold uppercase tracking-wide ${cfg.cls}`}
              >
                {cfg.label}
                {(Number(logisticsMeta?.kantaNetMt) || 0) > 0 && (
                  <span className="font-mono-num opacity-90">
                    · {Number(logisticsMeta?.kantaNetMt).toFixed(2)}T
                  </span>
                )}
              </span>
            );
          })()}
          {editable && onOpenEditHeader && (
            <button
              type="button"
              onClick={onOpenEditHeader}
              title="Edit Vehicle No, Route, Date/Time, Plan Channel & POS Code [Alt+Shift+H]"
              className="no-print inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold text-blue-900 bg-white/95 hover:bg-blue-50 border border-blue-400 rounded shadow-2xs transition-colors"
            >
              <Pencil className="w-3 h-3 text-blue-700" />
              Edit Header
            </button>
          )}
          {!matrix.isMultiDemand && onDeleteDemand && (
            <button
              type="button"
              onClick={onDeleteDemand}
              title="Delete this entire Demand and restore open quantities"
              className="no-print inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold text-red-800 bg-white/95 hover:bg-red-50 border border-red-300 rounded shadow-2xs transition-colors"
            >
              <Trash2 className="w-3 h-3 text-red-700" />
              Delete Header
            </button>
          )}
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
        {!compact && weightSummary.totalMt > 0 && (logisticsMeta?.truckCapacityMt || 0) > 0 && (
          <div className="no-print w-full pt-1.5 border-t border-black/10">
            <TruckLoadGauge
              totalMt={weightSummary.totalMt}
              capacityMt={logisticsMeta?.truckCapacityMt || 0}
              totalBags={grandTotal}
              maxBags={logisticsMeta?.maxBags || 0}
            />
          </div>
        )}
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
          {activeHeaderCustomFields.map((cf) => {
            const val = (logisticsMeta.customValues?.[cf.id] || '').trim();
            if (!val) return null;
            return (
              <span key={cf.id}>
                {cf.label}: <strong className="font-semibold">{val}</strong>
              </span>
            );
          })}
        </div>
      )}

      {/* Alert Summary Line (only shown when alerts exist) */}
      {(multiSoCount > 0 ||
        overQtyMap.size > 0 ||
        weightSummary.isOverloaded ||
        (!isMatrixObdPunched && shortVariantsOnly.length > 0) ||
        (logisticsMeta?.createdShortVariants && logisticsMeta.createdShortVariants.length > 0) ||
        rowCreditAlerts.hitParties.length > 0) && (
        <div className="px-4 py-2 bg-slate-50 border-b border-slate-200 space-y-1.5 text-xs">
          <div className="flex flex-wrap items-center gap-4">
            {weightSummary.isOverloaded && (
              <span className="gd-radar-pulse inline-flex items-center gap-1.5 px-2 py-0.5 rounded bg-red-50 border border-red-300 text-red-800 font-semibold">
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
          {rowCreditAlerts.hitParties.length > 0 && (
            <div className="no-print gd-radar-pulse flex flex-wrap items-center gap-x-3 gap-y-1 text-red-900 bg-red-50 border border-red-200 rounded px-2.5 py-1.5 font-medium">
              <span className="inline-flex items-center gap-1.5 font-bold text-red-800">
                <AlertTriangle className="w-3.5 h-3.5 text-red-600 shrink-0" />
                SAP Credit-Block / Overdue ({rowCreditAlerts.hitParties.length}):
              </span>
              {rowCreditAlerts.hitParties.map((item) => (
                <span
                  key={`${item.drCode}_${item.partyName}`}
                  className="inline-flex items-center gap-1 px-1.5 py-0.5 rounded bg-white border border-red-300 text-[11px] font-semibold text-red-900"
                >
                  <span>{item.partyName}</span>
                  <span className="font-mono-num text-red-700">({item.label})</span>
                </span>
              ))}
            </div>
          )}
          {!isMatrixObdPunched && shortVariantsOnly.length > 0 && (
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
          {logisticsMeta?.createdShortVariants &&
            logisticsMeta.createdShortVariants.length > 0 &&
            (isMatrixObdPunched || shortVariantsOnly.length === 0) && (
              <div className="flex flex-wrap items-center gap-x-3 gap-y-1 px-2.5 py-1.5 rounded bg-amber-50/80 border border-amber-200 text-amber-950 font-medium">
                <span className="inline-flex items-center gap-1.5 font-semibold text-amber-900">
                  <Check className="w-3.5 h-3.5 text-emerald-700 shrink-0" />
                  {isMatrixObdPunched
                    ? 'OBD Cleared · Short at Creation Identity'
                    : 'Short at Creation Identity'}{' '}
                  ({logisticsMeta.createdShortVariants.length}):
                </span>
                {logisticsMeta.createdShortVariants.map((sv) => (
                  <span
                    key={sv.materialCode}
                    className="inline-flex items-center gap-1 px-1.5 py-0.5 rounded bg-white border border-amber-300 font-mono-num text-[11px] text-slate-800"
                    title={`Demand creation time par ye variant short tha (Need ${sv.demandQty} / FG Avail ${sv.availQty})`}
                  >
                    <span>
                      {sv.productDescription} ({sv.materialCode})
                    </span>
                    <strong className="text-amber-900">
                      Was Short −{sv.shortQty}
                    </strong>
                    <span className="text-slate-500">
                      ({sv.demandQty}/{sv.availQty})
                    </span>
                  </span>
                ))}
              </div>
            )}
        </div>
      )}

      {/* Sales Order Copy Progress & Next-SO Highlight Tracker */}
      {uniqueMatrixSalesOrders.length > 0 && (
        <div className="no-print px-4 py-2 bg-amber-50/60 border-b border-amber-200/80 flex flex-wrap items-center justify-between gap-2 text-xs">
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
                title="Copy next uncopied Sales Order & highlight the next one [Alt+N]"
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
                onClick={() => resetCopied(uniqueMatrixSalesOrders)}
                title="Reset copied SO highlights for this demand [Alt+Shift+Z]"
                className="inline-flex items-center gap-1 px-2 py-1 text-xs font-medium text-slate-700 hover:text-slate-900 bg-white border border-slate-300 hover:bg-slate-50 rounded-md whitespace-nowrap"
              >
                <Undo2 className="w-3 h-3" />
                Reset SO Marks
                <kbd className="hidden sm:inline-block px-1 text-[10px] font-mono-num opacity-70 bg-slate-100 border border-slate-300 rounded">
                  Alt+Shift+Z
                </kbd>
              </button>
            )}
          </div>
        </div>
      )}

      {/* Plant Code & Distribution Channel Color Legend / Quick Focus Bar */}
      {(plantLegendTotals.length > 0 || distLegendTotals.length > 0) && (
        <div className="no-print px-4 py-2 bg-slate-50/90 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2 text-[11px]">
          <div className="flex flex-wrap items-center gap-x-4 gap-y-1.5">
            {plantLegendTotals.length > 0 && (
              <div className="flex flex-wrap items-center gap-1.5">
                <span className="font-semibold text-slate-600 uppercase tracking-wide text-[10px]">
                  Plants ({plantLegendTotals.length}):
                </span>
                {plantLegendTotals.map(({ style, qty }) => {
                  const isActive = focusPlantCode === style.code;
                  return (
                    <button
                      key={`leg_p_${style.code}`}
                      type="button"
                      onClick={() =>
                        setFocusPlantCode((prev) => (prev === style.code ? null : style.code))
                      }
                      title={`Plant ${style.code} (Code: ${style.shortCode}) · ${qty} units — Click to highlight`}
                      style={{
                        backgroundColor: style.bgCss,
                        color: style.textCss,
                        borderColor: isActive ? style.dotCss : style.borderCss,
                      }}
                      className={`inline-flex items-center gap-1 px-1.5 py-0.5 rounded border font-mono-num font-bold transition-all ${
                        isActive ? 'ring-2 ring-offset-1 ring-slate-900' : 'hover:opacity-90'
                      }`}
                    >
                      <span
                        className="inline-block w-2 h-2 rounded-xs shrink-0"
                        style={{ backgroundColor: style.dotCss }}
                      />
                      <span>{style.shortCode}</span>
                      <span className="opacity-70">·</span>
                      <span>{style.code}</span>
                      {qty > 0 && <span className="opacity-80 font-semibold">({qty})</span>}
                    </button>
                  );
                })}
              </div>
            )}
            {distLegendTotals.length > 0 && (
              <div className="flex flex-wrap items-center gap-1.5">
                <span className="font-semibold text-slate-600 uppercase tracking-wide text-[10px]">
                  Dist. Chl ({distLegendTotals.length}):
                </span>
                {distLegendTotals.map(({ style, qty }) => {
                  const isActive = focusDistCh === style.code;
                  return (
                    <button
                      key={`leg_d_${style.code}`}
                      type="button"
                      onClick={() =>
                        setFocusDistCh((prev) => (prev === style.code ? null : style.code))
                      }
                      title={`Distribution Channel ${style.code} · ${qty} units — Click to highlight`}
                      style={{
                        backgroundColor: style.bgCss,
                        color: style.textCss,
                        borderColor: isActive ? style.dotCss : style.borderCss,
                      }}
                      className={`inline-flex items-center gap-1 px-1.5 py-0.5 rounded border font-mono-num font-bold transition-all ${
                        isActive ? 'ring-2 ring-offset-1 ring-slate-900' : 'hover:opacity-90'
                      }`}
                    >
                      <span
                        className="inline-block w-2 h-2 rounded-xs shrink-0"
                        style={{ backgroundColor: style.dotCss }}
                      />
                      <span>DC {style.code}</span>
                      {qty > 0 && <span className="opacity-80 font-semibold">({qty})</span>}
                    </button>
                  );
                })}
              </div>
            )}
          </div>
          {(focusPlantCode || focusDistCh) && (
            <button
              type="button"
              onClick={() => {
                setFocusPlantCode(null);
                setFocusDistCh(null);
              }}
              className="px-2 py-0.5 text-[10px] font-semibold bg-white border border-slate-300 text-slate-700 hover:bg-slate-100 rounded"
            >
              Show All
            </button>
          )}
        </div>
      )}

      {/* High-Density Pivot Table */}
      <div className={freezePanes && !compact ? 'gd-freeze-panes' : 'overflow-x-auto'}>
        <table className="w-full border-collapse text-xs">
          <thead>
            {/* Row 3: Material Codes (individual cells stay perfectly aligned when print toggles hide columns) */}
            <tr style={{ backgroundColor: theme.rowFill, color: theme.rowFont }}>
              <th className="gd-col-sr py-1.5 border-b border-slate-300/80" />
              <th className="gd-col-veh py-1.5 border-b border-slate-300/80" />
              <th className="gd-col-route py-1.5 border-b border-slate-300/80" />
              <th className="gd-col-ag py-1.5 border-b border-slate-300/80" />
              <th className="gd-col-dr py-1.5 border-b border-slate-300/80" />
              <th className="gd-col-so py-1.5 border-b border-slate-300/80" />
              <th className="gd-col-so-date py-1.5 border-b border-slate-300/80" />
              <th className="gd-col-dist-ch py-1.5 border-b border-slate-300/80" />
              <th className="gd-col-plant py-1.5 border-b border-slate-300/80" />
              <th className="gd-col-party px-2.5 py-1.5 text-right font-semibold border-b border-r border-slate-300/80 whitespace-nowrap">
                Material Code →
              </th>
              {matrix.products.map((prod) => (
                <th
                  key={`mc_${prod.key}`}
                  className="gd-col-sku-code px-2 py-1.5 text-center font-mono-num font-semibold border-b border-r border-slate-300/80 whitespace-nowrap"
                >
                  {editable && onEditColumn && editingColKey === prod.key ? (
                    <form
                      className="no-print flex flex-col gap-1 items-stretch text-left min-w-[132px]"
                      onSubmit={(e) => {
                        e.preventDefault();
                        onEditColumn(prod.key, colMatDraft, colDescDraft);
                        setEditingColKey(null);
                      }}
                    >
                      <input
                        type="text"
                        autoFocus
                        value={colMatDraft}
                        onChange={(e) => setColMatDraft(e.target.value.toUpperCase())}
                        onKeyDown={(e) => {
                          if (e.key === 'Escape') {
                            e.stopPropagation();
                            setEditingColKey(null);
                          }
                        }}
                        placeholder="Material Code"
                        className="w-full px-1.5 py-0.5 text-[11px] font-mono-num uppercase bg-white text-slate-900 border border-blue-500 rounded focus:outline-none focus:ring-1 focus:ring-blue-600"
                      />
                      <input
                        type="text"
                        value={colDescDraft}
                        onChange={(e) => setColDescDraft(e.target.value)}
                        onKeyDown={(e) => {
                          if (e.key === 'Escape') {
                            e.stopPropagation();
                            setEditingColKey(null);
                          }
                        }}
                        placeholder="Product Name"
                        className="w-full px-1.5 py-0.5 text-[10px] font-sans bg-white text-slate-900 border border-blue-400 rounded focus:outline-none focus:ring-1 focus:ring-blue-600"
                      />
                      <div className="flex items-center justify-end gap-1">
                        <button
                          type="submit"
                          title="Save Material Code & Name"
                          className="inline-flex items-center gap-0.5 px-1.5 py-0.5 text-[10px] font-semibold rounded bg-blue-700 text-white hover:bg-blue-800"
                        >
                          <Check className="w-3 h-3" />
                          Save
                        </button>
                        <button
                          type="button"
                          onClick={() => setEditingColKey(null)}
                          title="Cancel"
                          className="p-0.5 rounded text-slate-600 hover:bg-black/10"
                        >
                          <X className="w-3 h-3" />
                        </button>
                      </div>
                    </form>
                  ) : (
                    <div className="inline-flex flex-wrap items-center justify-center gap-1">
                      <CopyableValue
                        value={prod.materialCode}
                        label="Material Code"
                        className="font-mono-num font-semibold"
                      />
                      {(() => {
                        const shortMat = getMaterialShortLabel(prod.materialCode, shortNameAliases);
                        return shortMat ? (
                          <span className="no-print px-1 py-0.2 rounded bg-violet-100 border border-violet-300 text-violet-900 font-mono-num text-[9px] font-bold">
                            {shortMat}
                          </span>
                        ) : null;
                      })()}
                      {editable && onEditColumn && (
                        <button
                          type="button"
                          onClick={() => {
                            setEditingColKey(prod.key);
                            setColMatDraft(prod.materialCode || '');
                            setColDescDraft(prod.productDescription || '');
                          }}
                          title={`Edit Material Code & Name (${prod.materialCode})`}
                          aria-label={`Edit column ${prod.materialCode}`}
                          className="no-print p-0.5 rounded hover:bg-white/80 text-slate-600 hover:text-blue-800 transition-colors"
                        >
                          <Pencil className="w-3 h-3" />
                        </button>
                      )}
                      {editable && onDeleteColumn && (
                        <button
                          type="button"
                          onClick={() => onDeleteColumn(prod.key)}
                          title={`Delete column ${prod.materialCode} (${prod.productDescription})`}
                          aria-label={`Delete column ${prod.materialCode}`}
                          className="no-print p-0.5 rounded hover:bg-red-200/90 text-red-800 transition-colors"
                        >
                          <Trash2 className="w-3 h-3" />
                        </button>
                      )}
                    </div>
                  )}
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
              <th className="gd-col-sr px-1.5 py-2 text-center font-semibold border-b border-r border-white/20 min-w-[46px]">
                SR
              </th>
              <th className="gd-col-veh px-2 py-2 text-left font-semibold border-b border-r border-white/20 min-w-[96px] whitespace-nowrap">
                Vehicle No
              </th>
              <th className="gd-col-route px-1.5 py-2 text-center font-semibold border-b border-r border-white/20 min-w-[58px] whitespace-nowrap">
                Route
              </th>
              <th className="gd-col-ag px-1.5 py-2 text-center font-semibold border-b border-r border-white/20 min-w-[58px] whitespace-nowrap">
                AG No
              </th>
              <th className="gd-col-dr px-2 py-2 text-left font-semibold border-b border-r border-white/20 min-w-[100px] whitespace-nowrap">
                <div className="inline-flex items-center gap-1">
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
              <th className="gd-col-so px-2 py-2 text-left font-semibold border-b border-r border-white/20 min-w-[118px] whitespace-nowrap">
                <div className="inline-flex items-center gap-1">
                  <span>Sales Order</span>
                  {uniqueMatrixSalesOrders.length > 0 && (
                    <button
                      type="button"
                      onClick={async () => {
                        const ok = await copyTextToClipboard(
                          uniqueMatrixSalesOrders.join('\n'),
                          `All Sales Orders (${uniqueMatrixSalesOrders.length})`
                        );
                        if (ok) markManyCopied(uniqueMatrixSalesOrders);
                      }}
                      title={`Copy all ${uniqueMatrixSalesOrders.length} Sales Orders in this table (1 per line for SAP) [Alt+C]`}
                      className="no-print p-0.5 rounded bg-white/15 hover:bg-white/30 text-white transition-colors"
                    >
                      <Copy className="w-3 h-3" />
                    </button>
                  )}
                </div>
              </th>
              <th className="gd-col-so-date px-2 py-2 text-center font-semibold border-b border-r border-white/20 min-w-[82px] whitespace-nowrap">
                SO Date
              </th>
              <th className="gd-col-dist-ch px-2 py-2 text-center font-semibold border-b border-r border-white/20 min-w-[70px] whitespace-nowrap">
                Dist. Chl
              </th>
              <th className="gd-col-plant px-2 py-2 text-center font-semibold border-b border-r border-white/20 min-w-[64px] whitespace-nowrap">
                Plant
              </th>
              <th className="gd-col-party px-2 py-2 text-left font-semibold border-b border-r border-white/20 min-w-[168px]">
                Farmer / Party Name
              </th>
              {matrix.products.map((prod) => (
                <th
                  key={`pd_${prod.key}`}
                  onDoubleClick={() => {
                    if (editable && onEditColumn) {
                      setEditingColKey(prod.key);
                      setColMatDraft(prod.materialCode || '');
                      setColDescDraft(prod.productDescription || '');
                    }
                  }}
                  title={
                    editable && onEditColumn
                      ? `${prod.productDescription} (Double-click to edit Material Code / Name)`
                      : prod.productDescription
                  }
                  className="gd-col-sku-desc px-2 py-2 text-center font-semibold border-b border-r border-white/20 min-w-[82px] leading-snug whitespace-normal"
                >
                  <div className="inline-flex items-center justify-center gap-1">
                    <span>{prod.productDescription}</span>
                    {editable && onEditColumn && (
                      <button
                        type="button"
                        onClick={() => {
                          setEditingColKey(prod.key);
                          setColMatDraft(prod.materialCode || '');
                          setColDescDraft(prod.productDescription || '');
                        }}
                        title={`Edit ${prod.materialCode} name or code`}
                        aria-label={`Edit product ${prod.productDescription}`}
                        className="no-print p-0.5 rounded opacity-65 hover:opacity-100 hover:bg-white/20 transition-opacity shrink-0"
                      >
                        <Pencil className="w-2.5 h-2.5" />
                      </button>
                    )}
                  </div>
                </th>
              ))}
              <th className="gd-col-total px-2 py-2 text-right font-semibold border-b border-r border-white/20 min-w-[66px] whitespace-nowrap">
                TOTAL
              </th>
              <th
                className={`gd-col-remark px-2 py-2 text-left font-semibold border-b border-white/20 min-w-[115px] whitespace-nowrap ${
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
              const normSo = normalizeSalesOrderKey(row.salesOrder);
              const soStatus: 'copied' | 'next' | null = !normSo
                ? null
                : copiedSos.has(normSo)
                ? 'copied'
                : soCopyProgress.nextSo === normSo
                ? 'next'
                : null;

              const rowDistCode = normalizeDistChannelCode(row.distributionChannel);
              const rowPlantsList = splitRowPlantCodes(
                summarizeRowPlants(row.plantCodes, row.quantities, row.plantCode)
              );
              const matchesFocusPlant =
                !focusPlantCode || rowPlantsList.includes(focusPlantCode);
              const matchesFocusDist =
                !focusDistCh || rowDistCode === focusDistCh;
              const isRowDimmedByFocus = !(matchesFocusPlant && matchesFocusDist);

              return (
                <tr
                  key={`${row.orderKey}_${rIdx}`}
                  data-demand-row="true"
                  style={{ backgroundColor: rowBg, color: rowColor }}
                  onDragOver={(e) => {
                    if (!editable || !onReorderRow || dragRowIdx === null) return;
                    e.preventDefault();
                    e.dataTransfer.dropEffect = 'move';
                    if (dragOverIdx !== rIdx) setDragOverIdx(rIdx);
                  }}
                  onDrop={(e) => {
                    if (!editable || !onReorderRow || dragRowIdx === null) return;
                    e.preventDefault();
                    if (dragRowIdx !== rIdx) {
                      onReorderRow(dragRowIdx, rIdx);
                    }
                    setDragRowIdx(null);
                    setDragOverIdx(null);
                  }}
                  className={`border-b border-slate-300/70 transition-opacity ${
                    soStatus === 'next' ? 'ring-1 ring-inset ring-amber-500/80' : ''
                  } ${
                    dragOverIdx === rIdx && dragRowIdx !== null && dragRowIdx !== rIdx
                      ? 'ring-2 ring-inset ring-blue-600'
                      : ''
                  } ${dragRowIdx === rIdx ? 'opacity-65' : isRowDimmedByFocus ? 'opacity-35' : ''}`}
                >
                  <td
                    className={`gd-col-sr px-2 ${
                      compact ? 'py-1.5' : 'py-2'
                    } text-center font-mono-num border-r border-slate-300/70 whitespace-nowrap`}
                  >
                    <div className="inline-flex items-center gap-1">
                      {editable && onReorderRow && matrix.rows.length > 1 && (
                        <span
                          draggable
                          onDragStart={(e) => {
                            setDragRowIdx(rIdx);
                            setDragOverIdx(rIdx);
                            e.dataTransfer.effectAllowed = 'move';
                            e.dataTransfer.setData('text/plain', String(rIdx));
                          }}
                          onDragEnd={() => {
                            setDragRowIdx(null);
                            setDragOverIdx(null);
                          }}
                          title="Drag row to reorder loading sequence"
                          className="no-print cursor-grab active:cursor-grabbing text-slate-400 hover:text-slate-700 p-0.5 -ml-1"
                        >
                          <GripVertical className="w-3 h-3" />
                        </span>
                      )}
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
                      {editable && onEditRow && (
                        <button
                          type="button"
                          onClick={() => setEditingModalRowIdx(rIdx)}
                          title={`Edit full line #${rIdx + 1} (${row.partyName})`}
                          aria-label={`Edit demand line ${rIdx + 1}`}
                          className="no-print inline-flex items-center gap-0.5 px-1.5 py-0.5 text-[10px] font-semibold text-blue-800 bg-white/90 hover:bg-blue-50 border border-blue-300 rounded transition-colors ml-0.5"
                        >
                          <Pencil className="w-2.5 h-2.5" />
                          Edit
                        </button>
                      )}
                      {!editable && onLoadDemand && (row.demandId || !matrix.isMultiDemand) && (
                        <button
                          type="button"
                          onClick={() => onLoadDemand(row.demandId || matrix.demandId)}
                          title={`Open ${row.demandId || matrix.demandId} in editable Demand View`}
                          aria-label={`Edit demand ${row.demandId || matrix.demandId}`}
                          className="no-print inline-flex items-center gap-0.5 px-1.5 py-0.5 text-[10px] font-semibold text-blue-800 bg-white/90 hover:bg-blue-50 border border-blue-300 rounded transition-colors ml-0.5"
                        >
                          <Pencil className="w-2.5 h-2.5" />
                          Edit
                        </button>
                      )}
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
                    {canInlineEditField &&
                    onInlineRowFieldChange &&
                    editingCell?.rowIndex === rIdx &&
                    editingCell.field === 'veh' ? (
                      <form
                        className="inline-flex items-center gap-1"
                        onSubmit={(e) => {
                          e.preventDefault();
                          commitInlineEdit(rIdx, 'veh');
                        }}
                      >
                        <input
                          type="text"
                          autoFocus
                          value={cellDraft}
                          onChange={(e) => setCellDraft(e.target.value.toUpperCase())}
                          onKeyDown={(e) => {
                            if (e.key === 'Escape') {
                              e.stopPropagation();
                              setEditingCell(null);
                            } else if (
                              (e.ctrlKey || e.metaKey) &&
                              !e.altKey &&
                              (e.key || '').toLowerCase() === 'd' &&
                              onFillRowFieldDown
                            ) {
                              e.preventDefault();
                              onFillRowFieldDown(rIdx, { vehicleNo: cellDraft });
                              setEditingCell(null);
                            }
                          }}
                          placeholder="Vehicle No"
                          title="Enter to save · Ctrl+D to fill down"
                          className="w-24 px-1.5 py-0.5 text-xs font-mono-num uppercase bg-white text-slate-900 border border-blue-500 rounded focus:outline-none focus:ring-1 focus:ring-blue-600"
                        />
                        <button
                          type="submit"
                          title="Save Vehicle No"
                          className="p-0.5 rounded bg-blue-700 text-white hover:bg-blue-800"
                        >
                          <Check className="w-3 h-3" />
                        </button>
                        {onFillRowFieldDown && matrix.rows.length > 1 && (
                          <button
                            type="button"
                            onClick={() => {
                              onFillRowFieldDown(rIdx, { vehicleNo: cellDraft });
                              setEditingCell(null);
                            }}
                            title="Fill Down to rows below [Ctrl+D]"
                            className="p-0.5 rounded bg-slate-100 text-slate-700 hover:bg-slate-200 border border-slate-300"
                          >
                            <ArrowDown className="w-3 h-3" />
                          </button>
                        )}
                        <button
                          type="button"
                          onClick={() => setEditingCell(null)}
                          title="Cancel"
                          className="p-0.5 rounded text-slate-600 hover:bg-black/10"
                        >
                          <X className="w-3 h-3" />
                        </button>
                      </form>
                    ) : (
                      <div className="inline-flex items-center gap-1">
                        {row.vehicleNo ? (
                          <CopyableValue value={row.vehicleNo} label="Vehicle No" />
                        ) : (
                          <span className="opacity-45">—</span>
                        )}
                        {canInlineEditField && onInlineRowFieldChange && (
                          <>
                            <button
                              type="button"
                              onClick={() => startInlineEdit(rIdx, 'veh', row)}
                              title="Quick-edit Vehicle No"
                              aria-label={`Edit Vehicle No for row ${rIdx + 1}`}
                              className="no-print p-0.5 rounded text-slate-500 hover:text-blue-800 hover:bg-white/70 transition-colors"
                            >
                              <Pencil className="w-3 h-3" />
                            </button>
                            {row.vehicleNo && (
                              <button
                                type="button"
                                tabIndex={-1}
                                onClick={() => onInlineRowFieldChange(rIdx, { vehicleNo: '' })}
                                title="Clear Vehicle No"
                                aria-label={`Clear Vehicle No for row ${rIdx + 1}`}
                                className="no-print p-0.5 rounded text-slate-400 hover:text-red-700 hover:bg-red-100/80 transition-colors"
                              >
                                <X className="w-3 h-3" />
                              </button>
                            )}
                          </>
                        )}
                      </div>
                    )}
                  </td>
                  <td className="gd-col-route px-2 py-1.5 text-center font-mono-num border-r border-slate-300/70 whitespace-nowrap">
                    {canInlineEditField &&
                    onInlineRowFieldChange &&
                    editingCell?.rowIndex === rIdx &&
                    editingCell.field === 'route' ? (
                      <form
                        className="inline-flex items-center gap-1"
                        onSubmit={(e) => {
                          e.preventDefault();
                          commitInlineEdit(rIdx, 'route');
                        }}
                      >
                        <input
                          type="text"
                          autoFocus
                          value={cellDraft}
                          onChange={(e) => setCellDraft(e.target.value.toUpperCase())}
                          onKeyDown={(e) => {
                            if (e.key === 'Escape') {
                              e.stopPropagation();
                              setEditingCell(null);
                            } else if (
                              (e.ctrlKey || e.metaKey) &&
                              !e.altKey &&
                              (e.key || '').toLowerCase() === 'd' &&
                              onFillRowFieldDown
                            ) {
                              e.preventDefault();
                              onFillRowFieldDown(rIdx, { route: cellDraft });
                              setEditingCell(null);
                            }
                          }}
                          placeholder="Route"
                          title="Enter to save · Ctrl+D to fill down"
                          className="w-16 px-1.5 py-0.5 text-xs font-mono-num uppercase bg-white text-slate-900 border border-blue-500 rounded focus:outline-none focus:ring-1 focus:ring-blue-600"
                        />
                        <button
                          type="submit"
                          title="Save Route"
                          className="p-0.5 rounded bg-blue-700 text-white hover:bg-blue-800"
                        >
                          <Check className="w-3 h-3" />
                        </button>
                        {onFillRowFieldDown && rIdx < matrix.rows.length - 1 && (
                          <button
                            type="button"
                            onClick={() => {
                              onFillRowFieldDown(rIdx, { route: cellDraft });
                              setEditingCell(null);
                            }}
                            title="Fill Route Down [Ctrl+D]"
                            className="p-0.5 rounded bg-slate-100 text-slate-700 hover:bg-slate-200 border border-slate-300"
                          >
                            <ArrowDown className="w-3 h-3" />
                          </button>
                        )}
                        <button
                          type="button"
                          onClick={() => setEditingCell(null)}
                          title="Cancel"
                          className="p-0.5 rounded text-slate-600 hover:bg-black/10"
                        >
                          <X className="w-3 h-3" />
                        </button>
                      </form>
                    ) : (
                      <div className="inline-flex items-center justify-center gap-1">
                        <span>{row.route || '—'}</span>
                        {canInlineEditField && onInlineRowFieldChange && (
                          <>
                            <button
                              type="button"
                              onClick={() => startInlineEdit(rIdx, 'route', row)}
                              title="Quick-edit Route"
                              aria-label={`Edit Route for ${row.partyName}`}
                              className="no-print p-0.5 rounded text-slate-500 hover:text-blue-800 hover:bg-white/70 transition-colors"
                            >
                              <Pencil className="w-3 h-3" />
                            </button>
                            {row.route && (
                              <button
                                type="button"
                                tabIndex={-1}
                                onClick={() => onInlineRowFieldChange(rIdx, { route: '' })}
                                title="Clear Route"
                                aria-label={`Clear Route for ${row.partyName}`}
                                className="no-print p-0.5 rounded text-slate-400 hover:text-red-700 hover:bg-red-100/80 transition-colors"
                              >
                                <X className="w-3 h-3" />
                              </button>
                            )}
                          </>
                        )}
                      </div>
                    )}
                  </td>
                  <td className="gd-col-ag px-2 py-1.5 text-center font-mono-num font-semibold border-r border-slate-300/70 whitespace-nowrap">
                    {canInlineEditField &&
                    onInlineRowFieldChange &&
                    editingCell?.rowIndex === rIdx &&
                    editingCell.field === 'ag' ? (
                      <form
                        className="inline-flex items-center gap-1"
                        onSubmit={(e) => {
                          e.preventDefault();
                          commitInlineEdit(rIdx, 'ag');
                        }}
                      >
                        <input
                          type="text"
                          autoFocus
                          value={cellDraft}
                          onChange={(e) => setCellDraft(e.target.value.toUpperCase())}
                          onKeyDown={(e) => {
                            if (e.key === 'Escape') {
                              e.stopPropagation();
                              setEditingCell(null);
                            }
                          }}
                          placeholder="AG"
                          className="w-16 px-1.5 py-0.5 text-xs font-mono-num uppercase bg-white text-slate-900 border border-blue-500 rounded focus:outline-none focus:ring-1 focus:ring-blue-600"
                        />
                        <button
                          type="submit"
                          title="Save AG No"
                          className="p-0.5 rounded bg-blue-700 text-white hover:bg-blue-800"
                        >
                          <Check className="w-3 h-3" />
                        </button>
                        <button
                          type="button"
                          onClick={() => setEditingCell(null)}
                          title="Cancel"
                          className="p-0.5 rounded text-slate-600 hover:bg-black/10"
                        >
                          <X className="w-3 h-3" />
                        </button>
                      </form>
                    ) : (
                      <div className="inline-flex items-center justify-center gap-1">
                        {row.agNo ? (
                          <CopyableValue value={row.agNo} label="AG No" />
                        ) : (
                          <span className="opacity-45">—</span>
                        )}
                        {canInlineEditField && onInlineRowFieldChange && (
                          <>
                            <button
                              type="button"
                              onClick={() => startInlineEdit(rIdx, 'ag', row)}
                              title="Quick-edit AG No"
                              aria-label={`Edit AG No for ${row.partyName}`}
                              className="no-print p-0.5 rounded text-slate-500 hover:text-blue-800 hover:bg-white/70 transition-colors"
                            >
                              <Pencil className="w-3 h-3" />
                            </button>
                            {row.agNo && (
                              <button
                                type="button"
                                tabIndex={-1}
                                onClick={() => onInlineRowFieldChange(rIdx, { agNo: '' })}
                                title="Clear AG No"
                                aria-label={`Clear AG No for ${row.partyName}`}
                                className="no-print p-0.5 rounded text-slate-400 hover:text-red-700 hover:bg-red-100/80 transition-colors"
                              >
                                <X className="w-3 h-3" />
                              </button>
                            )}
                          </>
                        )}
                      </div>
                    )}
                  </td>
                  <td className="gd-col-dr px-2.5 py-1.5 font-mono-num border-r border-slate-300/70 whitespace-nowrap">
                    {canInlineEditField &&
                    onInlineRowFieldChange &&
                    editingCell?.rowIndex === rIdx &&
                    editingCell.field === 'dr' ? (
                      <form
                        className="inline-flex items-center gap-1"
                        onSubmit={(e) => {
                          e.preventDefault();
                          commitInlineEdit(rIdx, 'dr');
                        }}
                      >
                        <input
                          type="text"
                          autoFocus
                          value={cellDraft}
                          onChange={(e) => setCellDraft(e.target.value.toUpperCase())}
                          onKeyDown={(e) => {
                            if (e.key === 'Escape') {
                              e.stopPropagation();
                              setEditingCell(null);
                            }
                          }}
                          placeholder="DR Code"
                          className="w-24 px-1.5 py-0.5 text-xs font-mono-num uppercase bg-white text-slate-900 border border-blue-500 rounded focus:outline-none focus:ring-1 focus:ring-blue-600"
                        />
                        <button
                          type="submit"
                          title="Save DR Code"
                          className="p-0.5 rounded bg-blue-700 text-white hover:bg-blue-800"
                        >
                          <Check className="w-3 h-3" />
                        </button>
                        <button
                          type="button"
                          onClick={() => setEditingCell(null)}
                          title="Cancel"
                          className="p-0.5 rounded text-slate-600 hover:bg-black/10"
                        >
                          <X className="w-3 h-3" />
                        </button>
                      </form>
                    ) : (
                      <div className="inline-flex items-center gap-1">
                        {row.drCode ? (
                          <CopyableValue value={row.drCode} label="DR Code" />
                        ) : (
                          <span className="opacity-45">—</span>
                        )}
                        {canInlineEditField && onInlineRowFieldChange && (
                          <>
                            <button
                              type="button"
                              onClick={() => startInlineEdit(rIdx, 'dr', row)}
                              title="Quick-edit DR Code"
                              aria-label={`Edit DR Code for ${row.partyName}`}
                              className="no-print p-0.5 rounded text-slate-500 hover:text-blue-800 hover:bg-white/70 transition-colors"
                            >
                              <Pencil className="w-3 h-3" />
                            </button>
                            {row.drCode && (
                              <button
                                type="button"
                                tabIndex={-1}
                                onClick={() => onInlineRowFieldChange(rIdx, { drCode: '' })}
                                title="Clear DR Code"
                                aria-label={`Clear DR Code for ${row.partyName}`}
                                className="no-print p-0.5 rounded text-slate-400 hover:text-red-700 hover:bg-red-100/80 transition-colors"
                              >
                                <X className="w-3 h-3" />
                              </button>
                            )}
                          </>
                        )}
                      </div>
                    )}
                  </td>
                  <td
                    className={`gd-col-so px-2.5 py-1.5 font-mono-num border-r border-slate-300/70 whitespace-nowrap ${
                      soStatus === 'next'
                        ? 'border-l-4 border-l-amber-500'
                        : soStatus === 'copied'
                        ? 'border-l-4 border-l-emerald-500'
                        : ''
                    }`}
                  >
                    {canInlineEditField &&
                    editingCell?.rowIndex === rIdx &&
                    editingCell.field === 'so' ? (
                      <form
                        className="inline-flex items-center gap-1"
                        onSubmit={(e) => {
                          e.preventDefault();
                          commitInlineEdit(rIdx, 'so');
                        }}
                      >
                        <input
                          type="text"
                          autoFocus
                          value={cellDraft}
                          onChange={(e) => setCellDraft(e.target.value.toUpperCase())}
                          onKeyDown={(e) => {
                            if (e.key === 'Escape') {
                              e.stopPropagation();
                              setEditingCell(null);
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
                          onClick={() => setEditingCell(null)}
                          title="Cancel"
                          className="p-0.5 rounded text-slate-600 hover:bg-black/10"
                        >
                          <X className="w-3 h-3" />
                        </button>
                      </form>
                    ) : (
                      <div className="inline-flex items-center gap-1.5">
                        {row.salesOrder ? (
                          <CopyableValue
                            value={row.salesOrder}
                            label="Sales Order"
                            iconAlwaysVisible
                            soStatus={soStatus}
                            className="font-mono-num font-semibold"
                            title={
                              isMultiSo
                                ? `Click to copy SO ${row.salesOrder} (Party has ${row.multiSoCount} SOs: ${row.multiSoList.join(', ')})`
                                : `Click to copy Sales Order: ${row.salesOrder}`
                            }
                          />
                        ) : (
                          <span className="opacity-45">—</span>
                        )}
                        {canInlineEditField && (
                          <>
                            <button
                              type="button"
                              onClick={() => startInlineEdit(rIdx, 'so', row)}
                              title="Quick-edit Sales Order No"
                              aria-label={`Edit Sales Order for ${row.partyName}`}
                              className="no-print p-0.5 rounded text-slate-500 hover:text-blue-800 hover:bg-white/70 transition-colors"
                            >
                              <Pencil className="w-3 h-3" />
                            </button>
                            {row.salesOrder && (
                              <button
                                type="button"
                                tabIndex={-1}
                                onClick={() =>
                                  onInlineRowFieldChange
                                    ? onInlineRowFieldChange(rIdx, { salesOrder: '' })
                                    : onSalesOrderChange?.(rIdx, '')
                                }
                                title="Clear Sales Order"
                                aria-label={`Clear Sales Order for ${row.partyName}`}
                                className="no-print p-0.5 rounded text-slate-400 hover:text-red-700 hover:bg-red-100/80 transition-colors"
                              >
                                <X className="w-3 h-3" />
                              </button>
                            )}
                          </>
                        )}
                      </div>
                    )}
                  </td>
                  <td className="gd-col-so-date px-2 py-1.5 text-center font-mono-num border-r border-slate-300/70 whitespace-nowrap">
                    {canInlineEditField &&
                    onInlineRowFieldChange &&
                    editingCell?.rowIndex === rIdx &&
                    editingCell.field === 'soDate' ? (
                      <form
                        className="inline-flex items-center gap-1"
                        onSubmit={(e) => {
                          e.preventDefault();
                          commitInlineEdit(rIdx, 'soDate');
                        }}
                      >
                        <input
                          type="date"
                          autoFocus
                          value={cellDraft}
                          onChange={(e) => setCellDraft(e.target.value)}
                          onKeyDown={(e) => {
                            if (e.key === 'Escape') {
                              e.stopPropagation();
                              setEditingCell(null);
                            } else if (
                              (e.ctrlKey || e.metaKey) &&
                              !e.altKey &&
                              (e.key || '').toLowerCase() === 'd' &&
                              onFillRowFieldDown
                            ) {
                              e.preventDefault();
                              onFillRowFieldDown(rIdx, { orderDate: cellDraft });
                              setEditingCell(null);
                            }
                          }}
                          title="Ctrl+D to fill down"
                          className="w-[116px] px-1 py-0.5 text-[11px] font-mono-num bg-white text-slate-900 border border-blue-500 rounded focus:outline-none focus:ring-1 focus:ring-blue-600"
                        />
                        <button
                          type="submit"
                          title="Save SO Date"
                          className="p-0.5 rounded bg-blue-700 text-white hover:bg-blue-800"
                        >
                          <Check className="w-3 h-3" />
                        </button>
                        {onFillRowFieldDown && rIdx < matrix.rows.length - 1 && (
                          <button
                            type="button"
                            onClick={() => {
                              onFillRowFieldDown(rIdx, { orderDate: cellDraft });
                              setEditingCell(null);
                            }}
                            title="Fill SO Date Down [Ctrl+D]"
                            className="p-0.5 rounded bg-slate-100 text-slate-700 hover:bg-slate-200 border border-slate-300"
                          >
                            <ArrowDown className="w-3 h-3" />
                          </button>
                        )}
                        <button
                          type="button"
                          onClick={() => setEditingCell(null)}
                          title="Cancel"
                          className="p-0.5 rounded text-slate-600 hover:bg-black/10"
                        >
                          <X className="w-3 h-3" />
                        </button>
                      </form>
                    ) : (
                      <div className="inline-flex items-center justify-center gap-1">
                        <span className={row.orderDate ? 'text-slate-800 font-medium' : 'opacity-45'}>
                          {row.orderDate ? formatDisplayDate(row.orderDate) : '—'}
                        </span>
                        {canInlineEditField && onInlineRowFieldChange && (
                          <>
                            <button
                              type="button"
                              onClick={() => startInlineEdit(rIdx, 'soDate', row)}
                              title="Quick-edit Sales Order Date"
                              aria-label={`Edit SO Date for ${row.partyName}`}
                              className="no-print p-0.5 rounded text-slate-500 hover:text-blue-800 hover:bg-white/70 transition-colors"
                            >
                              <Pencil className="w-3 h-3" />
                            </button>
                            {row.orderDate && (
                              <button
                                type="button"
                                tabIndex={-1}
                                onClick={() => onInlineRowFieldChange(rIdx, { orderDate: '' })}
                                title="Clear SO Date"
                                aria-label={`Clear SO Date for ${row.partyName}`}
                                className="no-print p-0.5 rounded text-slate-400 hover:text-red-700 hover:bg-red-100/80 transition-colors"
                              >
                                <X className="w-3 h-3" />
                              </button>
                            )}
                          </>
                        )}
                      </div>
                    )}
                  </td>
                  <td
                    className="gd-col-dist-ch px-2 py-1.5 text-center font-mono-num border-r border-slate-300/70 whitespace-nowrap"
                  >
                    {canInlineEditField &&
                    onInlineRowFieldChange &&
                    editingCell?.rowIndex === rIdx &&
                    editingCell.field === 'distCh' ? (
                      <form
                        className="inline-flex items-center gap-1"
                        onSubmit={(e) => {
                          e.preventDefault();
                          commitInlineEdit(rIdx, 'distCh');
                        }}
                      >
                        <input
                          type="text"
                          autoFocus
                          value={cellDraft}
                          onChange={(e) => setCellDraft(e.target.value.toUpperCase())}
                          onKeyDown={(e) => {
                            if (e.key === 'Escape') {
                              e.stopPropagation();
                              setEditingCell(null);
                            } else if (
                              (e.ctrlKey || e.metaKey) &&
                              !e.altKey &&
                              (e.key || '').toLowerCase() === 'd' &&
                              onFillRowFieldDown
                            ) {
                              e.preventDefault();
                              onFillRowFieldDown(rIdx, { distributionChannel: cellDraft });
                              setEditingCell(null);
                            }
                          }}
                          placeholder="10 / 20"
                          title="Ctrl+D to fill down"
                          className="w-16 px-1.5 py-0.5 text-xs font-mono-num uppercase bg-white text-slate-900 border border-blue-500 rounded focus:outline-none focus:ring-1 focus:ring-blue-600"
                        />
                        <button
                          type="submit"
                          title="Save Dist. Channel"
                          className="p-0.5 rounded bg-blue-700 text-white hover:bg-blue-800"
                        >
                          <Check className="w-3 h-3" />
                        </button>
                        {onFillRowFieldDown && rIdx < matrix.rows.length - 1 && (
                          <button
                            type="button"
                            onClick={() => {
                              onFillRowFieldDown(rIdx, { distributionChannel: cellDraft });
                              setEditingCell(null);
                            }}
                            title="Fill Dist. Chl Down [Ctrl+D]"
                            className="p-0.5 rounded bg-slate-100 text-slate-700 hover:bg-slate-200 border border-slate-300"
                          >
                            <ArrowDown className="w-3 h-3" />
                          </button>
                        )}
                        <button
                          type="button"
                          onClick={() => setEditingCell(null)}
                          title="Cancel"
                          className="p-0.5 rounded text-slate-600 hover:bg-black/10"
                        >
                          <X className="w-3 h-3" />
                        </button>
                      </form>
                    ) : (
                      (() => {
                        const distKey = normalizeDistChannelCode(row.distributionChannel);
                        const distStyle = distKey ? distStyleMap.get(distKey) : undefined;
                        return (
                          <div className="inline-flex items-center justify-center gap-1">
                            {row.distributionChannel && distStyle ? (
                              <span
                                style={{
                                  backgroundColor: distStyle.bgCss,
                                  color: distStyle.textCss,
                                  borderColor: distStyle.borderCss,
                                }}
                                title={`Distribution Channel: ${row.distributionChannel}`}
                                className="gd-dist-badge inline-flex items-center gap-1 px-1.5 py-0.5 rounded border text-[11px] font-bold leading-none"
                              >
                                <span
                                  className="no-print inline-block w-1.5 h-1.5 rounded-xs shrink-0"
                                  style={{ backgroundColor: distStyle.dotCss }}
                                />
                                <span>{row.distributionChannel}</span>
                              </span>
                            ) : (
                              <span className={row.distributionChannel ? 'font-semibold' : 'opacity-50'}>
                                {row.distributionChannel || '—'}
                              </span>
                            )}
                            {canInlineEditField && onInlineRowFieldChange && (
                              <>
                                <button
                                  type="button"
                                  onClick={() => startInlineEdit(rIdx, 'distCh', row)}
                                  title="Quick-edit Distribution Channel"
                                  aria-label={`Edit Distribution Channel for ${row.partyName}`}
                                  className="no-print p-0.5 rounded text-slate-500 hover:text-blue-800 hover:bg-white/70 transition-colors"
                                >
                                  <Pencil className="w-3 h-3" />
                                </button>
                                {row.distributionChannel && (
                                  <button
                                    type="button"
                                    tabIndex={-1}
                                    onClick={() => onInlineRowFieldChange(rIdx, { distributionChannel: '' })}
                                    title="Clear Distribution Channel"
                                    aria-label={`Clear Distribution Channel for ${row.partyName}`}
                                    className="no-print p-0.5 rounded text-slate-400 hover:text-red-700 hover:bg-red-100/80 transition-colors"
                                  >
                                    <X className="w-3 h-3" />
                                  </button>
                                )}
                              </>
                            )}
                          </div>
                        );
                      })()
                    )}
                  </td>
                  <td className="gd-col-plant px-2 py-1.5 text-center font-mono-num border-r border-slate-300/70 whitespace-nowrap">
                    {canInlineEditField &&
                    onInlineRowFieldChange &&
                    editingCell?.rowIndex === rIdx &&
                    editingCell.field === 'plant' ? (
                      <form
                        className="inline-flex items-center gap-1"
                        onSubmit={(e) => {
                          e.preventDefault();
                          commitInlineEdit(rIdx, 'plant');
                        }}
                      >
                        <input
                          type="text"
                          autoFocus
                          value={cellDraft}
                          onChange={(e) => setCellDraft(e.target.value.toUpperCase())}
                          onKeyDown={(e) => {
                            if (e.key === 'Escape') {
                              e.stopPropagation();
                              setEditingCell(null);
                            } else if (
                              (e.ctrlKey || e.metaKey) &&
                              !e.altKey &&
                              (e.key || '').toLowerCase() === 'd' &&
                              onFillRowFieldDown
                            ) {
                              e.preventDefault();
                              onFillRowFieldDown(rIdx, { plantCode: cellDraft });
                              setEditingCell(null);
                            }
                          }}
                          placeholder="1001"
                          title="Ctrl+D to fill down"
                          className="w-16 px-1.5 py-0.5 text-xs font-mono-num uppercase bg-white text-slate-900 border border-blue-500 rounded focus:outline-none focus:ring-1 focus:ring-blue-600"
                        />
                        <button
                          type="submit"
                          title="Save Plant Code"
                          className="p-0.5 rounded bg-blue-700 text-white hover:bg-blue-800"
                        >
                          <Check className="w-3 h-3" />
                        </button>
                        {onFillRowFieldDown && rIdx < matrix.rows.length - 1 && (
                          <button
                            type="button"
                            onClick={() => {
                              onFillRowFieldDown(rIdx, { plantCode: cellDraft });
                              setEditingCell(null);
                            }}
                            title="Fill Plant Code Down [Ctrl+D]"
                            className="p-0.5 rounded bg-slate-100 text-slate-700 hover:bg-slate-200 border border-slate-300"
                          >
                            <ArrowDown className="w-3 h-3" />
                          </button>
                        )}
                        <button
                          type="button"
                          onClick={() => setEditingCell(null)}
                          title="Cancel"
                          className="p-0.5 rounded text-slate-600 hover:bg-black/10"
                        >
                          <X className="w-3 h-3" />
                        </button>
                      </form>
                    ) : (
                      (() => {
                        const rowPlantLabel = summarizeRowPlants(
                          row.plantCodes,
                          row.quantities,
                          row.plantCode
                        );
                        const rowPlantCodes = splitRowPlantCodes(rowPlantLabel);
                        return (
                          <div className="inline-flex flex-wrap items-center justify-center gap-1">
                            {rowPlantCodes.length > 0 ? (
                              rowPlantCodes.map((pCode) => {
                                const pStyle = plantStyleMap.get(pCode);
                                return pStyle ? (
                                  <span
                                    key={pCode}
                                    style={{
                                      backgroundColor: pStyle.bgCss,
                                      color: pStyle.textCss,
                                      borderColor: pStyle.borderCss,
                                    }}
                                    title={`Plant ${pCode} · Short Code ${pStyle.shortCode}`}
                                    className="gd-plant-badge inline-flex items-center gap-0.5 px-1.5 py-0.5 rounded border text-[10.5px] font-bold leading-none"
                                  >
                                    <span className="opacity-85">{pStyle.shortCode}:</span>
                                    <span>{pCode}</span>
                                  </span>
                                ) : (
                                  <span key={pCode} className="font-semibold">
                                    {pCode}
                                  </span>
                                );
                              })
                            ) : (
                              <span className="opacity-50">—</span>
                            )}
                            {canInlineEditField && onInlineRowFieldChange && (
                              <>
                                <button
                                  type="button"
                                  onClick={() => startInlineEdit(rIdx, 'plant', row)}
                                  title="Quick-edit Plant Code"
                                  aria-label={`Edit Plant Code for ${row.partyName}`}
                                  className="no-print p-0.5 rounded text-slate-500 hover:text-blue-800 hover:bg-white/70 transition-colors"
                                >
                                  <Pencil className="w-3 h-3" />
                                </button>
                                {rowPlantLabel && (
                                  <button
                                    type="button"
                                    tabIndex={-1}
                                    onClick={() => onInlineRowFieldChange(rIdx, { plantCode: '' })}
                                    title="Clear Plant Code"
                                    aria-label={`Clear Plant Code for ${row.partyName}`}
                                    className="no-print p-0.5 rounded text-slate-400 hover:text-red-700 hover:bg-red-100/80 transition-colors"
                                  >
                                    <X className="w-3 h-3" />
                                  </button>
                                )}
                              </>
                            )}
                          </div>
                        );
                      })()
                    )}
                  </td>
                  <td className="gd-col-party px-2.5 py-1.5 font-medium border-r border-slate-300/70">
                    {canInlineEditField &&
                    onInlineRowFieldChange &&
                    editingCell?.rowIndex === rIdx &&
                    editingCell.field === 'party' ? (
                      <form
                        className="flex items-center gap-1"
                        onSubmit={(e) => {
                          e.preventDefault();
                          commitInlineEdit(rIdx, 'party');
                        }}
                      >
                        <input
                          type="text"
                          autoFocus
                          value={cellDraft}
                          onChange={(e) => setCellDraft(e.target.value)}
                          onKeyDown={(e) => {
                            if (e.key === 'Escape') {
                              e.stopPropagation();
                              setEditingCell(null);
                            }
                          }}
                          placeholder="Party Name"
                          className="min-w-[160px] flex-1 px-1.5 py-0.5 text-xs bg-white text-slate-900 border border-blue-500 rounded focus:outline-none focus:ring-1 focus:ring-blue-600"
                        />
                        <button
                          type="submit"
                          title="Save Party Name"
                          className="p-0.5 rounded bg-blue-700 text-white hover:bg-blue-800 shrink-0"
                        >
                          <Check className="w-3 h-3" />
                        </button>
                        <button
                          type="button"
                          onClick={() => setEditingCell(null)}
                          title="Cancel"
                          className="p-0.5 rounded text-slate-600 hover:bg-black/10 shrink-0"
                        >
                          <X className="w-3 h-3" />
                        </button>
                      </form>
                    ) : (
                      <div className="flex flex-wrap items-center gap-1.5">
                        {row.partyName ? (
                          <CopyableValue value={row.partyName} label="Party Name" />
                        ) : (
                          <span className="opacity-45">—</span>
                        )}
                        {(() => {
                          const shortParty = getPartyShortLabel(
                            row.drCode || '',
                            row.agNo || '',
                            shortNameAliases
                          );
                          return shortParty ? (
                            <span className="no-print px-1.5 py-0.2 rounded bg-violet-100 border border-violet-300 text-violet-900 text-[9px] font-bold">
                              {shortParty}
                            </span>
                          ) : null;
                        })()}
                        {onOpenPartyHistory && (
                          <button
                            type="button"
                            onClick={() =>
                              onOpenPartyHistory({
                                drCode: row.drCode,
                                agNo: row.agNo,
                                partyName: row.partyName,
                              })
                            }
                            title={`1-Click Past History for ${row.partyName}`}
                            aria-label={`Past history for ${row.partyName}`}
                            className="no-print p-0.5 rounded text-slate-500 hover:text-indigo-700 hover:bg-white/70 transition-colors"
                          >
                            <History className="w-3 h-3" />
                          </button>
                        )}
                        {canInlineEditField && onInlineRowFieldChange && (
                          <>
                            <button
                              type="button"
                              onClick={() => startInlineEdit(rIdx, 'party', row)}
                              title="Quick-edit Farmer / Party Name"
                              aria-label={`Edit Party Name for row ${rIdx + 1}`}
                              className="no-print p-0.5 rounded text-slate-500 hover:text-blue-800 hover:bg-white/70 transition-colors"
                            >
                              <Pencil className="w-3 h-3" />
                            </button>
                            {row.partyName && (
                              <button
                                type="button"
                                tabIndex={-1}
                                onClick={() => onInlineRowFieldChange(rIdx, { partyName: '' })}
                                title="Clear Party Name"
                                aria-label={`Clear Party Name for row ${rIdx + 1}`}
                                className="no-print p-0.5 rounded text-slate-400 hover:text-red-700 hover:bg-red-100/80 transition-colors"
                              >
                                <X className="w-3 h-3" />
                              </button>
                            )}
                          </>
                        )}
                        {rowCreditAlerts.map.get(rIdx) && (
                          <span
                            title={rowCreditAlerts.map.get(rIdx)!.detail}
                            className={`no-print inline-flex items-center px-1.5 py-0.5 text-[9px] font-bold rounded border ${
                              rowCreditAlerts.map.get(rIdx)!.isBlock
                                ? 'bg-red-100 text-red-900 border-red-400'
                                : 'bg-amber-100 text-amber-900 border-amber-400'
                            }`}
                          >
                            {rowCreditAlerts.map.get(rIdx)!.label}
                          </span>
                        )}
                      </div>
                    )}
                  </td>

                  {matrix.products.map((prod, pIdx) => {
                    const qty = Number(row.quantities[prod.key]) || 0;
                    const baseRow = baselineRowByIndex ? baselineRowByIndex[rIdx] : null;
                    const baseCellQty = baseRow ? Number(baseRow.quantities[prod.key]) || 0 : 0;
                    const cellDelta = baselineRowByIndex ? qty - baseCellQty : 0;
                    const itemNo = (row.lineItemNos?.[prod.key] || '').trim();
                    const rawCellPlant = row.plantCodes?.[prod.key] || row.plantCode;
                    const itemPlant = normalizeBadgePlantCode(normalizePlantCode(rawCellPlant));
                    const itemPlantStyle =
                      itemPlant && !itemPlant.includes('/') ? plantStyleMap.get(itemPlant) : undefined;
                    const overInfo = overQtyMap.get(`${rIdx}::${prod.key}`);
                    const cellOpenAvail = cellOpenAvailMap.get(`${rIdx}::${prod.key}`) || 0;
                    const metaTipParts = [
                      itemNo ? `SAP Item #${itemNo}` : '',
                      itemPlant
                        ? `Plant ${itemPlant}${itemPlantStyle ? ` (${itemPlantStyle.shortCode})` : ''}`
                        : '',
                    ].filter(Boolean);
                    const cellStyle = overInfo
                      ? {
                          backgroundColor: 'rgb(255, 199, 206)',
                          color: 'rgb(156, 0, 6)',
                        }
                      : qty > 0 && plantStyleMap.size > 1 && itemPlantStyle
                      ? {
                          boxShadow: `inset 3px 0 0 ${itemPlantStyle.dotCss}`,
                        }
                      : undefined;

                    return (
                      <td
                        key={`${rIdx}_${prod.key}`}
                        className="gd-col-sku-cell p-0 border-r border-slate-300/70 text-right align-middle"
                        style={cellStyle}
                        title={
                          overInfo
                            ? `OVER OPEN QTY! Demand: ${overInfo.demandQty} | Cleaned Data Open Qty: ${overInfo.openAvail}${
                                metaTipParts.length > 0 ? ` · ${metaTipParts.join(' · ')}` : ''
                              }`
                            : cellOpenAvail > 0 && qty === 0
                            ? `Open Pending Qty: ${cellOpenAvail} (Click +${cellOpenAvail} to quick-fill · Ctrl+D Fill Down · Ctrl+V Paste Grid)${
                                metaTipParts.length > 0 ? ` · ${metaTipParts.join(' · ')}` : ''
                              }`
                            : metaTipParts.length > 0
                            ? `${metaTipParts.join(' · ')} · Ctrl+D Fill Down · Ctrl+V Paste Grid`
                            : 'Ctrl+D Fill Down · Ctrl+V Excel Multi-Cell Paste'
                        }
                      >
                        {editable && onQuantityChange ? (
                          <div className="relative group">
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
                              onKeyDown={(e) => {
                                if (
                                  (e.ctrlKey || e.metaKey) &&
                                  !e.altKey &&
                                  (e.key || '').toLowerCase() === 'd'
                                ) {
                                  e.preventDefault();
                                  if (qty > 0 && rIdx < matrix.rows.length - 1) {
                                    const updates: Array<{
                                      rowIndex: number;
                                      prodKey: string;
                                      newQty: number;
                                    }> = [];
                                    for (let rr = rIdx + 1; rr < matrix.rows.length; rr += 1) {
                                      updates.push({
                                        rowIndex: rr,
                                        prodKey: prod.key,
                                        newQty: Math.round(qty),
                                      });
                                    }
                                    if (updates.length > 0) {
                                      if (onBatchQuantityUpdates) {
                                        onBatchQuantityUpdates(updates);
                                      } else {
                                        updates.forEach((u) =>
                                          onQuantityChange(u.rowIndex, u.prodKey, u.newQty)
                                        );
                                      }
                                      playSoundFx('scanner_beep');
                                    }
                                  } else if (qty === 0 && rIdx > 0) {
                                    const aboveQty = Math.max(
                                      0,
                                      Math.round(
                                        Number(matrix.rows[rIdx - 1]?.quantities[prod.key]) || 0
                                      )
                                    );
                                    onQuantityChange(rIdx, prod.key, aboveQty);
                                    playSoundFx('scanner_beep');
                                  }
                                }
                              }}
                              onPaste={(e) => {
                                const clip = e.clipboardData?.getData('text') || '';
                                const grid = parseClipboardQuantityGrid(clip);
                                const isMultiCell =
                                  grid.length > 1 || (grid[0] && grid[0].length > 1);
                                if (!isMultiCell) return;
                                e.preventDefault();
                                const updates: Array<{
                                  rowIndex: number;
                                  prodKey: string;
                                  newQty: number;
                                }> = [];
                                grid.forEach((lineVals, dr) => {
                                  const targetRow = rIdx + dr;
                                  if (targetRow >= matrix.rows.length) return;
                                  lineVals.forEach((val, dc) => {
                                    if (val === null) return;
                                    const targetCol = pIdx + dc;
                                    if (targetCol >= matrix.products.length) return;
                                    updates.push({
                                      rowIndex: targetRow,
                                      prodKey: matrix.products[targetCol].key,
                                      newQty: val,
                                    });
                                  });
                                });
                                if (updates.length > 0) {
                                  if (onBatchQuantityUpdates) {
                                    onBatchQuantityUpdates(updates);
                                  } else {
                                    updates.forEach((u) =>
                                      onQuantityChange(u.rowIndex, u.prodKey, u.newQty)
                                    );
                                  }
                                  playSoundFx('scanner_beep');
                                }
                              }}
                              className={`gd-screen-only-input w-full h-full pl-5 pr-2 py-1 text-right font-mono-num bg-transparent focus:bg-white focus:text-slate-900 focus:outline-none focus:ring-2 focus:ring-inset focus:ring-blue-600 ${
                                overInfo ? 'font-bold text-red-900' : ''
                              }`}
                            />
                            {qty > 0 && (
                              <button
                                type="button"
                                tabIndex={-1}
                                onClick={() => onQuantityChange(rIdx, prod.key, 0)}
                                title={`Clear ${prod.productDescription} qty (set 0)`}
                                aria-label={`Clear qty for ${row.partyName} ${prod.productDescription}`}
                                className="no-print absolute left-0.5 top-1/2 -translate-y-1/2 p-0.5 rounded text-slate-400 hover:text-red-700 hover:bg-red-100 opacity-0 group-hover:opacity-100 group-focus-within:opacity-100 transition-opacity"
                              >
                                <X className="w-3 h-3" />
                              </button>
                            )}
                            {qty === 0 && cellOpenAvail > 0 && (
                              <button
                                type="button"
                                tabIndex={-1}
                                onClick={() => onQuantityChange(rIdx, prod.key, cellOpenAvail)}
                                title={`1-Click Fill Open Qty (+${cellOpenAvail})`}
                                aria-label={`Fill open qty ${cellOpenAvail} for ${row.partyName} ${prod.productDescription}`}
                                className="no-print absolute left-0.5 top-1/2 -translate-y-1/2 px-1 py-0.2 rounded text-[9px] font-mono-num font-bold bg-emerald-50 text-emerald-800 border border-emerald-300 hover:bg-emerald-600 hover:text-white opacity-70 group-hover:opacity-100 group-focus-within:opacity-100 transition-all"
                              >
                                +{cellOpenAvail}
                              </button>
                            )}
                            {cellDelta !== 0 && (
                              <div
                                title={`Before edit: ${baseCellQty}`}
                                className={`no-print px-1.5 text-[9px] font-mono-num font-bold leading-none pb-0.5 ${
                                  cellDelta > 0 ? 'text-emerald-700' : 'text-amber-700'
                                }`}
                              >
                                {cellDelta > 0 ? `+${cellDelta}` : cellDelta}
                              </div>
                            )}
                            <span
                              className={`gd-print-only font-mono-num ${
                                overInfo ? 'font-bold' : ''
                              }`}
                            >
                              {qty > 0 ? qty : ''}
                            </span>
                            {qty > 0 && (itemNo || itemPlant) && (
                              <div className="gd-sku-subtags flex flex-wrap items-center justify-end gap-1 px-1.5">
                                {itemNo && <span className="gd-line-item-tag">#{itemNo}</span>}
                                {itemPlant && (
                                  <span
                                    className="gd-plant-tag rounded px-1 border"
                                    style={
                                      itemPlantStyle
                                        ? {
                                            backgroundColor: itemPlantStyle.bgCss,
                                            color: itemPlantStyle.textCss,
                                            borderColor: itemPlantStyle.borderCss,
                                          }
                                        : undefined
                                    }
                                  >
                                    {itemPlantStyle ? `${itemPlantStyle.shortCode}:${itemPlant}` : `P:${itemPlant}`}
                                  </span>
                                )}
                              </div>
                            )}
                          </div>
                        ) : (
                          <div
                            className={`px-2 py-1.5 font-mono-num ${
                              overInfo ? 'font-bold' : ''
                            }`}
                          >
                            <div>{qty > 0 ? qty : ''}</div>
                            {cellDelta !== 0 && (
                              <div
                                title={`Before edit: ${baseCellQty}`}
                                className={`no-print text-[9px] font-mono-num font-bold leading-none ${
                                  cellDelta > 0 ? 'text-emerald-700' : 'text-amber-700'
                                }`}
                              >
                                {cellDelta > 0 ? `+${cellDelta}` : cellDelta}
                              </div>
                            )}
                            {qty > 0 && (itemNo || itemPlant) && (
                              <div className="gd-sku-subtags flex flex-wrap items-center justify-center gap-1">
                                {itemNo && <span className="gd-line-item-tag">#{itemNo}</span>}
                                {itemPlant && (
                                  <span
                                    className="gd-plant-tag rounded px-1 border"
                                    style={
                                      itemPlantStyle
                                        ? {
                                            backgroundColor: itemPlantStyle.bgCss,
                                            color: itemPlantStyle.textCss,
                                            borderColor: itemPlantStyle.borderCss,
                                          }
                                        : undefined
                                    }
                                  >
                                    {itemPlantStyle ? `${itemPlantStyle.shortCode}:${itemPlant}` : `P:${itemPlant}`}
                                  </span>
                                )}
                              </div>
                            )}
                          </div>
                        )}
                      </td>
                    );
                  })}

                  <td className="gd-col-total px-2.5 py-1.5 text-right font-mono-num font-bold border-r border-slate-300/70">
                    <div>{rowTotals[rIdx]}</div>
                    {baselineRowByIndex && (() => {
                      const bRow = baselineRowByIndex[rIdx];
                      const bSum = bRow
                        ? Object.values(bRow.quantities || {}).reduce(
                            (acc, n) => acc + (Number(n) || 0),
                            0
                          )
                        : 0;
                      const d = rowTotals[rIdx] - bSum;
                      if (d === 0) return null;
                      return (
                        <div
                          title={`Originally loaded: ${bSum} bags`}
                          className={`no-print text-[9px] font-mono-num font-bold leading-none ${
                            d > 0 ? 'text-emerald-700' : 'text-amber-700'
                          }`}
                        >
                          {d > 0 ? `+${d}` : d}
                        </div>
                      );
                    })()}
                  </td>
                  <td
                    className={`gd-col-remark px-2.5 py-1.5 font-semibold whitespace-normal leading-snug ${
                      hasAnyRowRemark ? '' : 'gd-remark-empty'
                    }`}
                  >
                    {canInlineEditField &&
                    onInlineRowFieldChange &&
                    editingCell?.rowIndex === rIdx &&
                    editingCell.field === 'remark' ? (
                      <form
                        className="no-print flex flex-wrap items-center gap-1"
                        onSubmit={(e) => {
                          e.preventDefault();
                          commitInlineEdit(rIdx, 'remark');
                        }}
                      >
                        <select
                          autoFocus
                          value={channelDraft}
                          onChange={(e) => setChannelDraft(e.target.value as DispatchChannel)}
                          onKeyDown={(e) => {
                            if (e.key === 'Escape') {
                              e.stopPropagation();
                              setEditingCell(null);
                            }
                          }}
                          className="px-1.5 py-0.5 text-[11px] bg-white text-slate-900 border border-blue-500 rounded"
                        >
                          <option value="STANDARD">STANDARD</option>
                          <option value="OPEN_MARKET">OPEN MARKET</option>
                          <option value="POS">POS</option>
                        </select>
                        {channelDraft === 'POS' && (
                          <input
                            type="text"
                            value={posDraft}
                            onChange={(e) => setPosDraft(e.target.value.toUpperCase())}
                            onKeyDown={(e) => {
                              if (e.key === 'Escape') {
                                e.stopPropagation();
                                setEditingCell(null);
                              }
                            }}
                            placeholder="POS Code"
                            className="w-20 px-1.5 py-0.5 text-[11px] font-mono-num uppercase bg-white text-slate-900 border border-blue-500 rounded"
                          />
                        )}
                        <button
                          type="submit"
                          title="Save Channel / POS"
                          className="p-0.5 rounded bg-blue-700 text-white hover:bg-blue-800"
                        >
                          <Check className="w-3 h-3" />
                        </button>
                        <button
                          type="button"
                          onClick={() => setEditingCell(null)}
                          title="Cancel"
                          className="p-0.5 rounded text-slate-600 hover:bg-black/10"
                        >
                          <X className="w-3 h-3" />
                        </button>
                      </form>
                    ) : (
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
                        {canInlineEditField && onInlineRowFieldChange && (
                          <>
                            <button
                              type="button"
                              onClick={() => startInlineEdit(rIdx, 'remark', row)}
                              title="Quick-edit Channel / POS Counter"
                              aria-label={`Edit Channel or POS for ${row.partyName}`}
                              className="no-print p-0.5 rounded text-slate-500 hover:text-blue-800 hover:bg-white/70 transition-colors"
                            >
                              <Pencil className="w-3 h-3" />
                            </button>
                            {((row.channel && row.channel !== 'STANDARD') || row.posCode) && (
                              <button
                                type="button"
                                tabIndex={-1}
                                onClick={() =>
                                  onInlineRowFieldChange(rIdx, { channel: 'STANDARD', posCode: '' })
                                }
                                title="Clear Channel / POS Remark"
                                aria-label={`Clear Channel or POS for ${row.partyName}`}
                                className="no-print p-0.5 rounded text-slate-400 hover:text-red-700 hover:bg-red-100/80 transition-colors"
                              >
                                <X className="w-3 h-3" />
                              </button>
                            )}
                          </>
                        )}
                      </div>
                    )}
                  </td>
                </tr>
              );
            })}

            {/* Bottom TOTAL Row (individual cells keep TOTAL aligned regardless of hidden print columns) */}
            <tr
              data-demand-row="true"
              style={{ backgroundColor: theme.rowFill, color: theme.rowFont }}
              className="gd-matrix-total-row font-bold border-t-2 border-slate-400"
            >
              <td className="gd-col-sr py-2" />
              <td className="gd-col-veh py-2" />
              <td className="gd-col-route py-2" />
              <td className="gd-col-ag py-2" />
              <td className="gd-col-dr py-2" />
              <td className="gd-col-so py-2" />
              <td className="gd-col-so-date py-2" />
              <td className="gd-col-dist-ch py-2" />
              <td className="gd-col-plant py-2" />
              <td className="gd-col-party px-3 py-2 text-right uppercase tracking-wide border-r border-slate-300/80">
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
      {branding?.showStampOnDemand && (branding.stampDataUrl || branding.signatureDataUrl) && (
        <div className="gd-print-only-block pt-2 flex items-end justify-end gap-3 text-right">
          <div className="text-[10px] font-semibold text-slate-700 mr-1">
            For {(branding.companyLegalName || '').trim() || getDisplayBrandName(branding)}
          </div>
          {branding.stampDataUrl && (
            <img
              src={branding.stampDataUrl}
              alt="Company Stamp"
              className="h-14 w-auto object-contain"
            />
          )}
          <div className="flex flex-col items-end">
            {branding.signatureDataUrl && (
              <img
                src={branding.signatureDataUrl}
                alt="Authorized Signature"
                className="h-10 max-w-[110px] object-contain"
              />
            )}
            <div className="text-[9px] font-semibold text-slate-700 border-t border-slate-400 pt-0.5 mt-0.5">
              {branding.signatoryName.trim() ||
                branding.signatoryDesignation.trim() ||
                'Authorized Signatory'}
            </div>
          </div>
        </div>
      )}
      <div className="gd-print-only-block gd-matrix-print-footer">
        <span>
          {getDisplayBrandName(branding)} · {matrix.vehicleNo} ({matrix.colorCode}) | Demand{' '}
          {matrix.demandId}
        </span>
        <span>
          {matrix.rows.length} Parties · {grandTotal.toLocaleString()} Units ·{' '}
          {weightSummary.totalMt.toFixed(2)} MT
        </span>
      </div>
      {editable &&
        onEditRow &&
        editingModalRowIdx !== null &&
        matrix.rows[editingModalRowIdx] && (
          <EditDemandMatrixRowModal
            open={true}
            onClose={() => setEditingModalRowIdx(null)}
            matrix={matrix}
            rowIndex={editingModalRowIdx}
            row={matrix.rows[editingModalRowIdx]}
            cleanedData={cleanedData}
            archive={archive}
            partyRouteMaster={partyRouteMaster}
            onSaveRow={(idx, payload) => {
              onEditRow(idx, payload);
              setEditingModalRowIdx(null);
            }}
          />
        )}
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
  onBatchQuantityUpdates?: (updates: Array<{ rowIndex: number; prodKey: string; newQty: number }>) => void;
  onSalesOrderChange: (rowIndex: number, newSo: string) => void;
  onInlineRowFieldChange?: (rowIndex: number, patch: InlineMatrixRowPatch) => void;
  onFillRowFieldDown?: (startRowIndex: number, patch: InlineMatrixRowPatch) => void;
  onEditRow?: (rowIndex: number, payload: MatrixRowEditPayload) => void;
  onMoveRow: (rowIndex: number, direction: -1 | 1) => void;
  onReorderRow?: (fromIdx: number, toIdx: number) => void;
  onDeleteRow: (rowIndex: number) => void;
  onDeleteColumn: (prodKey: string) => void;
  onEditColumn?: (prodKey: string, nextMaterialCode: string, nextProductDescription: string) => void;
  onClearEmptyRows?: () => void;
  onDeleteDemand?: () => void;
  onRenameVehicleNo: (newVehicleNo: string) => void;
  onUpdateDemandHeader?: (payload: DemandHeaderEditPayload) => void;
  headerEditOpen?: boolean;
  onToggleHeaderEdit?: () => void;
  onAppendParties: (rawParties: string) => boolean;
  onOpenManualModal: () => void;
  onOpenManualExcelModal?: () => void;
  onSplitRowsToTruck: (rowIndices: number[], newVehicleNo: string) => boolean;
  onSaveEditedDemand: () => void;
  onExportSapPunch: () => void;
  onOpenRowWise: () => void;
  onOpenMarkObdModal: () => void;
  onGoToQuickInput: () => void;
  onOpenQuickInputPopup?: () => void;
  onClearAndOpenQuickPopup?: () => void;
  onExportCurrentSheet: () => void;
  onExportWorkbook: () => void;
  onOpenReverseLoading?: () => void;
  onOpenLoadingSequence?: () => void;
  onOpenA5Challan?: () => void;
  onOpenDeliverySlips?: () => void;
  onOpenBatchChallan?: () => void;
  onOpenThermalSlip?: () => void;
  onOpenBatchThermalSlips?: () => void;
  onOpenTruckBalancer?: () => void;
  onOpenQrDownload?: () => void;
  onOpenQrScanner?: () => void;
  showQrOnDemands?: boolean;
  onToggleShowQrOnDemands?: () => void;
  onOpenDowngradeModal?: () => void;
  onOpenBorrowStockModal?: () => void;
  onApplyFairRationing?: (shortages: VariantShortageInfo[]) => void;
  onFitAvailableFgFifo?: (shortages: VariantShortageInfo[]) => void;
  sapStripOpen?: boolean;
  onToggleSapStrip?: () => void;
  onSaveMilkRunTemplate?: (name: string) => void;
  partyRouteMaster?: PartyRouteMasterEntry[];
  onOpenSkippedDrawer?: () => void;
  onOpenMasterSheet?: () => void;
  baselineMatrix?: DemandMatrixData | null;
  onOpenPartyHistory?: (target: { drCode?: string; agNo?: string; partyName?: string }) => void;
  branding?: WorkspaceBrandingConfig;
  onOpenBillingChallan?: () => void;
  onOpenBrandStudio?: () => void;
  customFields?: CustomDemandFieldDef[];
  customRules?: CustomDispatchRule[];
  customTemplates?: CustomMessageTemplate[];
  onOpenSelfBuilder?: () => void;
  shortNameAliases?: ShortNameAliases;
  dayCloseLocked?: DayCloseRecord | null;
  onTogglePostponeDemand?: (
    demandId: string,
    nextStatus: 'POSTPONED_HOLD' | 'ACTIVE',
    reason?: string
  ) => void;
  onQuickReassignHoldVehicle?: (demandId: string, newVehicleNo: string) => void;
  onUnlockDayClose?: (dateIso: string) => void;
  onAutoLinkManualSos?: () => void;
  onSyncReducedVa05Impacts?: (impacts: Va05DemandImpact[]) => void;
  onOpenPasteVa05?: () => void;
  onOpenBotQueue?: (demandId?: string) => void;
  onRunDemandRemainingBot?: (demandId: string) => void;
}

export const DemandViewPage: React.FC<DemandViewPageProps> = React.memo(({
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
  onBatchQuantityUpdates,
  onSalesOrderChange,
  onInlineRowFieldChange,
  onFillRowFieldDown,
  onEditRow,
  onMoveRow,
  onReorderRow,
  onDeleteRow,
  onDeleteColumn,
  onEditColumn,
  onClearEmptyRows,
  onDeleteDemand,
  onRenameVehicleNo,
  onUpdateDemandHeader,
  headerEditOpen,
  onToggleHeaderEdit,
  onAppendParties,
  onOpenManualModal,
  onOpenManualExcelModal,
  onSplitRowsToTruck,
  onSaveEditedDemand,
  onExportSapPunch,
  onOpenRowWise,
  onOpenMarkObdModal,
  onGoToQuickInput,
  onOpenQuickInputPopup,
  onClearAndOpenQuickPopup,
  onExportCurrentSheet,
  onExportWorkbook,
  onOpenReverseLoading,
  onOpenLoadingSequence,
  onOpenA5Challan,
  onOpenDeliverySlips,
  onOpenBatchChallan,
  onOpenThermalSlip,
  onOpenBatchThermalSlips,
  onOpenTruckBalancer,
  onOpenQrDownload,
  onOpenQrScanner,
  showQrOnDemands = true,
  onToggleShowQrOnDemands,
  onOpenDowngradeModal,
  onOpenBorrowStockModal,
  onApplyFairRationing,
  onFitAvailableFgFifo,
  sapStripOpen = false,
  onToggleSapStrip,
  onSaveMilkRunTemplate,
  partyRouteMaster = [],
  onOpenSkippedDrawer,
  onOpenMasterSheet,
  baselineMatrix = null,
  onOpenPartyHistory,
  branding,
  onOpenBillingChallan,
  onOpenBrandStudio,
  customFields = [],
  customRules = [],
  customTemplates = [],
  onOpenSelfBuilder,
  shortNameAliases,
  dayCloseLocked = null,
  onTogglePostponeDemand,
  onQuickReassignHoldVehicle,
  onUnlockDayClose,
  onAutoLinkManualSos,
  onSyncReducedVa05Impacts,
  onOpenPasteVa05,
  onOpenBotQueue,
  onRunDemandRemainingBot,
}) => {
  const [holdAssignVehDraft, setHoldAssignVehDraft] = useState('');
  const [postponeReasonDraft, setPostponeReasonDraft] = useState('Truck Pending / Evening Hold');
  const [showAddPartyBar, setShowAddPartyBar] = useState(false);
  const [splitScreenMode, setSplitScreenMode] = useState(false);
  const [selectedCustomTplId, setSelectedCustomTplId] = useState('');
  const [copiedCustomTpl, setCopiedCustomTpl] = useState(false);
  const [skippedPartySearch, setSkippedPartySearch] = useState('');
  const [skippedRouteOnly, setSkippedRouteOnly] = useState(false);
  const [showGatePassBar, setShowGatePassBar] = useState(false);
  const [localHeaderBar, setLocalHeaderBar] = useState(false);
  const showHeaderEditBar = headerEditOpen !== undefined ? headerEditOpen : localHeaderBar;
  const toggleHeaderEditBar = () => {
    if (onToggleHeaderEdit) onToggleHeaderEdit();
    else setLocalHeaderBar((v) => !v);
  };
  const [hdrVehicleDraft, setHdrVehicleDraft] = useState('');
  const [hdrRouteDraft, setHdrRouteDraft] = useState('');
  const [hdrDateTimeDraft, setHdrDateTimeDraft] = useState('');
  const [hdrChannelDraft, setHdrChannelDraft] = useState<DispatchChannel>('STANDARD');
  const [hdrPosDraft, setHdrPosDraft] = useState('');
  const [hdrApplyRouteRows, setHdrApplyRouteRows] = useState(true);
  const [showTemplateBar, setShowTemplateBar] = useState(false);
  const [templateNameDraft, setTemplateNameDraft] = useState('');
  const [addPartyInput, setAddPartyInput] = useState('');
  const [editingVehicle, setEditingVehicle] = useState(false);
  const [vehicleDraft, setVehicleDraft] = useState('');
  const [copiedSlip, setCopiedSlip] = useState(false);
  const [copiedPartyUpdate, setCopiedPartyUpdate] = useState(false);
  const [copiedTransporterMemo, setCopiedTransporterMemo] = useState(false);
  const [selectedRows, setSelectedRows] = useState<Set<number>>(new Set());
  const [splitVehicleDraft, setSplitVehicleDraft] = useState('');
  const [kantaGuardWarning, setKantaGuardWarning] = useState('');
  const [toolsCollapsed, setToolsCollapsed] = useState(false);
  const [freezePanes, setFreezePanes] = useState(false);
  const [sanityExpanded, setSanityExpanded] = useState(false);
  const [va05Expanded, setVa05Expanded] = useState(false);
  const [accuracyGateLock, setAccuracyGateLock] = useState<boolean>(() => loadAccuracyGateLock());
  const [gateBlockNotice, setGateBlockNotice] = useState<{
    actionLabel: string;
    actionFn: () => void;
  } | null>(null);
  const [showPrintSetupBar, setShowPrintSetupBar] = useState(false);
  const [printSettings, setPrintSettings] = useState<DemandPrintSettings>(() =>
    loadDemandPrintSettings()
  );
  const [computedFitPct, setComputedFitPct] = useState<number>(100);
  const printAreaRef = useRef<HTMLDivElement | null>(null);
  const cachedPdfQrUrlRef = useRef<string | undefined>(undefined);

  const sanityReport = useMemo(() => {
    if (!matrix || matrix.isMultiDemand) return null;
    return analyzeDemandSanityIssues(matrix, cleanedData, archive);
  }, [matrix, archive, cleanedData]);

  const va05Impacts = useMemo(() => {
    if (!matrix || matrix.isMultiDemand) return [];
    return analyzeVa05DemandImpacts(matrix, cleanedData, archive);
  }, [matrix, cleanedData, archive]);

  const editDiffSummary = useMemo(() => {
    if (
      !matrix ||
      matrix.isMultiDemand ||
      !baselineMatrix ||
      baselineMatrix.demandId.trim().toUpperCase() !== matrix.demandId.trim().toUpperCase()
    ) {
      return null;
    }
    const baseOcc = new Map<string, number>();
    const baseByKey = new Map<string, DemandMatrixData['rows'][number]>();
    for (const r of baselineMatrix.rows) {
      const k = (r.orderKey || `${r.drCode}_${r.salesOrder}`).toUpperCase();
      const occ = baseOcc.get(k) || 0;
      baseOcc.set(k, occ + 1);
      baseByKey.set(`${k}__${occ}`, r);
    }
    const curOcc = new Map<string, number>();
    let addedBags = 0;
    let removedBags = 0;
    let changedRows = 0;
    const seenBaseKeys = new Set<string>();
    for (const row of matrix.rows) {
      const k = (row.orderKey || `${row.drCode}_${row.salesOrder}`).toUpperCase();
      const occ = curOcc.get(k) || 0;
      curOcc.set(k, occ + 1);
      const fullKey = `${k}__${occ}`;
      const bRow = baseByKey.get(fullKey);
      if (bRow) seenBaseKeys.add(fullKey);
      const prodKeys = new Set<string>([
        ...Object.keys(row.quantities || {}),
        ...Object.keys(bRow?.quantities || {}),
      ]);
      let rowChanged = !bRow;
      for (const pk of prodKeys) {
        const curQ = Number(row.quantities?.[pk]) || 0;
        const baseQ = Number(bRow?.quantities?.[pk]) || 0;
        if (curQ !== baseQ) {
          rowChanged = true;
          if (curQ > baseQ) addedBags += curQ - baseQ;
          else removedBags += baseQ - curQ;
        }
      }
      if (rowChanged) changedRows += 1;
    }
    for (const [fk, bRow] of baseByKey.entries()) {
      if (seenBaseKeys.has(fk)) continue;
      changedRows += 1;
      for (const q of Object.values(bRow.quantities || {})) {
        removedBags += Number(q) || 0;
      }
    }
    if (changedRows === 0 && addedBags === 0 && removedBags === 0) return null;
    return {
      addedBags,
      removedBags,
      changedRows,
      netDelta: addedBags - removedBags,
    };
  }, [matrix, baselineMatrix]);

  const selectedStatusSummary = useMemo(() => {
    if (!matrix || selectedRows.size === 0) return null;
    let bags = 0;
    let weightKg = 0;
    const prodWeightMap = new Map<string, number>();
    for (const p of matrix.products) {
      prodWeightMap.set(
        p.key,
        parseUnitWeightKg(p.productDescription, defaultBagWeightKg || 50).kg
      );
    }
    selectedRows.forEach((idx) => {
      const r = matrix.rows[idx];
      if (!r) return;
      for (const p of matrix.products) {
        const q = Number(r.quantities[p.key]) || 0;
        if (q > 0) {
          bags += q;
          weightKg += q * (prodWeightMap.get(p.key) || 50);
        }
      }
    });
    return {
      count: selectedRows.size,
      bags,
      mt: weightKg / 1000,
    };
  }, [matrix, selectedRows, defaultBagWeightKg]);

  const knownVehicles = useMemo(
    () => buildKnownVehicleSuggestions(vehicleDirectory, archive),
    [vehicleDirectory, archive]
  );

  useEffect(() => {
    try {
      window.localStorage.setItem(
        DEMAND_PRINT_SETTINGS_STORAGE_KEY,
        JSON.stringify(printSettings)
      );
      window.dispatchEvent(new Event(DEMAND_PRINT_SETTINGS_EVENT));
    } catch {
      // Ignore storage errors
    }
  }, [printSettings]);

  useEffect(() => {
    if (!matrix || matrix.isMultiDemand || !showQrOnDemands) {
      cachedPdfQrUrlRef.current = undefined;
      return;
    }
    let cancelled = false;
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
        if (!cancelled) {
          cachedPdfQrUrlRef.current = res.dataUrl || undefined;
        }
      })
      .catch(() => {
        if (!cancelled) cachedPdfQrUrlRef.current = undefined;
      });
    return () => {
      cancelled = true;
    };
  }, [matrix, archive, logisticsMeta, showQrOnDemands]);

  // Inject dynamic @page rule for Demand Print orientation & margin
  useEffect(() => {
    if (typeof document === 'undefined') return;
    const styleId = 'gd-dynamic-print-page';
    let styleEl = document.getElementById(styleId) as HTMLStyleElement | null;
    if (!styleEl) {
      styleEl = document.createElement('style');
      styleEl.id = styleId;
      document.head.appendChild(styleEl);
    }
    const marginMm =
      printSettings.marginPreset === 'narrow'
        ? 4
        : printSettings.marginPreset === 'wide'
        ? 12
        : 8;
    styleEl.textContent = `@media print { @page { size: A4 ${printSettings.orientation}; margin: ${marginMm}mm; } }`;
    return () => {
      const existing = document.getElementById(styleId);
      if (existing && existing.parentNode) {
        existing.parentNode.removeChild(existing);
      }
    };
  }, [printSettings.orientation, printSettings.marginPreset]);

  useEffect(() => {
    if (!matrix) return;
    setHdrVehicleDraft(matrix.vehicleNo || '');
    setHdrRouteDraft(matrix.route || '');
    let dtVal = '';
    if (matrix.dateTime) {
      const parsed = new Date(matrix.dateTime);
      if (!Number.isNaN(parsed.getTime())) {
        const pad = (n: number) => String(n).padStart(2, '0');
        dtVal = `${parsed.getFullYear()}-${pad(parsed.getMonth() + 1)}-${pad(
          parsed.getDate()
        )}T${pad(parsed.getHours())}:${pad(parsed.getMinutes())}`;
      }
    }
    setHdrDateTimeDraft(dtVal);
    setHdrChannelDraft((matrix.planChannel || 'STANDARD') as DispatchChannel);
    setHdrPosDraft(matrix.posCode || '');
  }, [
    matrix?.demandId,
    matrix?.vehicleNo,
    matrix?.route,
    matrix?.dateTime,
    matrix?.planChannel,
    matrix?.posCode,
  ]);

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
  const isDayClosedLocked = Boolean(!matrix?.isMultiDemand && dayCloseLocked);
  const isDemandLocked = Boolean(
    matrix &&
      !matrix.isMultiDemand &&
      (isDayClosedLocked ||
        logisticsMeta?.isLocked === true ||
        (logisticsMeta?.isLocked !== false && isAutoLockTriggered))
  );
  const isHoldOrPostponed = Boolean(
    matrix &&
      !matrix.isMultiDemand &&
      (isHoldPlaceholderVehicle(matrix.vehicleNo) ||
        logisticsMeta?.carryForwardStatus === 'POSTPONED_HOLD')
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

  const accuracyGate = useMemo(() => {
    if (!matrix || matrix.isMultiDemand) return null;
    return evaluateAccuracyGate({
      matrix,
      sanityReport,
      va05Impacts,
      shortVariantCount: shortVariantsOnly.length,
    });
  }, [matrix, sanityReport, va05Impacts, shortVariantsOnly.length]);

  useEffect(() => {
    saveAccuracyGateLock(accuracyGateLock);
    if (!accuracyGateLock || accuracyGate?.passed) {
      setGateBlockNotice(null);
    }
  }, [accuracyGateLock, accuracyGate?.passed]);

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
    const pct = fitDemandSheetForPrint(wrapper, printSettings, { forceFitOnePage: true });
    setComputedFitPct(pct);
  };

  const resetA4PrintScale = () => {
    const dynStyle = document.getElementById('gd-dynamic-page-rule');
    if (dynStyle) dynStyle.remove();
    const wrapper = printAreaRef.current;
    if (wrapper) {
      resetPrintableElementVars(wrapper);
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
  }, [
    matrix?.demandId,
    matrix?.rows.length,
    matrix?.products.length,
    printSettings,
  ]);

  const runPrintA4Raw = () => {
    computeAndApplyA4PrintScale();
    window.print();
  };

  const runDownloadPdfRaw = () => {
    if (!matrix) return;
    const enriched = enrichMatrixOrderMetadata(matrix, cleanedData, archive);
    downloadDemandPdf(enriched, {
      obdNo: demandArchiveMeta.obdNo,
      meta: logisticsMeta,
      defaultBagWeightKg,
      qrDataUrl: showQrOnDemands ? cachedPdfQrUrlRef.current : undefined,
      fitMode: printSettings.pageFitMode,
      customScalePct: printSettings.customScalePct,
      orientation: printSettings.orientation,
      marginPreset: printSettings.marginPreset,
      halfPage: printSettings.pageFitMode === 'half_page',
      showCutLine: printSettings.showHalfPageCutLine,
      fontFamily: printSettings.fontFamily,
      fontScale: Number((printSettings.fontSizePt / 9.8).toFixed(2)),
      showVehCol: printSettings.showVehCol,
      showRouteCol: printSettings.showRouteCol,
      showAgCol: printSettings.showAgCol,
      showDrCol: printSettings.showDrCol,
      showSoCol: printSettings.showSoCol,
      showSoDateCol: printSettings.showSoDateCol,
      showDistChCol: printSettings.showDistChCol,
      showPlantCode: printSettings.showPlantCode,
      showLineItemNo: printSettings.showLineItemNo,
      showRemarkCol: printSettings.showRemarkCol,
      boldNumbers: printSettings.boldDataNumbers,
      bwPrint: printSettings.bwHighContrast,
      branding,
    });
  };

  const guardGateExportAction = (actionLabel: string, fn: () => void) => {
    if (accuracyGateLock && accuracyGate && !accuracyGate.passed) {
      playSoundFx('alert_warn');
      setGateBlockNotice({ actionLabel, actionFn: fn });
      return;
    }
    setGateBlockNotice(null);
    fn();
  };

  const handlePrintA4SinglePage = () => guardGateExportAction('Print Demand Sheet', runPrintA4Raw);

  const handleDownloadActiveDemandPdf = () =>
    guardGateExportAction('Download Demand PDF', runDownloadPdfRaw);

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
    if ((!showAddPartyBar && !splitScreenMode) || !matrix) return [];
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
        availKg: number;
      }
    >();
    const bagKg = defaultBagWeightKg || 50;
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
      const unitKg = parseUnitWeightKg(row.productDescription || row.productCode, bagKg).kg;
      const ag = extractAgency(row.agency, row.partyName);
      const token = ag || row.posCode || dr || so;
      const key = `${token}||${dr}||${so}`;
      const prev = map.get(key);
      if (prev) {
        prev.availQty += avail;
        prev.availKg += avail * unitKg;
      } else {
        map.set(key, {
          token,
          agNo: ag,
          drCode: dr,
          salesOrder: so,
          partyName: row.partyName,
          route: row.route,
          availQty: avail,
          availKg: avail * unitKg,
        });
      }
    }
    const q = skippedPartySearch.trim().toLowerCase();
    const list = Array.from(map.values()).map((p) => ({
      ...p,
      availMt: Math.round((p.availKg / 1000) * 100) / 100,
    }));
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
  }, [
    showAddPartyBar,
    splitScreenMode,
    matrix,
    cleanedData,
    archive,
    skippedPartySearch,
    skippedRouteOnly,
    defaultBagWeightKg,
  ]);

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
    const matCodeRow = ['', '', '', '', '', '', '', '', '', 'Material Code', ...matrix.products.map((p) => p.materialCode), '', ''].join('\t');
    const headerRow = [
      'SR',
      'Vehicle No',
      'Route',
      'AG No',
      'DR Code',
      'Sales Order',
      'SO Date',
      'Dist. Chl',
      'Plant',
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
        row.orderDate ? formatDisplayDate(row.orderDate) : '',
        row.distributionChannel || '',
        summarizeRowPlants(row.plantCodes, row.quantities, row.plantCode),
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

  const customRuleMatches = useMemo(() => {
    if (!matrix || customRules.length === 0) return [];
    return evaluateCustomRulesForMatrix({
      rules: customRules,
      matrix,
      meta: logisticsMeta,
      obdNo: demandArchiveMeta.obdNo,
      defaultBagWeightKg,
    });
  }, [customRules, matrix, logisticsMeta, demandArchiveMeta.obdNo, defaultBagWeightKg]);

  const activeCustomFields = useMemo(
    () => customFields.filter((f) => f.enabled),
    [customFields]
  );

  const zeroQtyRowCount = useMemo(() => {
    if (!matrix || matrix.isMultiDemand || matrix.rows.length <= 1) return 0;
    const zeros = matrix.rows.filter(
      (r) => !matrix.products.some((p) => (Number(r.quantities[p.key]) || 0) > 0)
    ).length;
    return zeros < matrix.rows.length ? zeros : 0;
  }, [matrix]);

  const activeCustomTemplates = useMemo(
    () => customTemplates.filter((t) => t.enabled),
    [customTemplates]
  );

  const selectedCustomTemplate = useMemo(() => {
    if (activeCustomTemplates.length === 0) return null;
    return (
      activeCustomTemplates.find((t) => t.id === selectedCustomTplId) ||
      activeCustomTemplates[0]
    );
  }, [activeCustomTemplates, selectedCustomTplId]);

  const customTemplatePreviewText = useMemo(() => {
    if (!matrix || !selectedCustomTemplate) return '';
    return renderCustomTemplate({
      template: selectedCustomTemplate,
      matrix,
      meta: logisticsMeta,
      obdNo: demandArchiveMeta.obdNo,
      customFields,
      defaultBagWeightKg,
    });
  }, [matrix, selectedCustomTemplate, logisticsMeta, demandArchiveMeta.obdNo, customFields, defaultBagWeightKg]);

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
      customFields,
    });
    return buildWhatsAppShareUrl(logisticsMeta?.driverMobile || '', text);
  }, [matrix, archive, logisticsMeta, defaultBagWeightKg, customFields]);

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
        customFields,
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

  const handleCopyTransporterMemo = async () => {
    if (!matrix) return;
    const wSummary = computeMatrixWeightSummary(
      matrix,
      defaultBagWeightKg,
      logisticsMeta?.truckCapacityMt || 0
    );
    const parties = matrix.rows
      .map((r) => {
        const bags = matrix.products.reduce(
          (s, p) => s + (Number(r.quantities[p.key]) || 0),
          0
        );
        return {
          codeLabel: r.posCode ? r.posCode : r.agNo ? `AG ${r.agNo}` : r.drCode,
          partyName: r.partyName,
          bags,
          route: r.route || '',
        };
      })
      .filter((x) => x.bags > 0)
      .map((x, idx) => ({ stopNo: idx + 1, ...x }));

    const msg = buildTransporterDispatchMemo({
      vehicleNo: matrix.vehicleNo || '',
      route: matrix.route || 'ALL',
      planDateLabel: formatDisplayDate(matrix.dateTime),
      demandId: matrix.demandId,
      colorCode: matrix.colorCode,
      transporterName: logisticsMeta?.transporterName || '',
      driverName: logisticsMeta?.driverName || '',
      driverMobile: logisticsMeta?.driverMobile || '',
      capacityMt: logisticsMeta?.truckCapacityMt || 0,
      freightMode: logisticsMeta?.freightMode || '',
      freightRate: Math.max(0, Number(logisticsMeta?.freightRate) || 0),
      estimatedFreight: Math.max(0, Number(logisticsMeta?.freightAmount) || 0),
      totalBags: wSummary.totalBags,
      totalMt: wSummary.totalMt,
      parties,
      obdNo: demandArchiveMeta.obdNo,
      lrChallanNo: logisticsMeta?.lrChallanNo || '',
    });
    const ok = await copyTextToClipboard(msg, 'Transporter Dispatch Memo');
    if (ok) {
      setCopiedTransporterMemo(true);
      setTimeout(() => setCopiedTransporterMemo(false), 1800);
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

  const shortcutHandlersRef = useRef({
    downloadPdf: () => {},
    togglePrintSetup: () => {},
    toggleAddParty: () => {},
    toggleChangeGaadi: () => {},
    toggleGatePass: () => {},
    copyMatrixTsv: () => {},
    copyPartyUpdate: () => {},
    toggleToolsCollapsed: () => {},
    openTemplate: () => {
      if (matrix && !matrix.isMultiDemand && onSaveMilkRunTemplate) {
        setToolsCollapsed(false);
        setTemplateNameDraft(`${matrix.route || 'MIX'} Weekly Run`);
        setShowTemplateBar((v) => !v);
      }
    },
    toggleHalfPagePrint: () => {
      setShowPrintSetupBar(true);
      setPrintSettings((p) => ({
        ...p,
        pageFitMode: p.pageFitMode === 'half_page' ? 'full' : 'half_page',
      }));
    },
    resetPrintSetup: () => {
      setPrintSettings(DEFAULT_DEMAND_PRINT_SETTINGS);
    },
  });
  shortcutHandlersRef.current = {
    downloadPdf: handleDownloadActiveDemandPdf,
    togglePrintSetup: () => setShowPrintSetupBar((v) => !v),
    toggleAddParty: () => {
      if (!isDemandLocked) {
        setToolsCollapsed(false);
        setShowAddPartyBar((v) => !v);
      }
    },
    toggleChangeGaadi: () => {
      if (!isDemandLocked && matrix && !matrix.isMultiDemand) {
        setToolsCollapsed(false);
        setVehicleDraft(matrix.vehicleNo);
        setEditingVehicle((v) => !v);
      }
    },
    toggleGatePass: () => {
      if (matrix && !matrix.isMultiDemand) {
        setToolsCollapsed(false);
        setShowGatePassBar((v) => !v);
      }
    },
    copyMatrixTsv: () => {
      const tsv = buildMatrixTsv();
      if (tsv) void copyTextToClipboard(tsv, 'Demand Matrix (Excel TSV)');
    },
    copyPartyUpdate: () => {
      void handleCopyPartyDispatchUpdate();
    },
    toggleToolsCollapsed: () => setToolsCollapsed((v) => !v),
    openTemplate: () => {
      if (matrix && !matrix.isMultiDemand && onSaveMilkRunTemplate) {
        setToolsCollapsed(false);
        setTemplateNameDraft(`${matrix.route || 'MIX'} Weekly Run`);
        setShowTemplateBar((v) => !v);
      }
    },
    toggleHalfPagePrint: () => {
      setShowPrintSetupBar(true);
      setPrintSettings((p) => ({
        ...p,
        pageFitMode: p.pageFitMode === 'half_page' ? 'full' : 'half_page',
      }));
    },
    resetPrintSetup: () => {
      setPrintSettings(DEFAULT_DEMAND_PRINT_SETTINGS);
    },
  };

  useEffect(() => {
    const handler = (e: Event) => {
      const detail = (e as CustomEvent<{ action?: string }>).detail;
      const act = detail?.action;
      if (!act) return;
      if (act === 'download-pdf') shortcutHandlersRef.current.downloadPdf();
      else if (act === 'toggle-print-setup') shortcutHandlersRef.current.togglePrintSetup();
      else if (act === 'toggle-add-party') shortcutHandlersRef.current.toggleAddParty();
      else if (act === 'toggle-change-gaadi') shortcutHandlersRef.current.toggleChangeGaadi();
      else if (act === 'toggle-gate-pass') shortcutHandlersRef.current.toggleGatePass();
      else if (act === 'copy-matrix-tsv') shortcutHandlersRef.current.copyMatrixTsv();
      else if (act === 'copy-party-update') shortcutHandlersRef.current.copyPartyUpdate();
      else if (act === 'toggle-tools-collapsed') shortcutHandlersRef.current.toggleToolsCollapsed();
      else if (act === 'open-save-template') shortcutHandlersRef.current.openTemplate();
      else if (act === 'toggle-half-page-print') shortcutHandlersRef.current.toggleHalfPagePrint();
      else if (act === 'reset-print-setup') shortcutHandlersRef.current.resetPrintSetup();
    };
    window.addEventListener('gd-demand-action', handler);
    return () => window.removeEventListener('gd-demand-action', handler);
  }, []);

  if (!matrix) {
    return (
      <div className="bg-white border border-slate-200 rounded-lg p-12 text-center">
        <h2 className="text-lg font-semibold text-slate-900">No Active Demand Loaded</h2>
        <p className="text-sm text-slate-500 mt-1.5 max-w-md mx-auto">
          Generate a new vehicle demand in Quick Input or load a previously saved demand from the
          Archive to edit quantities and create an SAP punch list.
        </p>
        <div className="mt-5 flex flex-wrap items-center justify-center gap-2">
          {onOpenQuickInputPopup && (
            <button
              type="button"
              onClick={onOpenQuickInputPopup}
              title="Saare Quick Input functions ke sath Popup Window kholein [F4]"
              className="px-4 py-2 text-sm font-semibold text-white bg-indigo-700 hover:bg-indigo-800 rounded-md transition-colors whitespace-nowrap"
            >
              Open Quick Input Popup (F4)
            </button>
          )}
          {onClearAndOpenQuickPopup && (
            <button
              type="button"
              onClick={onClearAndOpenQuickPopup}
              title="Quick Input Clear karke Naya Popup kholein [Alt+Shift+Backspace]"
              className="px-4 py-2 text-sm font-semibold text-indigo-900 bg-indigo-50 border border-indigo-300 hover:bg-indigo-100 rounded-md transition-colors whitespace-nowrap"
            >
              Clear &amp; New Popup
            </button>
          )}
          <button
            type="button"
            onClick={onGoToQuickInput}
            className="px-4 py-2 text-sm font-medium text-white bg-blue-700 hover:bg-blue-800 rounded-md transition-colors whitespace-nowrap"
          >
            Go to Quick Input
          </button>
        </div>
      </div>
    );
  }

  return (
    <div className="space-y-3">
      <div className="no-print bg-white border border-slate-200 rounded-lg px-3 py-2 space-y-1.5">
        {/* Strip 1: Demand Info, Lock/Sync & Primary Daily Actions */}
        <div className="flex flex-wrap items-center justify-between gap-1.5">
          <div className="flex flex-wrap items-center gap-1.5 min-w-0">
            <h1 className="text-sm font-bold text-slate-900 whitespace-nowrap mr-0.5">
              {matrix.isMultiDemand
                ? 'Demand View (Multi-Demand)'
                : `Demand · ${matrix.vehicleNo} (${matrix.colorCode})`}
            </h1>
            {!matrix.isMultiDemand && demandArchiveMeta.isPunched && (
              <VerifiedStampBadge
                label="OBD DONE"
                sublabel={demandArchiveMeta.obdNo || undefined}
                tone="emerald"
              />
            )}
            {!matrix.isMultiDemand &&
              !demandArchiveMeta.isPunched &&
              logisticsMeta?.dockStage === 'OUT' && (
                <VerifiedStampBadge label="GATE OUT" tone="blue" />
              )}
            <span className="px-1.5 py-0.5 rounded text-[11px] font-mono-num font-medium bg-slate-100 text-slate-700 border border-slate-200 whitespace-nowrap">
              {matrix.rows.length} rows · {matrix.products.length} SKUs
            </span>
            <span
              className={`px-1.5 py-0.5 rounded text-[11px] font-mono-num font-semibold border whitespace-nowrap ${
                weightSummary.isOverloaded || isBagSpaceOverloaded
                  ? 'bg-red-50 text-red-800 border-red-300'
                  : 'bg-slate-50 text-slate-700 border-slate-200'
              }`}
            >
              {weightSummary.totalBags.toLocaleString()} units · {weightSummary.totalMt.toFixed(2)} MT
              {weightSummary.capacityMt > 0
                ? ` / ${weightSummary.capacityMt}T (${weightSummary.utilizationPct}%)`
                : ''}
            </span>
            {kantaNetMt > 0 && (
              <span
                className={`px-1.5 py-0.5 rounded border text-[11px] font-mono-num font-semibold whitespace-nowrap ${
                  Math.abs(kantaVarianceKg) > 100
                    ? 'bg-amber-50 border-amber-300 text-amber-900'
                    : 'bg-emerald-50 border-emerald-200 text-emerald-800'
                }`}
              >
                Kanta {kantaNetMt.toFixed(2)}T ({kantaVarianceKg >= 0 ? '+' : ''}
                {kantaVarianceKg}kg / {kantaVarianceBags >= 0 ? '+' : ''}
                {kantaVarianceBags}b)
              </span>
            )}
            {editDiffSummary && (
              <span
                title={`Before vs After Edit Diff: ${editDiffSummary.changedRows} changed row(s)`}
                className="px-1.5 py-0.5 rounded border border-indigo-300 bg-indigo-50 text-indigo-900 text-[11px] font-mono-num font-semibold whitespace-nowrap"
              >
                Edit Diff: {editDiffSummary.addedBags > 0 ? `+${editDiffSummary.addedBags}` : ''}
                {editDiffSummary.addedBags > 0 && editDiffSummary.removedBags > 0 ? ' / ' : ''}
                {editDiffSummary.removedBags > 0 ? `-${editDiffSummary.removedBags}` : ''} ({editDiffSummary.changedRows}r)
              </span>
            )}
            <button
              type="button"
              onClick={() => setFreezePanes((v) => !v)}
              title="Freeze Header, Party Name & Total Row while scrolling (Screen only)"
              className={`inline-flex items-center gap-1 px-2 py-1 text-[11px] font-medium rounded border transition-colors whitespace-nowrap ${
                freezePanes
                  ? 'bg-sky-700 text-white border-sky-700'
                  : 'bg-white text-slate-600 border-slate-200 hover:bg-slate-50'
              }`}
            >
              <PanelTop className="w-3 h-3" />
              <span>Freeze: {freezePanes ? 'ON' : 'OFF'}</span>
            </button>
            {!matrix.isMultiDemand && (
              <button
                type="button"
                onClick={() => setSplitScreenMode((v) => !v)}
                title="Split Screen: Left Pending Parties + Right Active Truck Demand (1-Click / Double-click Add)"
                className={`inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold rounded border transition-colors whitespace-nowrap ${
                  splitScreenMode
                    ? 'bg-indigo-700 text-white border-indigo-700'
                    : 'bg-indigo-50 text-indigo-900 border-indigo-200 hover:bg-indigo-100'
                }`}
              >
                <PanelLeftOpen className="w-3 h-3" />
                <span>Split View</span>
              </button>
            )}
            {onClearAndOpenQuickPopup && (
              <button
                type="button"
                onClick={onClearAndOpenQuickPopup}
                title="Quick Input clear karke naya Quick Input Popup kholein (Next Gaadi) [Alt+Shift+Backspace]"
                className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold rounded border border-indigo-300 bg-indigo-600 text-white hover:bg-indigo-700 transition-colors whitespace-nowrap"
              >
                <Plus className="w-3 h-3" />
                <span>Clear → Popup</span>
                <kbd className="hidden 2xl:inline px-1 text-[9px] font-mono-num bg-white/20 border border-white/25 rounded">
                  Alt+⇧+⌫
                </kbd>
              </button>
            )}
            {onOpenQuickInputPopup && (
              <button
                type="button"
                onClick={onOpenQuickInputPopup}
                title="Saare functions ke sath Quick Input Popup kholein [F4]"
                className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold rounded border border-indigo-300 bg-white text-indigo-900 hover:bg-indigo-50 transition-colors whitespace-nowrap"
              >
                <ExternalLink className="w-3 h-3 text-indigo-700" />
                <span>Quick Popup</span>
                <kbd className="hidden 2xl:inline px-1 text-[9px] font-mono-num bg-indigo-50 text-indigo-800 border border-indigo-200 rounded">
                  F4
                </kbd>
              </button>
            )}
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
                  disabled={isDayClosedLocked}
                  title={
                    isDayClosedLocked
                      ? `Day ${dayCloseLocked?.dateIso} closed & locked`
                      : isDemandLocked
                      ? 'Demand locked against edits — click to Unlock [Alt+Shift+U]'
                      : 'Lock this demand against accidental edits [Alt+Shift+U]'
                  }
                  className={`inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold rounded border transition-colors whitespace-nowrap disabled:opacity-55 ${
                    isDemandLocked
                      ? 'bg-amber-100 text-amber-950 border-amber-400 hover:bg-amber-200'
                      : 'bg-white text-slate-600 border-slate-200 hover:bg-slate-50'
                  }`}
                >
                  {isDemandLocked ? (
                    <Lock className="w-3 h-3 text-amber-700" />
                  ) : (
                    <Unlock className="w-3 h-3 text-slate-500" />
                  )}
                  <span>{isDayClosedLocked ? 'Day Closed' : isDemandLocked ? 'Unlock to Edit' : 'Lock'}</span>
                  <kbd className="hidden 2xl:inline px-1 text-[9px] font-mono-num opacity-70 bg-black/5 rounded">
                    Alt+⇧+U
                  </kbd>
                </button>
                <button
                  type="button"
                  onClick={onToggleAutoSave}
                  title="Toggle Auto-Save & Sync [Alt+Shift+S]"
                  className={`inline-flex items-center gap-1 px-2 py-1 text-[11px] font-medium rounded border transition-colors whitespace-nowrap ${
                    autoSaveEnabled
                      ? 'bg-emerald-50 text-emerald-800 border-emerald-300 hover:bg-emerald-100'
                      : 'bg-white text-slate-600 border-slate-200 hover:bg-slate-50'
                  }`}
                >
                  <CheckCircle2 className="w-3 h-3" />
                  <span>{autoSaveEnabled ? (hasUnsavedEdits ? 'Syncing…' : 'Auto-Save') : 'Manual Save'}</span>
                </button>
                {accuracyGate && (
                  <button
                    type="button"
                    onClick={() => setAccuracyGateLock((v) => !v)}
                    title={`100% Pre-Gate Accuracy Lock (${accuracyGate.checks
                      .map((c) => `${c.passed ? 'OK' : 'ISSUE'}: ${c.label}`)
                      .join(' · ')}) — ON hone par Print/PDF/Challan tabhi niklega jab Real SAP SO, VA05 Match, Gaadi No & FG Stock sab 100% clear ho`}
                    className={`inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold rounded border transition-colors whitespace-nowrap ${
                      accuracyGateLock
                        ? accuracyGate.passed
                          ? 'bg-emerald-700 text-white border-emerald-700 hover:bg-emerald-800'
                          : 'bg-rose-700 text-white border-rose-700 hover:bg-rose-800'
                        : accuracyGate.passed
                        ? 'bg-emerald-50 text-emerald-800 border-emerald-200 hover:bg-emerald-100'
                        : 'bg-amber-50 text-amber-900 border-amber-300 hover:bg-amber-100'
                    }`}
                  >
                    <ShieldCheck className="w-3 h-3" />
                    <span>
                      {accuracyGateLock
                        ? accuracyGate.passed
                          ? '100% Gate Lock: PASS'
                          : `Gate Lock (${accuracyGate.blockerCount} Issue)`
                        : accuracyGate.passed
                        ? '100% Verified'
                        : `${accuracyGate.blockerCount} Gate Check`}
                    </span>
                  </button>
                )}
              </>
            )}
          </div>

          <div className="flex flex-wrap items-center gap-1">
            {!matrix.isMultiDemand && canUndo && !isDemandLocked && (
              <button
                type="button"
                onClick={onUndo}
                title="Undo last edit [Alt+Z]"
                className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded whitespace-nowrap"
              >
                <Undo2 className="w-3 h-3" />
                <span>Undo</span>
                <kbd className="hidden xl:inline px-1 text-[9px] font-mono-num opacity-70 bg-slate-100 border border-slate-300 rounded">
                  Alt+Z
                </kbd>
              </button>
            )}
            {!matrix.isMultiDemand && !isDemandLocked && onClearEmptyRows && zeroQtyRowCount > 0 && (
              <button
                type="button"
                onClick={onClearEmptyRows}
                title="Remove all 0-qty rows from this Demand"
                className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold text-amber-900 bg-amber-50 border border-amber-300 hover:bg-amber-100 rounded whitespace-nowrap"
              >
                <Trash2 className="w-3 h-3 text-amber-700" />
                <span>Clear {zeroQtyRowCount} Empty Row{zeroQtyRowCount === 1 ? '' : 's'}</span>
              </button>
            )}
            {!matrix.isMultiDemand && (
              <button
                type="button"
                disabled={isDemandLocked}
                onClick={onSaveEditedDemand}
                title="Save current Demand edits to Archive [Ctrl+S / Alt+S]"
                className={`inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold rounded transition-colors whitespace-nowrap disabled:opacity-45 disabled:cursor-not-allowed ${
                  hasUnsavedEdits
                    ? 'bg-blue-700 text-white hover:bg-blue-800'
                    : 'bg-slate-900 text-white hover:bg-slate-800'
                }`}
              >
                <Save className="w-3 h-3" />
                <span>2. Save</span>
                <kbd className="hidden xl:inline-block px-1 text-[9px] font-mono-num bg-white/15 border border-white/25 rounded">
                  Alt+S
                </kbd>
              </button>
            )}
            {!matrix.isMultiDemand && onDeleteDemand && (
              <button
                type="button"
                onClick={onDeleteDemand}
                title="Delete this entire Demand and restore open quantities"
                className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold text-red-700 bg-red-50 border border-red-300 hover:bg-red-100 rounded whitespace-nowrap"
              >
                <Trash2 className="w-3 h-3 text-red-600" />
                <span>Delete</span>
              </button>
            )}
            <button
              type="button"
              onClick={onExportSapPunch}
              title="Generate SAP Punch List [Alt+L]"
              className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded whitespace-nowrap"
            >
              <ClipboardList className="w-3 h-3" />
              <span>SAP Punch</span>
              <kbd className="hidden 2xl:inline px-1 text-[9px] font-mono-num opacity-70 bg-slate-100 border border-slate-300 rounded">
                Alt+L
              </kbd>
            </button>
            {onToggleSapStrip && (
              <button
                type="button"
                onClick={onToggleSapStrip}
                title="Floating Mini SAP Quick-Punch Strip (Copy Next SO + VL01N Lines)"
                className={`inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold rounded border whitespace-nowrap ${
                  sapStripOpen
                    ? 'bg-sky-700 text-white border-sky-700'
                    : 'bg-sky-50 text-sky-900 border-sky-300 hover:bg-sky-100'
                }`}
              >
                <ClipboardList className="w-3 h-3" />
                <span>SAP Strip</span>
              </button>
            )}
            {onOpenBotQueue && (
              <button
                type="button"
                onClick={() => onOpenBotQueue(matrix.isMultiDemand ? undefined : matrix.demandId)}
                title="Open Truck & Party Order Queue (Today + Pending) to Run or Skip individually"
                className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-bold text-indigo-900 bg-indigo-50 border border-indigo-300 hover:bg-indigo-100 rounded whitespace-nowrap"
              >
                <Bot className="w-3 h-3 text-indigo-700" />
                <span>Bot Queue</span>
              </button>
            )}
            {!matrix.isMultiDemand && onRunDemandRemainingBot && (
              <button
                type="button"
                onClick={() => onRunDemandRemainingBot(matrix.demandId)}
                title="Is Demand ki sabhi Pending / Baaki parties par SAP VL01N Bot chalayein (PC ya Phone Remote)"
                className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-bold text-white bg-emerald-700 border border-emerald-800 hover:bg-emerald-800 rounded whitespace-nowrap"
              >
                <Play className="w-3 h-3 fill-current" />
                <span>Run Baaki Bot</span>
              </button>
            )}
            {!matrix.isMultiDemand && (
              <button
                type="button"
                onClick={onOpenMarkObdModal}
                title="Mark SAP OBD / Billing No [Alt+O]"
                className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded whitespace-nowrap"
              >
                <CheckCircle2 className="w-3 h-3" />
                <span>Mark OBD</span>
                <kbd className="hidden 2xl:inline px-1 text-[9px] font-mono-num opacity-70 bg-slate-100 border border-slate-300 rounded">
                  Alt+O
                </kbd>
              </button>
            )}
            {onOpenQrDownload && (
              <button
                type="button"
                onClick={onOpenQrDownload}
                title="Open Unique Demand QR Card [Alt+Q]"
                className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold text-blue-900 bg-blue-50 border border-blue-300 hover:bg-blue-100 rounded whitespace-nowrap"
              >
                <QrCode className="w-3 h-3 text-blue-700" />
                <span>QR Card</span>
                <kbd className="hidden 2xl:inline px-1 text-[9px] font-mono-num opacity-70 bg-white border border-blue-200 rounded">
                  Alt+Q
                </kbd>
              </button>
            )}
            {onOpenQrScanner && (
              <button
                type="button"
                onClick={onOpenQrScanner}
                title="Scan Demand QR via Camera or Image [Alt+Shift+Q]"
                className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold text-sky-900 bg-sky-50 border border-sky-300 hover:bg-sky-100 rounded whitespace-nowrap"
              >
                <ScanLine className="w-3 h-3 text-sky-700" />
                <span>Scan QR</span>
              </button>
            )}
            {onToggleShowQrOnDemands && !matrix.isMultiDemand && (
              <button
                type="button"
                onClick={onToggleShowQrOnDemands}
                title="Toggle Unique QR stamp inside Demand Sheet header [Alt+Shift+3]"
                className={`inline-flex items-center gap-1 px-2 py-1 text-[11px] font-medium rounded border whitespace-nowrap ${
                  showQrOnDemands
                    ? 'bg-emerald-50 text-emerald-800 border-emerald-300'
                    : 'bg-white text-slate-600 border-slate-300'
                }`}
              >
                <QrCode className="w-3 h-3" />
                <span>QR: {showQrOnDemands ? 'ON' : 'OFF'}</span>
              </button>
            )}
            <button
              type="button"
              onClick={() =>
                setPrintSettings((p) => ({
                  ...p,
                  bwHighContrast: !p.bwHighContrast,
                }))
              }
              title="Demand print aur PDF me Colour OFF (Pure B&W) ya Colour ON rakhein"
              className={`inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold rounded border whitespace-nowrap ${
                printSettings.bwHighContrast
                  ? 'bg-slate-900 text-white border-slate-900'
                  : 'bg-pink-50 text-pink-900 border-pink-300 hover:bg-pink-100'
              }`}
            >
              <Palette className="w-3 h-3" />
              <span>Print Colour: {printSettings.bwHighContrast ? 'OFF (B&W)' : 'ON'}</span>
            </button>
            <button
              type="button"
              onClick={handlePrintA4SinglePage}
              title="Auto-fit Print per Page Setup [Ctrl+P]"
              className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded whitespace-nowrap"
            >
              <Printer className="w-3 h-3" />
              <span>Print {printSettings.bwHighContrast ? 'B&W' : 'Colour'}</span>
              <kbd className="hidden xl:inline px-1 text-[9px] font-mono-num opacity-70 bg-slate-100 border border-slate-300 rounded">
                Ctrl+P
              </kbd>
            </button>
            <button
              type="button"
              onClick={() => {
                setShowPrintSetupBar(true);
                setPrintSettings((p) => ({
                  ...p,
                  pageFitMode: p.pageFitMode === 'half_page' ? 'full' : 'half_page',
                }));
              }}
              title="Toggle Half-Page (50% A4) Auto-Fit Print & PDF [Ctrl+Alt+P]"
              className={`inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold rounded border whitespace-nowrap ${
                printSettings.pageFitMode === 'half_page'
                  ? 'bg-indigo-700 text-white border-indigo-700'
                  : 'bg-indigo-50 text-indigo-900 border-indigo-300 hover:bg-indigo-100'
              }`}
            >
              <SlidersHorizontal className="w-3 h-3" />
              <span>{printSettings.pageFitMode === 'half_page' ? 'Half Page: ON' : 'Half Page (50%)'}</span>
              <kbd className="hidden 2xl:inline px-1 text-[9px] font-mono-num opacity-80 bg-white/80 text-indigo-900 border border-indigo-200 rounded">
                Ctrl+Alt+P
              </kbd>
            </button>
            <button
              type="button"
              onClick={() => setShowPrintSetupBar((v) => !v)}
              title="Excel-like Page Setup: Rows, Columns, Font pt, 50% Half-Page & Scale [Alt+Shift+1]"
              className={`inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold rounded border whitespace-nowrap ${
                showPrintSetupBar
                  ? 'bg-slate-900 text-white border-slate-900'
                  : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
              }`}
            >
              <SlidersHorizontal className="w-3 h-3" />
              <span>Page Setup</span>
              <kbd className="hidden 2xl:inline px-1 text-[9px] font-mono-num opacity-70 bg-black/5 rounded">
                Alt+⇧+1
              </kbd>
            </button>
            <button
              type="button"
              onClick={() =>
                setPrintSettings((p) => ({ ...p, showSoDateCol: !p.showSoDateCol }))
              }
              title="Active Demand, Print & PDF mein Sales Order Date column ON/OFF karein"
              className={`inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold rounded border whitespace-nowrap ${
                printSettings.showSoDateCol
                  ? 'bg-emerald-50 text-emerald-900 border-emerald-300 hover:bg-emerald-100'
                  : 'bg-white text-slate-500 border-slate-300 hover:bg-slate-50'
              }`}
            >
              <span>SO Date: {printSettings.showSoDateCol ? 'ON' : 'OFF'}</span>
            </button>
            <button
              type="button"
              onClick={() =>
                setPrintSettings((p) => ({ ...p, showDistChCol: !p.showDistChCol }))
              }
              title="Print & PDF mein Dist. Channel column ON/OFF karein"
              className={`inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold rounded border whitespace-nowrap ${
                printSettings.showDistChCol
                  ? 'bg-emerald-50 text-emerald-900 border-emerald-300 hover:bg-emerald-100'
                  : 'bg-white text-slate-500 border-slate-300 hover:bg-slate-50'
              }`}
            >
              <span>Dist Chl: {printSettings.showDistChCol ? 'ON' : 'OFF'}</span>
            </button>
            <button
              type="button"
              onClick={() =>
                setPrintSettings((p) => ({ ...p, showPlantCode: !p.showPlantCode }))
              }
              title="Active Demand, Print & PDF mein Plant Code column & item tags ON/OFF karein"
              className={`inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold rounded border whitespace-nowrap ${
                printSettings.showPlantCode
                  ? 'bg-emerald-50 text-emerald-900 border-emerald-300 hover:bg-emerald-100'
                  : 'bg-white text-slate-500 border-slate-300 hover:bg-slate-50'
              }`}
            >
              <span>Plant: {printSettings.showPlantCode ? 'ON' : 'OFF'}</span>
            </button>
            <button
              type="button"
              onClick={() =>
                setPrintSettings((p) => ({ ...p, showLineItemNo: !p.showLineItemNo }))
              }
              title="Print & PDF mein Product Item No (#10/#20) ON/OFF karein"
              className={`inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold rounded border whitespace-nowrap ${
                printSettings.showLineItemNo
                  ? 'bg-emerald-50 text-emerald-900 border-emerald-300 hover:bg-emerald-100'
                  : 'bg-white text-slate-500 border-slate-300 hover:bg-slate-50'
              }`}
            >
              <span>Item #: {printSettings.showLineItemNo ? 'ON' : 'OFF'}</span>
            </button>
            <label
              title="Active Demand, Print aur PDF ke liye Font Style badlein"
              className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold rounded border border-slate-300 bg-white text-slate-700 whitespace-nowrap"
            >
              <span className="text-slate-500">Font:</span>
              <select
                aria-label="Demand Sheet Font Family"
                value={printSettings.fontFamily}
                onChange={(e) =>
                  setPrintSettings((p) => ({
                    ...p,
                    fontFamily: normalizeDemandFontFamily(e.target.value as DemandFontFamily),
                  }))
                }
                className="bg-transparent text-slate-900 font-semibold focus:outline-none cursor-pointer"
              >
                {DEMAND_FONT_FAMILY_OPTIONS.map((opt) => (
                  <option key={opt.id} value={opt.id}>
                    {opt.label}
                  </option>
                ))}
              </select>
            </label>
            <button
              type="button"
              onClick={() => setPrintSettings(DEFAULT_DEMAND_PRINT_SETTINGS)}
              title="Print, Font & Column settings ko Default par reset karein [Ctrl+Alt+L]"
              className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-100 rounded whitespace-nowrap"
            >
              <span>Default</span>
            </button>
            <button
              type="button"
              onClick={handleDownloadActiveDemandPdf}
              title="Download Demand Sheet PDF (.pdf) [Alt+Shift+J]"
              className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold text-rose-800 bg-rose-50 border border-rose-300 hover:bg-rose-100 rounded whitespace-nowrap"
            >
              <FileText className="w-3 h-3 text-rose-700" />
              <span>PDF</span>
              <kbd className="hidden 2xl:inline px-1 text-[9px] font-mono-num opacity-70 bg-white border border-rose-200 rounded">
                Alt+⇧+J
              </kbd>
            </button>
            <button
              type="button"
              onClick={onExportCurrentSheet}
              title="Download Current Demand Sheet .xlsx [Ctrl+Alt+E]"
              className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded whitespace-nowrap"
            >
              <Download className="w-3 h-3 text-blue-700" />
              <span>Sheet .xlsx</span>
            </button>
            <button
              type="button"
              onClick={onExportWorkbook}
              title="Download full multi-sheet Excel workbook [Alt+E]"
              className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded whitespace-nowrap"
            >
              <FileSpreadsheet className="w-3 h-3 text-emerald-700" />
              <span>Workbook .xlsx</span>
            </button>
            <button
              type="button"
              onClick={() => setToolsCollapsed((v) => !v)}
              title="Toggle extra toolbar rows [Alt+/]"
              className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-medium text-slate-600 bg-slate-100 border border-slate-200 hover:bg-slate-200 rounded whitespace-nowrap"
            >
              {toolsCollapsed ? 'Show Tools' : 'Compact'}
            </button>
          </div>
        </div>

        {/* Shared Vehicle Auto-Suggest Datalist for all Demand View Vehicle inputs */}
        <datalist id="dv-known-vehicles">
          {knownVehicles.map((v) => (
            <option key={v.vehicleNo} value={v.vehicleNo}>
              {v.transporterName || v.driverName || `${v.tripCount} trip(s)`}
            </option>
          ))}
        </datalist>

        {/* Excel-like Page Setup & Row / Column / Font / 50% Half-Page Panel */}
        {showPrintSetupBar && (
          <div className="pt-2.5 border-t border-slate-200 bg-slate-50/90 -mx-3 px-3 py-3 space-y-2.5 text-[11px]">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="font-semibold text-slate-900 flex items-center gap-1.5">
                <SlidersHorizontal className="w-3.5 h-3.5 text-blue-700" />
                <span>
                  Excel-Style Demand Page Setup (Row Height, Column Widths, Font Size &amp; 50% Half-Page Fit)
                </span>
              </div>
              <div className="flex flex-wrap items-center gap-2">
                <span className="font-mono-num text-slate-600">
                  Mode:{' '}
                  <strong>
                    {printSettings.pageFitMode === 'half_page'
                      ? `Half Page 50% (Auto ${computedFitPct}%)`
                      : printSettings.pageFitMode === 'full'
                      ? `1-Page Auto (${computedFitPct}%)`
                      : `Custom ${printSettings.customScalePct}%`}
                  </strong>
                </span>
                <button
                  type="button"
                  onClick={() => setPrintSettings(DEFAULT_DEMAND_PRINT_SETTINGS)}
                  title="Reset Page Setup [Ctrl+Alt+L]"
                  className="px-2 py-0.5 text-[10px] font-medium text-slate-600 bg-white border border-slate-300 rounded hover:bg-slate-100"
                >
                  Reset Default <span className="opacity-70">[Ctrl+Alt+L]</span>
                </button>
                <button
                  type="button"
                  onClick={handleDownloadActiveDemandPdf}
                  className="inline-flex items-center gap-1 px-2.5 py-1 font-semibold text-rose-800 bg-rose-50 border border-rose-300 hover:bg-rose-100 rounded"
                >
                  <FileText className="w-3 h-3" />
                  Export PDF
                </button>
                <button
                  type="button"
                  onClick={handlePrintA4SinglePage}
                  className="inline-flex items-center gap-1 px-2.5 py-1 font-semibold text-white bg-slate-900 hover:bg-slate-800 rounded"
                >
                  <Printer className="w-3 h-3" />
                  Print Preview
                </button>
              </div>
            </div>

            {/* Row 1: Fit Mode + Orientation + Margins + Custom Zoom */}
            <div className="flex flex-wrap items-center gap-2.5">
              <div className="inline-flex items-center rounded border border-slate-300 bg-white p-0.5">
                <button
                  type="button"
                  onClick={() => setPrintSettings((p) => ({ ...p, pageFitMode: 'full' }))}
                  className={`px-2.5 py-1 rounded font-semibold ${
                    printSettings.pageFitMode === 'full'
                      ? 'bg-blue-700 text-white'
                      : 'text-slate-700 hover:bg-slate-100'
                  }`}
                >
                  Force Fit 1 Page (100%)
                </button>
                <button
                  type="button"
                  onClick={() => setPrintSettings((p) => ({ ...p, pageFitMode: 'half_page' }))}
                  className={`px-2.5 py-1 rounded font-semibold ${
                    printSettings.pageFitMode === 'half_page'
                      ? 'bg-indigo-700 text-white'
                      : 'text-slate-700 hover:bg-slate-100'
                  }`}
                >
                  Half Page Auto (50%)
                </button>
                <button
                  type="button"
                  onClick={() => setPrintSettings((p) => ({ ...p, pageFitMode: 'custom_scale' }))}
                  className={`px-2.5 py-1 rounded font-semibold ${
                    printSettings.pageFitMode === 'custom_scale'
                      ? 'bg-slate-800 text-white'
                      : 'text-slate-700 hover:bg-slate-100'
                  }`}
                >
                  Custom Scale %
                </button>
              </div>

              {printSettings.pageFitMode === 'custom_scale' && (
                <label className="inline-flex items-center gap-2 bg-white px-2.5 py-1 rounded border border-slate-300">
                  <span className="font-medium text-slate-700">Zoom:</span>
                  <input
                    type="range"
                    min={35}
                    max={120}
                    step={2}
                    value={printSettings.customScalePct}
                    onChange={(e) =>
                      setPrintSettings((p) => ({
                        ...p,
                        customScalePct: Number(e.target.value) || 85,
                      }))
                    }
                    className="w-24 accent-blue-700"
                  />
                  <span className="font-mono-num font-bold text-blue-800 w-9 text-right">
                    {printSettings.customScalePct}%
                  </span>
                </label>
              )}

              {printSettings.pageFitMode === 'half_page' && (
                <label className="inline-flex items-center gap-1.5 cursor-pointer bg-indigo-50 px-2.5 py-1 rounded border border-indigo-200 text-indigo-950 font-medium">
                  <input
                    type="checkbox"
                    checked={printSettings.showHalfPageCutLine}
                    onChange={(e) =>
                      setPrintSettings((p) => ({ ...p, showHalfPageCutLine: e.target.checked }))
                    }
                    className="rounded border-indigo-300 text-indigo-700"
                  />
                  <span>Show Cut/Fold Line at 50%</span>
                </label>
              )}

              <label className="inline-flex items-center gap-1.5">
                <span className="font-medium text-slate-600">Font:</span>
                <select
                  value={printSettings.fontFamily}
                  onChange={(e) =>
                    setPrintSettings((p) => ({
                      ...p,
                      fontFamily: normalizeDemandFontFamily(e.target.value as DemandFontFamily),
                    }))
                  }
                  className="px-2 py-1 bg-white border border-slate-300 rounded font-medium"
                >
                  {DEMAND_FONT_FAMILY_OPTIONS.map((opt) => (
                    <option key={opt.id} value={opt.id}>
                      {opt.label}
                    </option>
                  ))}
                </select>
              </label>

              <label className="inline-flex items-center gap-1.5">
                <span className="font-medium text-slate-600">Page:</span>
                <select
                  value={printSettings.orientation}
                  onChange={(e) =>
                    setPrintSettings((p) => ({
                      ...p,
                      orientation: e.target.value === 'portrait' ? 'portrait' : 'landscape',
                    }))
                  }
                  className="px-2 py-1 bg-white border border-slate-300 rounded font-medium"
                >
                  <option value="landscape">A4 Landscape</option>
                  <option value="portrait">A4 Portrait</option>
                </select>
              </label>

              <label className="inline-flex items-center gap-1.5">
                <span className="font-medium text-slate-600">Margins:</span>
                <select
                  value={printSettings.marginPreset}
                  onChange={(e) =>
                    setPrintSettings((p) => ({
                      ...p,
                      marginPreset: e.target.value as 'narrow' | 'normal' | 'wide',
                    }))
                  }
                  className="px-2 py-1 bg-white border border-slate-300 rounded font-medium"
                >
                  <option value="narrow">Narrow (4mm)</option>
                  <option value="normal">Normal (8mm)</option>
                  <option value="wide">Wide (12mm)</option>
                </select>
              </label>
            </div>

            {/* Row 2: Font Size, Row Height Padding, Party Width, SKU Col Width */}
            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-2.5 pt-1 border-t border-slate-200/70">
              <div className="flex items-center justify-between gap-2 bg-white px-2.5 py-1.5 rounded border border-slate-300">
                <span className="font-medium text-slate-700 whitespace-nowrap">Font Size:</span>
                <div className="flex items-center gap-1.5 flex-1 justify-end">
                  <input
                    type="range"
                    min={7}
                    max={13}
                    step={0.5}
                    value={printSettings.fontSizePt}
                    onChange={(e) =>
                      setPrintSettings((p) => ({
                        ...p,
                        fontSizePt: clampNum(e.target.value, 7, 13, 9.8),
                      }))
                    }
                    className="w-20 accent-blue-700"
                  />
                  <span className="font-mono-num font-bold text-slate-900 w-11 text-right">
                    {printSettings.fontSizePt}pt
                  </span>
                </div>
              </div>

              <div className="flex items-center justify-between gap-2 bg-white px-2.5 py-1.5 rounded border border-slate-300">
                <span className="font-medium text-slate-700 whitespace-nowrap">Row Height/Pad:</span>
                <div className="flex items-center gap-1.5 flex-1 justify-end">
                  <input
                    type="range"
                    min={1}
                    max={14}
                    step={1}
                    value={printSettings.rowPaddingPx}
                    onChange={(e) =>
                      setPrintSettings((p) => ({
                        ...p,
                        rowPaddingPx: Math.round(clampNum(e.target.value, 1, 14, 5)),
                      }))
                    }
                    className="w-20 accent-blue-700"
                  />
                  <span className="font-mono-num font-bold text-slate-900 w-10 text-right">
                    {printSettings.rowPaddingPx}px
                  </span>
                </div>
              </div>

              <div className="flex items-center justify-between gap-2 bg-white px-2.5 py-1.5 rounded border border-slate-300">
                <span className="font-medium text-slate-700 whitespace-nowrap">Party Col Width:</span>
                <div className="flex items-center gap-1.5 flex-1 justify-end">
                  <input
                    type="range"
                    min={100}
                    max={280}
                    step={10}
                    value={printSettings.partyColWidthPx}
                    onChange={(e) =>
                      setPrintSettings((p) => ({
                        ...p,
                        partyColWidthPx: Math.round(clampNum(e.target.value, 100, 280, 155)),
                      }))
                    }
                    className="w-20 accent-blue-700"
                  />
                  <span className="font-mono-num font-bold text-slate-900 w-11 text-right">
                    {printSettings.partyColWidthPx}px
                  </span>
                </div>
              </div>

              <div className="flex items-center justify-between gap-2 bg-white px-2.5 py-1.5 rounded border border-slate-300">
                <span className="font-medium text-slate-700 whitespace-nowrap">SKU Col Width:</span>
                <div className="flex items-center gap-1.5 flex-1 justify-end">
                  <input
                    type="range"
                    min={36}
                    max={90}
                    step={2}
                    value={printSettings.skuColWidthPx}
                    onChange={(e) =>
                      setPrintSettings((p) => ({
                        ...p,
                        skuColWidthPx: Math.round(clampNum(e.target.value, 36, 90, 64)),
                      }))
                    }
                    className="w-20 accent-blue-700"
                  />
                  <span className="font-mono-num font-bold text-slate-900 w-10 text-right">
                    {printSettings.skuColWidthPx}px
                  </span>
                </div>
              </div>
            </div>

            {/* Row 3: Column Visibility & Formatting Toggles */}
            <div className="flex flex-wrap items-center gap-2 pt-1 border-t border-slate-200/70">
              <span className="font-semibold text-slate-700">Columns:</span>
              {(
                [
                  ['showVehCol', 'Vehicle No'],
                  ['showRouteCol', 'Route'],
                  ['showAgCol', 'AG No'],
                  ['showDrCol', 'DR Code'],
                  ['showSoCol', 'Sales Order'],
                  ['showSoDateCol', 'SO Date'],
                  ['showDistChCol', 'Dist. Chl'],
                  ['showPlantCode', 'Plant'],
                  ['showLineItemNo', 'Line Item #'],
                  ['showRemarkCol', 'Remark'],
                ] as const
              ).map(([field, label]) => (
                <button
                  key={field}
                  type="button"
                  onClick={() =>
                    setPrintSettings((p) => ({ ...p, [field]: !p[field] }))
                  }
                  className={`inline-flex items-center gap-1 px-2 py-0.5 rounded border font-semibold transition-colors ${
                    printSettings[field]
                      ? 'bg-emerald-50 text-emerald-900 border-emerald-300 hover:bg-emerald-100'
                      : 'bg-white text-slate-500 border-slate-300 hover:bg-slate-50'
                  }`}
                >
                  <span>
                    {label}: {printSettings[field] ? 'ON' : 'OFF'}
                  </span>
                </button>
              ))}

              <span className="h-4 w-px bg-slate-300 mx-0.5 hidden sm:inline-block" aria-hidden="true" />

              <label className="inline-flex items-center gap-1 cursor-pointer bg-white px-2 py-0.5 rounded border border-slate-300 font-medium">
                <input
                  type="checkbox"
                  checked={printSettings.boldDataNumbers}
                  onChange={(e) =>
                    setPrintSettings((p) => ({ ...p, boldDataNumbers: e.target.checked }))
                  }
                  className="rounded border-slate-300 text-blue-700"
                />
                <span>Bold Qty Numbers</span>
              </label>

              <label className="inline-flex items-center gap-1 cursor-pointer bg-white px-2 py-0.5 rounded border border-slate-300 font-medium">
                <input
                  type="checkbox"
                  checked={printSettings.bwHighContrast}
                  onChange={(e) =>
                    setPrintSettings((p) => ({ ...p, bwHighContrast: e.target.checked }))
                  }
                  className="rounded border-slate-300 text-blue-700"
                />
                <span>Colour OFF in Print &amp; PDF (Pure B&amp;W Ink Saver)</span>
              </label>
            </div>
          </div>
        )}

        {!toolsCollapsed && (
          <>
            {/* Strip 2: Edit, Party Additions & SAP / Clipboard Copy Tools */}
            <div className="pt-1.5 border-t border-slate-100 flex flex-wrap items-center gap-1.5 text-[11px]">
              {!matrix.isMultiDemand && onUpdateDemandHeader && (
                <button
                  type="button"
                  disabled={isDemandLocked}
                  onClick={toggleHeaderEditBar}
                  title="Edit Vehicle No, Route, Date/Time, Plan Channel & POS Code [Alt+Shift+H]"
                  className={`inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold rounded border transition-colors whitespace-nowrap disabled:opacity-45 ${
                    showHeaderEditBar
                      ? 'bg-blue-700 text-white border-blue-700'
                      : 'bg-blue-50 text-blue-900 border-blue-300 hover:bg-blue-100'
                  }`}
                >
                  <Pencil className="w-3 h-3" />
                  Edit Header
                </button>
              )}
              {!matrix.isMultiDemand && (
                <>
                  <button
                    type="button"
                    disabled={isDemandLocked}
                    onClick={() => setShowAddPartyBar((v) => !v)}
                    title="Add Skipped Agency inline [Alt+Shift+4]"
                    className={`inline-flex items-center gap-1 px-2 py-1 text-[11px] font-medium rounded border whitespace-nowrap disabled:opacity-45 ${
                      showAddPartyBar
                        ? 'bg-blue-50 text-blue-800 border-blue-300'
                        : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
                    }`}
                  >
                    <Plus className="w-3 h-3" />
                    Add Skipped Agency
                  </button>
                  {onOpenSkippedDrawer && (
                    <button
                      type="button"
                      disabled={isDemandLocked}
                      onClick={onOpenSkippedDrawer}
                      title="Open Fast Search & Multi-Select Skipped Orders Drawer [Ctrl+Alt+S]"
                      className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold text-amber-900 bg-amber-50 border border-amber-300 hover:bg-amber-100 rounded whitespace-nowrap disabled:opacity-45"
                    >
                      <Plus className="w-3 h-3" />
                      Fast Skipped
                      <kbd className="hidden xl:inline px-1 text-[9px] font-mono-num bg-white border border-amber-200 rounded">
                        Ctrl+Alt+S
                      </kbd>
                    </button>
                  )}
                  <button
                    type="button"
                    disabled={isDemandLocked}
                    onClick={onOpenManualModal}
                    title="Add Manual Line / POS Order [Alt+M]"
                    className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold text-indigo-800 bg-indigo-50 border border-indigo-300 hover:bg-indigo-100 rounded whitespace-nowrap disabled:opacity-45"
                  >
                    <Plus className="w-3 h-3" />
                    Manual Line / POS
                  </button>
                  {onOpenManualExcelModal && (
                    <button
                      type="button"
                      disabled={isDemandLocked}
                      onClick={onOpenManualExcelModal}
                      title="Upload Manual Excel (FG500014) [Alt+X]"
                      className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold text-teal-800 bg-teal-50 border border-teal-300 hover:bg-teal-100 rounded whitespace-nowrap disabled:opacity-45"
                    >
                      <FileSpreadsheet className="w-3 h-3" />
                      + Manual Excel
                    </button>
                  )}
                  {!editingVehicle ? (
                    <button
                      type="button"
                      disabled={isDemandLocked}
                      onClick={() => {
                        setVehicleDraft(matrix.vehicleNo);
                        setEditingVehicle(true);
                      }}
                      title="Rename Gaadi No [Alt+Shift+6]"
                      className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded whitespace-nowrap disabled:opacity-45"
                    >
                      <Pencil className="w-3 h-3 text-slate-500" />
                      Change Gaadi
                    </button>
                  ) : (
                    <form
                      className="inline-flex items-center gap-1"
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
                        list="dv-known-vehicles"
                        autoFocus
                        value={vehicleDraft}
                        onChange={(e) => setVehicleDraft(e.target.value.toUpperCase())}
                        placeholder="New Gaadi No"
                        className="px-2 py-0.5 text-[11px] font-mono-num uppercase border border-blue-400 rounded w-32 bg-white"
                      />
                      <button
                        type="submit"
                        className="px-2 py-0.5 text-[11px] font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded"
                      >
                        OK
                      </button>
                      <button
                        type="button"
                        onClick={() => setEditingVehicle(false)}
                        className="px-1.5 py-0.5 text-[11px] text-slate-600 hover:text-slate-900"
                      >
                        ×
                      </button>
                    </form>
                  )}
                  {onSaveMilkRunTemplate && (
                    <button
                      type="button"
                      onClick={() => {
                        setTemplateNameDraft(`${matrix.route || 'MIX'} Weekly Run`);
                        setShowTemplateBar((v) => !v);
                      }}
                      title="Save Weekly Milk-Run Template [Ctrl+Alt+M]"
                      className="gd-ui-btn inline-flex items-center gap-1 px-2 py-1 text-[11px] font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded whitespace-nowrap"
                    >
                      <BookmarkPlus className="w-3 h-3 text-teal-700" />
                      Save Template
                    </button>
                  )}
                  {onOpenMasterSheet && (
                    <button
                      type="button"
                      onClick={onOpenMasterSheet}
                      title="Open Vehicle & DR/Agency/Route Master Sheet [Ctrl+Alt+V]"
                      className="gd-ui-btn inline-flex items-center gap-1 px-2 py-1 text-[11px] font-medium text-teal-800 bg-teal-50 border border-teal-200 hover:bg-teal-100 rounded whitespace-nowrap"
                    >
                      <Truck className="w-3 h-3" />
                      Master Sheet
                    </button>
                  )}
                </>
              )}
              <button
                type="button"
                onClick={onOpenRowWise}
                title="Open Row-Wise Demand sheet [Alt+5]"
                className="gd-ui-btn inline-flex items-center gap-1 px-2 py-1 text-[11px] font-medium text-teal-800 bg-teal-50 border border-teal-300 hover:bg-teal-100 rounded whitespace-nowrap"
              >
                <List className="w-3 h-3" />
                Row-Wise
              </button>

              <span className="h-4 w-px bg-slate-200 mx-0.5 hidden sm:inline-block" aria-hidden="true" />

              <QuickCopyButton
                getText={() => uniqueSalesOrders.join('\n')}
                label={`Copy SOs (${uniqueSalesOrders.length})`}
                copiedLabel={`Copied ${uniqueSalesOrders.length} SOs`}
                toastLabel={`Sales Orders (${uniqueSalesOrders.length})`}
                title="Copy all unique Sales Orders [Alt+C]"
                disabled={uniqueSalesOrders.length === 0}
                tone="amber"
                shortcutHint="Alt+C"
                onCopied={() => markSalesOrdersCopied(uniqueSalesOrders)}
              />
              <QuickCopyButton
                getText={() => uniqueDrCodes.join('\n')}
                label={`Copy DRs (${uniqueDrCodes.length})`}
                copiedLabel={`Copied ${uniqueDrCodes.length} DRs`}
                toastLabel={`DR Codes (${uniqueDrCodes.length})`}
                title="Copy all unique DR Codes [Alt+Shift+K]"
                disabled={uniqueDrCodes.length === 0}
                tone="blue"
                shortcutHint="Alt+⇧+K"
              />
              <QuickCopyButton
                getText={buildMatrixTsv}
                label="Copy Matrix TSV"
                copiedLabel="Matrix Copied"
                toastLabel="Demand Matrix (Excel TSV)"
                title="Copy full demand matrix table for Excel"
              />
              <QuickCopyButton
                getText={() => buildSapVl01nGridText(matrix, materialSlocs)}
                label="VL01N Grid"
                copiedLabel="VL01N Copied"
                toastLabel="SAP VL01N Grid"
                title="Copy SO + Material + Qty + SLoc TSV grid [Alt+Shift+L]"
                tone="blue"
                shortcutHint="Alt+⇧+L"
              />
              <button
                type="button"
                onClick={handleDownloadSapVbs}
                title="Download SAP GUI .vbs script [Alt+Shift+X]"
                className="gd-ui-btn inline-flex items-center gap-1 px-2 py-1 text-[11px] font-medium text-indigo-900 bg-indigo-50 border border-indigo-300 hover:bg-indigo-100 rounded whitespace-nowrap"
              >
                <Download className="w-3 h-3 text-indigo-700" />
                SAP .vbs
              </button>
            </div>

            {/* Strip 3: Dock Stage, Capacity/Pack, Driver/Kanta, Challans, Truck Resize & WhatsApp */}
            <div className="pt-1.5 border-t border-slate-100 flex flex-wrap items-center gap-1.5 text-[11px]">
              {!matrix.isMultiDemand && (
                <>
                  <button
                    type="button"
                    onClick={() => setShowGatePassBar((v) => !v)}
                    className={`gd-ui-btn inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold rounded border whitespace-nowrap ${
                      showGatePassBar
                        ? 'bg-emerald-700 text-white border-emerald-700'
                        : 'bg-emerald-50 text-emerald-900 border-emerald-300 hover:bg-emerald-100'
                    }`}
                  >
                    <Truck className="w-3 h-3" />
                    Driver / Kanta / Freight
                  </button>

                  <div className="inline-flex flex-wrap items-center gap-0.5 bg-slate-50 border border-slate-200 rounded p-0.5">
                    {DOCK_STAGES.map((st) => {
                      const currentStage = logisticsMeta?.dockStage || 'PLANNED';
                      const active = currentStage === st.id;
                      const activeClassByStage: Record<DockStageId, string> = {
                        PLANNED: 'bg-slate-800 text-white',
                        GATE_IN: 'bg-sky-700 text-white',
                        LOADING: 'bg-blue-700 text-white',
                        KANTA: 'bg-amber-600 text-white',
                        OUT: 'bg-emerald-700 text-white',
                      };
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
                              playSoundFx('alert_warn');
                              setKantaGuardWarning(
                                `Kanta Gate Lock: Net Weight variance ${
                                  kantaVarianceKg > 0 ? `+${kantaVarianceKg}` : kantaVarianceKg
                                } kg (> ±250 kg). Override Reason likhkar hi Gaadi OUT karein!`
                              );
                              setShowGatePassBar(true);
                              return;
                            }
                            setKantaGuardWarning('');
                            if (st.id === 'KANTA') {
                              setShowGatePassBar(true);
                            }
                            playSoundFx(st.id === 'OUT' ? 'obd_done' : 'scanner_beep');
                            onUpdateLogisticsMeta(matrix.demandId, {
                              dockStage: st.id,
                              stageUpdatedAt: new Date().toISOString(),
                            });
                          }}
                          className={`px-1.5 py-0.5 rounded text-[10px] font-medium transition-colors whitespace-nowrap ${
                            active
                              ? activeClassByStage[st.id]
                              : 'text-slate-600 hover:bg-slate-200/70'
                          }`}
                        >
                          {st.label}
                        </button>
                      );
                    })}
                    {dockElapsedLabel && (
                      <span className="inline-flex items-center gap-0.5 px-1.5 text-[10px] font-mono-num text-slate-500">
                        <Clock className="w-2.5 h-2.5" />
                        {dockElapsedLabel}
                      </span>
                    )}
                  </div>

                  <label className="inline-flex items-center gap-1 text-slate-600">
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
                      className="px-1.5 py-0.5 text-[11px] font-mono-num bg-white border border-slate-300 rounded disabled:opacity-50"
                    >
                      {TRUCK_CAPACITY_PRESETS.map((mt) => (
                        <option key={mt} value={mt}>
                          {mt === 0 ? 'No Limit' : `${mt} MT`}
                        </option>
                      ))}
                    </select>
                  </label>
                  <label className="inline-flex items-center gap-1 text-slate-600">
                    <span>Bags:</span>
                    <input
                      type="number"
                      min={0}
                      step={10}
                      disabled={isDemandLocked}
                      value={logisticsMeta?.maxBags || 0}
                      onChange={(e) =>
                        onUpdateLogisticsMeta(matrix.demandId, {
                          maxBags: Math.max(0, Number(e.target.value) || 0),
                        })
                      }
                      className="w-14 px-1.5 py-0.5 text-[11px] font-mono-num bg-white border border-slate-300 rounded disabled:opacity-50"
                    />
                  </label>
                  <label className="inline-flex items-center gap-1 text-slate-600">
                    <span>Pack:</span>
                    <select
                      disabled={isDemandLocked}
                      value={defaultBagWeightKg}
                      onChange={(e) => onChangeDefaultBagWeightKg(Number(e.target.value) || 50)}
                      className="px-1.5 py-0.5 text-[11px] font-mono-num bg-white border border-slate-300 rounded disabled:opacity-50"
                    >
                      {[10, 20, 25, 40, 45, 50, 100].map((kg) => (
                        <option key={kg} value={kg}>
                          {kg}kg
                        </option>
                      ))}
                    </select>
                  </label>
                  <label className="inline-flex items-center gap-1 cursor-pointer px-1.5 py-0.5 rounded border border-amber-200 bg-amber-50 text-amber-900 font-medium whitespace-nowrap">
                    <input
                      type="checkbox"
                      disabled={isDemandLocked}
                      checked={Boolean(logisticsMeta?.holdForMillBatch)}
                      onChange={(e) =>
                        onUpdateLogisticsMeta(matrix.demandId, {
                          holdForMillBatch: e.target.checked,
                        })
                      }
                      className="rounded border-amber-400 text-amber-700"
                    />
                    <Factory className="w-3 h-3 text-amber-700" />
                    <span>Hold Mill</span>
                  </label>
                  {logisticsMeta?.holdForMillBatch && (
                    <input
                      type="text"
                      disabled={isDemandLocked}
                      value={logisticsMeta?.holdMillEta || ''}
                      onChange={(e) =>
                        onUpdateLogisticsMeta(matrix.demandId, { holdMillEta: e.target.value })
                      }
                      placeholder="ETA 15:30"
                      className="px-1.5 py-0.5 text-[11px] font-mono-num border border-amber-300 rounded w-20 bg-white"
                    />
                  )}
                </>
              )}

              {onOpenReverseLoading && (
                <button
                  type="button"
                  onClick={onOpenReverseLoading}
                  title="LIFO Reverse Loading Slip [Alt+F]"
                  className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-medium text-amber-900 bg-amber-50 border border-amber-300 hover:bg-amber-100 rounded whitespace-nowrap"
                >
                  <Layers className="w-3 h-3 text-amber-700" />
                  LIFO Slip
                </button>
              )}
              {onOpenLoadingSequence && (
                <button
                  type="button"
                  onClick={onOpenLoadingSequence}
                  title="Open Truck Loading Sequence & Bay Planner with Autofit Print [Ctrl+Alt+J]"
                  className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold text-sky-900 bg-sky-50 border border-sky-300 hover:bg-sky-100 rounded whitespace-nowrap"
                >
                  <Layers className="w-3 h-3 text-sky-700" />
                  Bay Sequence
                </button>
              )}
              {onOpenA5Challan && (
                <button
                  type="button"
                  onClick={() => guardGateExportAction('A5 Driver Challan', onOpenA5Challan)}
                  title="A5 Driver Gate Challan [Alt+T]"
                  className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-medium text-slate-800 bg-white border border-slate-300 hover:bg-slate-100 rounded whitespace-nowrap"
                >
                  <QrCode className="w-3 h-3 text-blue-700" />
                  A5 Challan
                </button>
              )}
              {!matrix.isMultiDemand && onOpenDeliverySlips && (
                <button
                  type="button"
                  onClick={() => guardGateExportAction('Party Delivery Slips', onOpenDeliverySlips)}
                  title="Party-wise Driver Delivery Proof Slips (1-Page Cut-Lines Print & PDF)"
                  className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold text-emerald-950 bg-emerald-50 border border-emerald-300 hover:bg-emerald-100 rounded whitespace-nowrap"
                >
                  <Scissors className="w-3 h-3 text-emerald-700" />
                  Delivery Slips
                </button>
              )}
              {onOpenBatchChallan && (
                <button
                  type="button"
                  onClick={onOpenBatchChallan}
                  title="Print Batch A5 Driver Gate Challans [Alt+Shift+A]"
                  className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-medium text-slate-800 bg-white border border-slate-300 hover:bg-slate-100 rounded whitespace-nowrap"
                >
                  <Printer className="w-3 h-3 text-slate-700" />
                  Batch A5
                </button>
              )}
              {!matrix.isMultiDemand && onOpenThermalSlip && (
                <button
                  type="button"
                  onClick={onOpenThermalSlip}
                  title="80mm Thermal Gate Token & Bag-Bundle Tag Print / PDF"
                  className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-medium text-slate-800 bg-white border border-slate-300 hover:bg-slate-100 rounded whitespace-nowrap"
                >
                  <Receipt className="w-3 h-3 text-emerald-700" />
                  80mm Slip
                </button>
              )}
              {onOpenBatchThermalSlips && (
                <button
                  type="button"
                  onClick={onOpenBatchThermalSlips}
                  title="Download Batch 80mm Thermal Gate Slips PDF (sabhi demands ek saath)"
                  className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold text-amber-950 bg-amber-50 border border-amber-300 hover:bg-amber-100 rounded whitespace-nowrap"
                >
                  <Printer className="w-3 h-3 text-amber-700" />
                  {matrix.isMultiDemand ? 'Batch 80mm Slips' : 'Batch 80mm'}
                </button>
              )}
              {!matrix.isMultiDemand && onOpenBillingChallan && (
                <button
                  type="button"
                  onClick={() => guardGateExportAction('Rule 55 Challan / Bill', onOpenBillingChallan)}
                  title="Generate Rule 55 Delivery Challan or GST / Billing Invoice PDF"
                  className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold text-blue-900 bg-blue-50 border border-blue-300 hover:bg-blue-100 rounded whitespace-nowrap"
                >
                  <FileText className="w-3 h-3 text-blue-700" />
                  Challan / Bill
                </button>
              )}
              {onOpenBrandStudio && (
                <button
                  type="button"
                  onClick={onOpenBrandStudio}
                  title="App Name, Firm Profile, Digital Stamp & Signature"
                  className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-medium text-indigo-900 bg-indigo-50 border border-indigo-200 hover:bg-indigo-100 rounded whitespace-nowrap"
                >
                  <Stamp className="w-3 h-3 text-indigo-700" />
                  Stamp / Brand
                </button>
              )}
              {!matrix.isMultiDemand && onOpenTruckBalancer && (
                <button
                  type="button"
                  onClick={onOpenTruckBalancer}
                  title="Side-by-Side 2-Truck Load Balancer"
                  className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-medium text-indigo-800 bg-indigo-50 border border-indigo-200 hover:bg-indigo-100 rounded whitespace-nowrap"
                >
                  <ArrowRightLeft className="w-3 h-3" />
                  2-Truck Balance
                </button>
              )}
              {!matrix.isMultiDemand && onOpenDowngradeModal && (
                <button
                  type="button"
                  disabled={isDemandLocked}
                  onClick={onOpenDowngradeModal}
                  title="Resize / Split Truck [Alt+Shift+R]"
                  className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-medium text-indigo-800 bg-indigo-50 border border-indigo-200 hover:bg-indigo-100 rounded whitespace-nowrap disabled:opacity-45"
                >
                  <Scale className="w-3 h-3" />
                  Resize Truck
                </button>
              )}
              <button
                type="button"
                onClick={handleCopySlip}
                title="Copy WhatsApp Dispatch Slip [Alt+Shift+Y]"
                className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded whitespace-nowrap"
              >
                {copiedSlip ? (
                  <Check className="w-3 h-3 text-emerald-600" />
                ) : (
                  <MessageSquareText className="w-3 h-3 text-emerald-700" />
                )}
                {copiedSlip ? 'Copied' : 'WA Slip'}
              </button>
              {whatsAppDispatchUrl && (
                <a
                  href={whatsAppDispatchUrl}
                  target="_blank"
                  rel="noopener noreferrer"
                  className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold text-white bg-emerald-700 hover:bg-emerald-800 rounded whitespace-nowrap"
                >
                  <ExternalLink className="w-3 h-3" />
                  WhatsApp
                </a>
              )}
              <button
                type="button"
                onClick={() => void handleCopyPartyDispatchUpdate()}
                className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-medium text-sky-900 bg-sky-50 border border-sky-300 hover:bg-sky-100 rounded whitespace-nowrap"
              >
                {copiedPartyUpdate ? (
                  <Check className="w-3 h-3 text-emerald-600" />
                ) : (
                  <Send className="w-3 h-3 text-sky-700" />
                )}
                {copiedPartyUpdate ? 'Party Update Copied' : 'Party Update'}
              </button>
              <button
                type="button"
                onClick={() => void handleCopyTransporterMemo()}
                title="1-Click Transporter Dispatch Confirmation Memo (Gaadi, Route, Stops, Bags & Freight)"
                className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold text-amber-950 bg-amber-50 border border-amber-300 hover:bg-amber-100 rounded whitespace-nowrap"
              >
                {copiedTransporterMemo ? (
                  <Check className="w-3 h-3 text-emerald-600" />
                ) : (
                  <Copy className="w-3 h-3 text-amber-700" />
                )}
                {copiedTransporterMemo ? 'Memo Copied' : 'Transporter Memo'}
              </button>
              {!matrix.isMultiDemand && (
                <a
                  href={(() => {
                    const parties = Array.from(
                      new Set(matrix.rows.map((r) => r.partyName).filter(Boolean))
                    );
                    const drs = Array.from(
                      new Set(matrix.rows.map((r) => r.drCode).filter(Boolean))
                    );
                    const itemList = matrix.products
                      .map((p) => {
                        const qty = matrix.rows.reduce(
                          (sum, r) => sum + (Number(r.quantities[p.key]) || 0),
                          0
                        );
                        return { productDescription: p.productDescription || p.materialCode, qty };
                      })
                      .filter((x) => x.qty > 0);
                    return buildWhatsAppShareUrl(
                      '',
                      buildPartyDispatchWhatsAppText({
                        companyName: branding?.companyLegalName || branding?.appName,
                        partyName:
                          parties.length > 1
                            ? `${parties[0]} + ${parties.length - 1} more`
                            : parties[0] || 'Dealer',
                        drCode: drs.slice(0, 3).join(', '),
                        vehicleNo: matrix.vehicleNo,
                        driverName: logisticsMeta?.driverName,
                        driverMobile: logisticsMeta?.driverMobile,
                        route: matrix.route,
                        totalBags: weightSummary.totalBags,
                        totalMt: weightSummary.totalMt,
                        dateTime: matrix.dateTime,
                        sapObdNo: demandArchiveMeta.obdNo,
                        items: itemList,
                      })
                    );
                  })()}
                  target="_blank"
                  rel="noopener noreferrer"
                  className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold text-white bg-sky-700 hover:bg-sky-800 rounded whitespace-nowrap"
                  title="Send formatted Party Dispatch Update directly on WhatsApp"
                >
                  <ExternalLink className="w-3 h-3" />
                  WA Party
                </a>
              )}
              {activeCustomTemplates.length > 0 && (
                <div className="inline-flex items-center border border-cyan-300 rounded overflow-hidden bg-cyan-50">
                  <select
                    value={selectedCustomTemplate?.id || ''}
                    onChange={(e) => setSelectedCustomTplId(e.target.value)}
                    className="px-1.5 py-1 text-[11px] font-medium text-cyan-950 bg-transparent focus:outline-none max-w-[140px]"
                    title="Select Custom Self-Builder Message Template"
                  >
                    {activeCustomTemplates.map((tpl) => (
                      <option key={tpl.id} value={tpl.id}>
                        {tpl.name}
                      </option>
                    ))}
                  </select>
                  <button
                    type="button"
                    onClick={async () => {
                      if (!customTemplatePreviewText) return;
                      const ok = await copyTextToClipboard(
                        customTemplatePreviewText,
                        selectedCustomTemplate?.name || 'Custom Template'
                      );
                      if (ok) {
                        setCopiedCustomTpl(true);
                        setTimeout(() => setCopiedCustomTpl(false), 1600);
                      }
                    }}
                    className="px-2 py-1 text-[11px] font-semibold text-cyan-900 border-l border-cyan-300 hover:bg-cyan-100 whitespace-nowrap"
                  >
                    {copiedCustomTpl ? 'Copied!' : 'Copy'}
                  </button>
                </div>
              )}
              {onOpenSelfBuilder && (
                <button
                  type="button"
                  onClick={onOpenSelfBuilder}
                  title="Open Self-Builder Studio (Fields, Rules, Templates, Reports)"
                  className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-medium text-cyan-900 bg-cyan-50 border border-cyan-200 hover:bg-cyan-100 rounded whitespace-nowrap"
                >
                  <Wrench className="w-3 h-3 text-cyan-700" />
                  <span>Builder</span>
                </button>
              )}
            </div>
        {!matrix.isMultiDemand && !toolsCollapsed && (
          <div className="pt-1 border-t border-slate-100">
            <TruckStageTrack
              compact
              stage={logisticsMeta?.dockStage || 'PLANNED'}
              onSelectStage={(nextStage) => {
                if (
                  nextStage === 'OUT' &&
                  kantaNetMt > 0 &&
                  Math.abs(kantaVarianceKg) > 250 &&
                  !(logisticsMeta?.kantaOverrideReason || '').trim()
                ) {
                  playSoundFx('alert_warn');
                  setKantaGuardWarning(
                    `Kanta Gate Lock: Net Weight variance ${
                      kantaVarianceKg > 0 ? `+${kantaVarianceKg}` : kantaVarianceKg
                    } kg (> ±250 kg). Override Reason likhkar hi Gaadi OUT karein!`
                  );
                  setShowGatePassBar(true);
                  return;
                }
                setKantaGuardWarning('');
                if (nextStage === 'KANTA') {
                  setShowGatePassBar(true);
                }
                playSoundFx(nextStage === 'OUT' ? 'obd_done' : 'scanner_beep');
                onUpdateLogisticsMeta(matrix.demandId, {
                  dockStage: nextStage,
                  stageUpdatedAt: new Date().toISOString(),
                });
              }}
            />
          </div>
        )}
          </>
        )}

        {/* Short FG Variant Rationing & Borrow Actions (Always directly visible when shortage exists) */}
        {!matrix.isMultiDemand && shortVariantsOnly.length > 0 && (
          <div className="gd-radar-pulse pt-1.5 border-t border-amber-200 flex flex-wrap items-center justify-between gap-2 text-[11px] bg-amber-50/80 -mx-3 px-3 py-1.5">
            <div className="flex flex-wrap items-center gap-2 text-amber-950 font-medium">
              <AlertTriangle className="w-3.5 h-3.5 text-amber-700 shrink-0" />
              <span>
                <strong>{shortVariantsOnly.length} SKU Short in FG:</strong>{' '}
                {shortVariantsOnly
                  .slice(0, 3)
                  .map((v) => `${v.productDescription} (−${v.shortageQty})`)
                  .join(', ')}
                {shortVariantsOnly.length > 3 ? ` +${shortVariantsOnly.length - 3} more` : ''}
              </span>
            </div>
            <div className="flex flex-wrap items-center gap-1.5">
              {onFitAvailableFgFifo && (
                <button
                  type="button"
                  disabled={isDemandLocked}
                  onClick={() => onFitAvailableFgFifo(shortVariantsOnly)}
                  title="Allocate available FG stock strictly in Row 1 → Last loading order (trim overflow rows cleanly)"
                  className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold text-emerald-950 bg-emerald-100 hover:bg-emerald-200 border border-emerald-400 rounded whitespace-nowrap disabled:opacity-45"
                >
                  <CheckCircle2 className="w-3 h-3 text-emerald-700" />
                  Fit Available FG (FIFO)
                </button>
              )}
              {onApplyFairRationing && (
                <button
                  type="button"
                  disabled={isDemandLocked}
                  onClick={() => onApplyFairRationing(shortVariantsOnly)}
                  className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold text-amber-950 bg-amber-200 hover:bg-amber-300 border border-amber-400 rounded whitespace-nowrap disabled:opacity-45"
                >
                  <Scale className="w-3 h-3" />
                  Fair Ration ({shortVariantsOnly.length} Short)
                </button>
              )}
              {onOpenBorrowStockModal && (
                <button
                  type="button"
                  disabled={isDemandLocked}
                  onClick={onOpenBorrowStockModal}
                  title="Borrow / Swap Stock from another planned truck [Alt+Shift+O]"
                  className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold text-blue-900 bg-blue-50 hover:bg-blue-100 border border-blue-300 rounded whitespace-nowrap disabled:opacity-45"
                >
                  <ArrowRightLeft className="w-3 h-3" />
                  Borrow / Swap Stock
                </button>
              )}
            </div>
          </div>
        )}

        {/* Full Header Details Editor (Vehicle No, Route, Date/Time, Plan Channel, POS Code) */}
        {!matrix.isMultiDemand && showHeaderEditBar && onUpdateDemandHeader && (
          <form
            onSubmit={(e) => {
              e.preventDefault();
              const parsedIso = hdrDateTimeDraft
                ? new Date(hdrDateTimeDraft).toISOString()
                : matrix.dateTime;
              onUpdateDemandHeader({
                vehicleNo: hdrVehicleDraft.trim().toUpperCase() || matrix.vehicleNo,
                route: hdrRouteDraft.trim().toUpperCase(),
                dateTime: parsedIso,
                planChannel: hdrChannelDraft,
                posCode: hdrChannelDraft === 'POS' ? hdrPosDraft.trim().toUpperCase() : '',
                applyRouteToRows: hdrApplyRouteRows,
              });
              toggleHeaderEditBar();
            }}
            className="pt-2.5 border-t border-blue-200 bg-blue-50/70 -mx-3 px-3 py-3 space-y-2.5 text-xs"
          >
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="font-semibold text-blue-950 flex items-center gap-1.5">
                <Pencil className="w-3.5 h-3.5 text-blue-700" />
                <span>
                  Edit Demand Header Details —{' '}
                  <span className="font-mono-num">{matrix.demandId}</span> ({matrix.colorCode})
                </span>
              </div>
              <label className="inline-flex items-center gap-1.5 text-slate-700 cursor-pointer">
                <input
                  type="checkbox"
                  checked={hdrApplyRouteRows}
                  onChange={(e) => setHdrApplyRouteRows(e.target.checked)}
                  className="rounded border-slate-300 text-blue-700 focus:ring-blue-600"
                />
                <span>Also update Route across all {matrix.rows.length} rows</span>
              </label>
            </div>
            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-2.5">
              <div>
                <label className="block text-[11px] font-medium text-slate-700 mb-1">
                  Vehicle No
                </label>
                <input
                  type="text"
                  list="dv-known-vehicles"
                  value={hdrVehicleDraft}
                  onChange={(e) => setHdrVehicleDraft(e.target.value.toUpperCase())}
                  placeholder="HR38AB1234"
                  className="w-full px-2.5 py-1.5 text-xs font-mono-num uppercase bg-white border border-blue-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
                />
              </div>
              <div>
                <div className="flex items-center justify-between mb-1">
                  <label className="block text-[11px] font-medium text-slate-700">
                    Route
                  </label>
                  {hdrRouteDraft.trim() && (
                    <button
                      type="button"
                      onClick={() => setHdrRouteDraft('')}
                      className="text-[10px] font-semibold text-red-700 hover:underline"
                    >
                      Clear → ALL
                    </button>
                  )}
                </div>
                <input
                  type="text"
                  value={hdrRouteDraft}
                  onChange={(e) => setHdrRouteDraft(e.target.value.toUpperCase())}
                  placeholder="R01 / MIX / ALL"
                  className="w-full px-2.5 py-1.5 text-xs font-mono-num uppercase bg-white border border-blue-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
                />
              </div>
              <div>
                <label className="block text-[11px] font-medium text-slate-700 mb-1">
                  Demand Date &amp; Time
                </label>
                <input
                  type="datetime-local"
                  value={hdrDateTimeDraft}
                  onChange={(e) => setHdrDateTimeDraft(e.target.value)}
                  className="w-full px-2.5 py-1.5 text-xs font-mono-num bg-white border border-blue-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
                />
              </div>
              <div>
                <label className="block text-[11px] font-medium text-slate-700 mb-1">
                  Plan Channel
                </label>
                <select
                  value={hdrChannelDraft}
                  onChange={(e) => setHdrChannelDraft(e.target.value as DispatchChannel)}
                  className="w-full px-2.5 py-1.5 text-xs bg-white border border-blue-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600"
                >
                  <option value="STANDARD">STANDARD</option>
                  <option value="OPEN_MARKET">OPEN MARKET</option>
                  <option value="POS">POS COUNTER</option>
                </select>
              </div>
              <div>
                <label className="block text-[11px] font-medium text-slate-700 mb-1">
                  POS / Counter Code
                </label>
                <input
                  type="text"
                  disabled={hdrChannelDraft !== 'POS'}
                  value={hdrPosDraft}
                  onChange={(e) => setHdrPosDraft(e.target.value.toUpperCase())}
                  placeholder={hdrChannelDraft === 'POS' ? 'e.g. POS-01' : 'Only for POS'}
                  className="w-full px-2.5 py-1.5 text-xs font-mono-num uppercase bg-white border border-blue-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-600 disabled:bg-slate-100 disabled:text-slate-400"
                />
              </div>
            </div>
            <div className="flex flex-wrap items-center justify-between gap-2 pt-0.5">
              <div className="flex items-center gap-2">
                <button
                  type="submit"
                  disabled={isDemandLocked}
                  className="px-3.5 py-1.5 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md disabled:opacity-50"
                >
                  Apply Header Changes
                </button>
                <button
                  type="button"
                  onClick={toggleHeaderEditBar}
                  className="px-3 py-1.5 text-xs font-medium text-slate-600 hover:text-slate-900 bg-white border border-slate-300 rounded-md"
                >
                  Cancel
                </button>
              </div>
              {onDeleteDemand && (
                <button
                  type="button"
                  onClick={() => {
                    toggleHeaderEditBar();
                    onDeleteDemand();
                  }}
                  className="inline-flex items-center gap-1 px-3 py-1.5 text-xs font-semibold text-red-700 bg-red-50 hover:bg-red-100 border border-red-300 rounded-md"
                >
                  <Trash2 className="w-3.5 h-3.5" />
                  Delete This Demand
                </button>
              )}
            </div>
          </form>
        )}

        {/* Save Weekly Milk-Run Template inline prompt */}
        {!matrix.isMultiDemand && showTemplateBar && onSaveMilkRunTemplate && (
          <form
            onSubmit={(e) => {
              e.preventDefault();
              if (!templateNameDraft.trim()) return;
              onSaveMilkRunTemplate(templateNameDraft.trim());
              setShowTemplateBar(false);
            }}
            className="pt-2 border-t border-slate-100 flex flex-wrap items-center gap-2 text-xs bg-teal-50/50 -mx-3 px-3 py-2"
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
          <div className="p-2 rounded-md bg-amber-50 border border-amber-300 flex flex-wrap items-center justify-between gap-2 text-xs text-amber-950">
            <div className="flex items-center gap-2 font-medium">
              <Lock className="w-3.5 h-3.5 text-amber-700 shrink-0" />
              <span>
                <strong>Demand Edit-Locked:</strong>{' '}
                {demandArchiveMeta.isPunched
                  ? `SAP OBD punched${demandArchiveMeta.obdNo ? ` (${demandArchiveMeta.obdNo})` : ''}`
                  : logisticsMeta?.dockStage === 'OUT'
                  ? 'Truck Dispatched Gate OUT'
                  : 'Manually locked by operator'}{' '}
                — quantities, rows &amp; vehicle edits blocked.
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
              Unlock
            </button>
          </div>
        )}

        {!matrix.isMultiDemand && (kantaGuardWarning || (kantaNetMt > 0 && Math.abs(kantaVarianceKg) > 250)) && (
          <div className="p-2 rounded-md bg-red-50 border border-red-300 flex flex-wrap items-center justify-between gap-2 text-xs">
            <div className="text-red-900 font-medium">
              <strong>Kanta Guard Alert:</strong>{' '}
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
              placeholder="Override reason for Kanta variance"
              className="px-2.5 py-1 border border-red-300 rounded bg-white text-xs min-w-[220px] flex-1 max-w-sm"
            />
          </div>
        )}

        {!matrix.isMultiDemand && matrixUnderLoadTopups.length > 0 && (
          <div className="pt-1.5 border-t border-slate-100 flex flex-wrap items-center gap-1.5 text-[11px] bg-emerald-50/70 -mx-3 px-3 py-1.5">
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
                        : entry.freightMode === 'PER_BAG'
                        ? Math.round(entry.freightRate * 20 * weightSummary.totalMt)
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
                <div className="flex items-center justify-between gap-1 mb-1">
                  <label className="block text-[11px] font-medium text-slate-600">
                    Estimated Freight (Rs)
                  </label>
                  <button
                    type="button"
                    onClick={() =>
                      onUpdateLogisticsMeta(matrix.demandId, {
                        freightAmount: Math.round(30 * 20 * weightSummary.totalMt),
                      })
                    }
                    title={`Set @ ₹30/50kg bag (25kg = ₹15) across ${weightSummary.totalMt.toFixed(2)} MT`}
                    className="text-[10px] font-mono-num font-semibold text-indigo-700 hover:underline"
                  >
                    @₹30/50kg (25kg ₹15)
                  </button>
                </div>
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
            {activeCustomFields.length > 0 && (
              <div className="pt-2.5 mt-2 border-t border-slate-100 space-y-2">
                <div className="text-[11px] font-semibold text-cyan-900 flex items-center gap-1.5">
                  <Wrench className="w-3 h-3 text-cyan-700" />
                  <span>Custom Demand Fields (Self-Builder)</span>
                </div>
                <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-2.5">
                  {activeCustomFields.map((cf) => {
                    const currentVal =
                      logisticsMeta?.customValues?.[cf.id] ?? cf.defaultValue ?? '';
                    const setVal = (val: string) =>
                      onUpdateLogisticsMeta(matrix.demandId, {
                        customValues: {
                          ...(logisticsMeta?.customValues || {}),
                          [cf.id]: val,
                        },
                      });
                    return (
                      <div key={cf.id}>
                        <label className="block text-[11px] font-medium text-slate-600 mb-1">
                          {cf.label}
                        </label>
                        {cf.type === 'select' ? (
                          <select
                            value={currentVal}
                            onChange={(e) => setVal(e.target.value)}
                            className="w-full px-2.5 py-1.5 text-xs border border-slate-300 rounded-md bg-white"
                          >
                            <option value="">-- Select --</option>
                            {(cf.options || []).map((opt) => (
                              <option key={opt} value={opt}>
                                {opt}
                              </option>
                            ))}
                          </select>
                        ) : cf.type === 'checkbox' ? (
                          <label className="inline-flex items-center gap-2 px-2.5 py-1.5 text-xs border border-slate-300 rounded-md bg-white w-full cursor-pointer">
                            <input
                              type="checkbox"
                              checked={currentVal === 'YES' || currentVal === 'true'}
                              onChange={(e) => setVal(e.target.checked ? 'YES' : '')}
                            />
                            <span>{currentVal === 'YES' || currentVal === 'true' ? 'Yes' : 'No'}</span>
                          </label>
                        ) : (
                          <input
                            type={cf.type === 'number' ? 'number' : cf.type === 'date' ? 'date' : 'text'}
                            value={currentVal}
                            onChange={(e) => setVal(e.target.value)}
                            placeholder={cf.placeholder || cf.label}
                            className="w-full px-2.5 py-1.5 text-xs border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-cyan-700"
                          />
                        )}
                      </div>
                    );
                  })}
                </div>
              </div>
            )}
          </div>
        )}

        {/* Inline Split Selected Rows to New Truck Bar */}
        {!matrix.isMultiDemand && selectedRows.size > 0 && (
          <div className="pt-2.5 border-t border-slate-100 flex flex-wrap items-center justify-between gap-3 bg-indigo-50/60 -mx-3 px-3 py-2.5">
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
                list="dv-known-vehicles"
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
          <div className="pt-3 border-t border-slate-100 space-y-2.5 bg-blue-50/40 -mx-3 px-3 py-3">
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
        {/* Mid-Day VA05 Re-Sync Impact & Manual-to-SO Link Strip */}
        {!matrix.isMultiDemand && va05Impacts.length > 0 && (() => {
          const linkableCount = va05Impacts.filter((i) => i.kind === 'MANUAL_CAN_LINK').length;
          const reducedItems = va05Impacts.filter((i) => i.kind === 'VA05_QTY_REDUCED');
          const criticalCount = va05Impacts.filter(
            (i) => i.kind === 'VA05_SO_DELETED' || i.kind === 'VA05_CREDIT_BLOCK'
          ).length;
          return (
            <div
              className={`pt-1.5 border-t -mx-3 px-3 py-2 text-[11px] space-y-1.5 ${
                criticalCount > 0
                  ? 'border-rose-300 bg-rose-50/85'
                  : 'border-indigo-300 bg-indigo-50/80'
              }`}
            >
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div className="flex flex-wrap items-center gap-2 font-medium text-slate-900">
                  <AlertTriangle
                    className={`w-3.5 h-3.5 shrink-0 ${
                      criticalCount > 0 ? 'text-rose-700' : 'text-indigo-700'
                    }`}
                  />
                  <span>
                    <strong>SAP VA05 Sync Alert ({va05Impacts.length}):</strong>{' '}
                    {linkableCount > 0 && (
                      <span className="text-indigo-900 font-semibold">
                        {linkableCount} Manual line(s) ke real SO aa gaye ·{' '}
                      </span>
                    )}
                    {criticalCount > 0 && (
                      <span className="text-rose-800 font-bold">
                        {criticalCount} Deleted / Blocked SO ·{' '}
                      </span>
                    )}
                    {reducedItems.length > 0 && (
                      <span className="text-amber-900 font-semibold">
                        {reducedItems.length} Open Qty reduced ·{' '}
                      </span>
                    )}
                    <span className="text-slate-700">{va05Impacts[0].title}</span>
                  </span>
                </div>
                <div className="flex flex-wrap items-center gap-1.5">
                  {linkableCount > 0 && onAutoLinkManualSos && (
                    <button
                      type="button"
                      disabled={isDemandLocked}
                      onClick={onAutoLinkManualSos}
                      className="inline-flex items-center gap-1 px-2.5 py-0.5 text-[10px] font-semibold bg-indigo-700 text-white rounded hover:bg-indigo-800 disabled:opacity-45"
                    >
                      <Link2 className="w-3 h-3" />
                      Auto-Link Real SOs ({linkableCount})
                    </button>
                  )}
                  {reducedItems.length > 0 && onSyncReducedVa05Impacts && (
                    <button
                      type="button"
                      disabled={isDemandLocked}
                      onClick={() => onSyncReducedVa05Impacts(reducedItems)}
                      className="inline-flex items-center gap-1 px-2.5 py-0.5 text-[10px] font-semibold bg-amber-600 text-white rounded hover:bg-amber-700 disabled:opacity-45"
                    >
                      Sync Reduced Qty ({reducedItems.length})
                    </button>
                  )}
                  {onOpenPasteVa05 && (
                    <button
                      type="button"
                      onClick={onOpenPasteVa05}
                      className="px-2 py-0.5 text-[10px] font-semibold bg-white border border-blue-300 text-blue-900 rounded hover:bg-blue-50"
                    >
                      Paste VA05 Rows
                    </button>
                  )}
                  <button
                    type="button"
                    onClick={() => setVa05Expanded((v) => !v)}
                    className="px-2 py-0.5 text-[10px] font-semibold bg-white border border-slate-300 text-slate-800 rounded hover:bg-slate-100"
                  >
                    {va05Expanded ? 'Hide' : `Details (${va05Impacts.length})`}
                  </button>
                </div>
              </div>
              {va05Expanded && (
                <div className="space-y-1 max-h-40 overflow-y-auto pr-1">
                  {va05Impacts.map((imp) => (
                    <div
                      key={imp.id}
                      className={`px-2 py-1 rounded border flex flex-wrap items-center justify-between gap-2 ${
                        imp.severity === 'danger'
                          ? 'bg-white border-rose-300 text-rose-950'
                          : imp.severity === 'info'
                          ? 'bg-white border-indigo-300 text-indigo-950'
                          : 'bg-white border-amber-300 text-amber-950'
                      }`}
                    >
                      <span>
                        <strong>{imp.title}:</strong> {imp.detail}
                      </span>
                      <span className="font-mono-num text-[10px] opacity-80">
                        {imp.drCode || imp.partyName}
                      </span>
                    </div>
                  ))}
                </div>
              )}
            </div>
          );
        })()}

        {/* 100% Pre-Gate Accuracy Lock Blocker Strip */}
        {gateBlockNotice && accuracyGate && !accuracyGate.passed && (
          <div className="pt-1.5 border-t border-rose-300 bg-rose-100/90 -mx-3 px-3 py-2 text-[11px] space-y-1.5">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="font-semibold text-rose-950 flex items-center gap-1.5">
                <ShieldAlert className="w-4 h-4 text-rose-700 shrink-0" />
                <span>
                  100% Accuracy Gate Lock Ne &ldquo;{gateBlockNotice.actionLabel}&rdquo; Roka Hai:
                </span>
              </div>
              <div className="flex flex-wrap items-center gap-1.5">
                <button
                  type="button"
                  onClick={() => {
                    const fn = gateBlockNotice.actionFn;
                    setGateBlockNotice(null);
                    fn();
                  }}
                  className="px-2.5 py-0.5 text-[10px] font-semibold bg-white border border-rose-400 text-rose-900 rounded hover:bg-rose-50"
                >
                  Supervisor Override ({gateBlockNotice.actionLabel})
                </button>
                <button
                  type="button"
                  onClick={() => setGateBlockNotice(null)}
                  className="px-2 py-0.5 text-[10px] font-medium text-rose-800 hover:underline"
                >
                  Dismiss
                </button>
              </div>
            </div>
            <ul className="list-disc pl-5 text-rose-950 space-y-0.5">
              {accuracyGate.blockerSummaryLines.map((line, i) => (
                <li key={i}>{line}</li>
              ))}
            </ul>
          </div>
        )}

        {/* Sanity Guard Non-Blocking Alert Strip */}
        {sanityReport && sanityReport.issues.length > 0 && (
          <div className="pt-1.5 border-t border-amber-200 bg-amber-50/75 -mx-3 px-3 py-1.5 text-[11px]">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="flex flex-wrap items-center gap-2 text-amber-950 font-medium">
                <ShieldAlert className="w-3.5 h-3.5 text-amber-700 shrink-0" />
                <span>
                  <strong>Sanity Guard:</strong>{' '}
                  {sanityReport.dangerCount > 0 && (
                    <span className="text-red-700 font-bold">
                      {sanityReport.dangerCount} Critical{' '}
                    </span>
                  )}
                  {sanityReport.warningCount > 0 && (
                    <span className="text-amber-800 font-semibold">
                      {sanityReport.warningCount} Check(s)
                    </span>
                  )}
                  {' — '}
                  {sanityReport.issues[0].title}
                  {sanityReport.issues.length > 1 ? ` (+${sanityReport.issues.length - 1} more)` : ''}
                </span>
              </div>
              <button
                type="button"
                onClick={() => setSanityExpanded((v) => !v)}
                className="px-2 py-0.5 text-[10px] font-semibold bg-white border border-amber-300 text-amber-900 rounded hover:bg-amber-100"
              >
                {sanityExpanded ? 'Hide Details' : `Review (${sanityReport.issues.length})`}
              </button>
            </div>
            {sanityExpanded && (
              <div className="mt-1.5 space-y-1 max-h-40 overflow-y-auto pr-1">
                {sanityReport.issues.map((issue) => (
                  <div
                    key={issue.id}
                    className={`px-2 py-1 rounded border flex flex-wrap items-center justify-between gap-2 ${
                      issue.severity === 'danger'
                        ? 'bg-red-50 border-red-200 text-red-900'
                        : 'bg-white border-amber-200 text-amber-950'
                    }`}
                  >
                    <span>
                      <strong>{issue.title}:</strong> {issue.detail}
                    </span>
                    {issue.partyName && (
                      <span className="font-mono-num text-[10px] opacity-80">
                        {issue.partyName}
                      </span>
                    )}
                  </div>
                ))}
              </div>
            )}
          </div>
        )}
        {/* Self-Builder Custom Rules Alert Strip */}
        {customRuleMatches.length > 0 && (
          <div className="pt-1.5 border-t border-cyan-200 bg-cyan-50/75 -mx-3 px-3 py-1.5 text-[11px] space-y-1">
            {customRuleMatches.map(({ rule, actualLabel }) => (
              <div
                key={rule.id}
                className={`flex flex-wrap items-center justify-between gap-2 font-medium ${
                  rule.severity === 'block'
                    ? 'text-red-800'
                    : rule.severity === 'warn'
                    ? 'text-amber-900'
                    : 'text-cyan-900'
                }`}
              >
                <span className="inline-flex items-center gap-1.5">
                  <AlertTriangle className="w-3.5 h-3.5 shrink-0" />
                  <strong>{rule.name}:</strong> {rule.message}
                </span>
                <span className="font-mono-num text-[10px] opacity-85">Value: {actualLabel}</span>
              </div>
            ))}
          </div>
        )}
        {/* Day-Close Lock Banner */}
        {isDayClosedLocked && dayCloseLocked && (
          <div className="pt-1.5 border-t border-rose-200 bg-rose-50 -mx-3 px-3 py-2 flex flex-wrap items-center justify-between gap-2 text-xs text-rose-950">
            <div className="flex items-center gap-2 font-medium">
              <Lock className="w-3.5 h-3.5 text-rose-700 shrink-0" />
              <span>
                <strong>Day Close Locked ({dayCloseLocked.dateIso}):</strong> Evening closing ho chuka hai (Target:{' '}
                {dayCloseLocked.hardCopyTargetBags.toLocaleString()} b · Closed at{' '}
                {new Date(dayCloseLocked.closedAtIso).toLocaleTimeString('en-IN', {
                  hour: '2-digit',
                  minute: '2-digit',
                })}
                ). Edit karne ke liye Supervisor PIN se unlock karein.
              </span>
            </div>
            {onUnlockDayClose && (
              <button
                type="button"
                onClick={() => onUnlockDayClose(dayCloseLocked.dateIso)}
                className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold bg-white border border-rose-300 text-rose-900 rounded hover:bg-rose-100"
              >
                <Unlock className="w-3 h-3" />
                Unlock Day (PIN)
              </button>
            )}
          </div>
        )}

        {/* Hold Placeholder / Postponed Next-Day Carry-Forward Strip */}
        {!matrix.isMultiDemand &&
          (isHoldOrPostponed || onTogglePostponeDemand) &&
          !demandArchiveMeta.isPunched && (
            <div
              className={`pt-1.5 border-t -mx-3 px-3 py-2 flex flex-wrap items-center justify-between gap-2 text-xs ${
                isHoldOrPostponed
                  ? 'border-amber-300 bg-amber-50 text-amber-950'
                  : 'border-slate-200 bg-slate-50/70 text-slate-700'
              }`}
            >
              <div className="flex flex-wrap items-center gap-2">
                <Clock
                  className={`w-3.5 h-3.5 shrink-0 ${
                    isHoldOrPostponed ? 'text-amber-700' : 'text-slate-500'
                  }`}
                />
                {isHoldPlaceholderVehicle(matrix.vehicleNo) ? (
                  <span className="font-semibold">
                    HOLD PLAN ({matrix.vehicleNo}): Truck assign nahi hai — jab real gaadi aaye, yahin se number dal dein.
                  </span>
                ) : logisticsMeta?.carryForwardStatus === 'POSTPONED_HOLD' ? (
                  <span className="font-semibold">
                    CARRY-FORWARD / POSTPONED ({logisticsMeta.postponedFromDate || 'Today'}):{' '}
                    {logisticsMeta.carryForwardReason || 'Next-day dispatch queue'}
                  </span>
                ) : (
                  <span className="text-[11px] font-medium">
                    Gaadi aaj load nahi hogi ya kal bhejni hai? 1-click Postpone / Hold mark karein:
                  </span>
                )}
              </div>

              <div className="flex flex-wrap items-center gap-1.5">
                {isHoldPlaceholderVehicle(matrix.vehicleNo) && onQuickReassignHoldVehicle && (
                  <form
                    onSubmit={(e) => {
                      e.preventDefault();
                      const clean = holdAssignVehDraft.trim().toUpperCase().replace(/\s+/g, '');
                      if (!clean) return;
                      onQuickReassignHoldVehicle(matrix.demandId, clean);
                      setHoldAssignVehDraft('');
                    }}
                    className="inline-flex items-center gap-1"
                  >
                    <input
                      type="text"
                      list="dv-known-vehicles"
                      value={holdAssignVehDraft}
                      onChange={(e) => setHoldAssignVehDraft(e.target.value.toUpperCase())}
                      placeholder="Real Gaadi No (e.g. HR38...)"
                      className="w-40 px-2 py-1 text-[11px] font-mono-num uppercase bg-white border border-amber-400 rounded"
                    />
                    <button
                      type="submit"
                      className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold text-white bg-emerald-700 hover:bg-emerald-800 rounded whitespace-nowrap"
                    >
                      <Truck className="w-3 h-3" />
                      Assign Gaadi
                    </button>
                  </form>
                )}

                {onTogglePostponeDemand && (
                  <>
                    {logisticsMeta?.carryForwardStatus === 'POSTPONED_HOLD' ? (
                      <button
                        type="button"
                        onClick={() => onTogglePostponeDemand(matrix.demandId, 'ACTIVE')}
                        className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold text-emerald-900 bg-emerald-100 hover:bg-emerald-200 border border-emerald-400 rounded whitespace-nowrap"
                      >
                        <CheckCircle2 className="w-3 h-3" />
                        Resume Active Today
                      </button>
                    ) : (
                      <div className="inline-flex items-center gap-1">
                        <input
                          type="text"
                          value={postponeReasonDraft}
                          onChange={(e) => setPostponeReasonDraft(e.target.value)}
                          placeholder="Reason (e.g. Late truck)"
                          className="w-36 px-2 py-1 text-[11px] bg-white border border-slate-300 rounded"
                        />
                        <button
                          type="button"
                          onClick={() =>
                            onTogglePostponeDemand(
                              matrix.demandId,
                              'POSTPONED_HOLD',
                              postponeReasonDraft.trim() || 'Postponed to Next Day'
                            )
                          }
                          className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold text-amber-950 bg-amber-200 hover:bg-amber-300 border border-amber-400 rounded whitespace-nowrap"
                        >
                          <Clock className="w-3 h-3" />
                          Postpone Next Day
                        </button>
                      </div>
                    )}
                  </>
                )}
              </div>
            </div>
          )}
      </div>

      <div
        className={
          splitScreenMode && !matrix.isMultiDemand
            ? 'grid grid-cols-1 xl:grid-cols-[336px_minmax(0,1fr)] gap-3 items-start'
            : ''
        }
      >
        {splitScreenMode && !matrix.isMultiDemand && (
          <aside className="no-print bg-white border border-slate-200 rounded-lg overflow-hidden xl:sticky xl:top-2 flex flex-col max-h-[82vh]">
            <div className="px-3 py-2 bg-slate-900 text-white flex items-center justify-between gap-2">
              <div className="min-w-0">
                <div className="text-xs font-bold flex items-center gap-1.5">
                  <PanelLeftOpen className="w-3.5 h-3.5 text-indigo-300 shrink-0" />
                  <span className="truncate">
                    Pending Parties ({quickUnplannedParties.length})
                  </span>
                </div>
                <div className="text-[10px] text-slate-300 truncate">
                  Click + or Double-click → {matrix.vehicleNo} ({matrix.colorCode})
                </div>
              </div>
              <button
                type="button"
                onClick={() => setSplitScreenMode(false)}
                title="Close Split Screen Drawer"
                aria-label="Close Split Screen Drawer"
                className="p-1 text-slate-300 hover:text-white hover:bg-slate-800 rounded shrink-0"
              >
                <X className="w-3.5 h-3.5" />
              </button>
            </div>

            <div className="p-2 border-b border-slate-200 bg-slate-50 space-y-1.5">
              <div className="relative">
                <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
                <input
                  type="text"
                  value={skippedPartySearch}
                  onChange={(e) => setSkippedPartySearch(e.target.value)}
                  placeholder="Search AG, DR, SO, Party, Route..."
                  className="w-full pl-8 pr-2.5 py-1 text-xs bg-white border border-slate-300 rounded focus:outline-none focus:ring-2 focus:ring-blue-600"
                />
              </div>
              {matrix.route && matrix.route !== 'ALL' && matrix.route !== 'MULTI' && (
                <label className="inline-flex items-center gap-1.5 text-[11px] font-medium text-slate-700 cursor-pointer select-none">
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

            <div className="flex-1 overflow-y-auto divide-y divide-slate-100">
              {quickUnplannedParties.length === 0 ? (
                <div className="p-4 text-center text-xs text-slate-500">
                  Koi unplanned pending order is filter me nahi bacha hai.
                </div>
              ) : (
                quickUnplannedParties.map((p) => (
                  <div
                    key={`split_${p.token}_${p.drCode}_${p.salesOrder}`}
                    onDoubleClick={() => {
                      if (isDemandLocked) return;
                      const ok = onAppendParties(p.salesOrder || p.drCode || p.token);
                      if (ok) playSoundFx('scanner_beep');
                    }}
                    title="Double-click or click + to add straight into right-side Demand"
                    className="px-2.5 py-2 flex items-center justify-between gap-2 hover:bg-blue-50/70 transition-colors select-none cursor-pointer"
                  >
                    <div className="min-w-0 space-y-0.5">
                      <div className="flex items-center gap-1.5 text-[11px] font-mono-num">
                        <span className="font-bold text-slate-900">
                          {p.agNo ? `AG ${p.agNo}` : p.drCode || p.token}
                        </span>
                        {p.route && (
                          <span className="px-1 py-0.2 rounded bg-slate-100 text-slate-600 border border-slate-200 text-[10px]">
                            {p.route}
                          </span>
                        )}
                        <span className="text-slate-500 truncate">{p.salesOrder}</span>
                      </div>
                      <div className="text-xs font-medium text-slate-800 truncate">
                        {p.partyName}
                      </div>
                    </div>
                    <div className="flex items-center gap-2 shrink-0">
                      <div className="text-right font-mono-num">
                        <div className="text-xs font-bold text-slate-900">{p.availQty}b</div>
                        <div className="text-[10px] text-slate-500">{p.availMt.toFixed(2)}T</div>
                      </div>
                      <button
                        type="button"
                        disabled={isDemandLocked}
                        onClick={() => {
                          const ok = onAppendParties(p.salesOrder || p.drCode || p.token);
                          if (ok) playSoundFx('scanner_beep');
                        }}
                        title={`Add ${p.partyName} to ${matrix.vehicleNo}`}
                        className="p-1.5 rounded bg-blue-700 hover:bg-blue-800 text-white disabled:opacity-45 transition-colors"
                      >
                        <Plus className="w-3.5 h-3.5" />
                      </button>
                    </div>
                  </div>
                ))
              )}
            </div>
          </aside>
        )}

        <div className="min-w-0">
          <div
            ref={printAreaRef}
            data-gd-self-print="1"
            className={`print-a4-single-page ${buildDemandHideClassNames(printSettings)}`}
          >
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
              freezePanes={freezePanes}
              baselineMatrix={baselineMatrix}
              onOpenPartyHistory={onOpenPartyHistory}
              bwPrint={printSettings.bwHighContrast}
              partyRouteMaster={partyRouteMaster}
              onQuantityChange={onQuantityChange}
              onBatchQuantityUpdates={onBatchQuantityUpdates}
              onSalesOrderChange={onSalesOrderChange}
              onInlineRowFieldChange={onInlineRowFieldChange}
              onFillRowFieldDown={onFillRowFieldDown}
              onEditRow={onEditRow}
              onMoveRow={(rowIndex, direction) => {
                if (selectedRows.size > 0) setSelectedRows(new Set());
                onMoveRow(rowIndex, direction);
              }}
              onReorderRow={
                onReorderRow
                  ? (fromIdx, toIdx) => {
                      if (selectedRows.size > 0) setSelectedRows(new Set());
                      onReorderRow(fromIdx, toIdx);
                    }
                  : undefined
              }
              onDeleteRow={(rowIndex) => {
                if (selectedRows.size > 0) setSelectedRows(new Set());
                onDeleteRow(rowIndex);
              }}
              onDeleteColumn={onDeleteColumn}
              onEditColumn={onEditColumn}
              selectedRows={selectedRows}
              onToggleRowSelect={handleToggleRowSelect}
              showUniqueQr={showQrOnDemands}
              onOpenQrDownload={onOpenQrDownload}
              onOpenEditHeader={!matrix.isMultiDemand && onUpdateDemandHeader ? toggleHeaderEditBar : undefined}
              onDeleteDemand={!matrix.isMultiDemand ? onDeleteDemand : undefined}
              branding={branding}
              customFields={customFields}
              shortNameAliases={shortNameAliases}
            />
            {printSettings.pageFitMode === 'half_page' && printSettings.showHalfPageCutLine && (
              <div className="gd-half-page-cut-line mt-2 pt-1 border-t border-dashed border-slate-500 text-center text-[10px] font-mono-num tracking-wider text-slate-600 uppercase">
                ✂ --- CUT / FOLD HALF A4 SHEET (50% HEIGHT TARGET) --- ✂
              </div>
            )}
          </div>
        </div>
      </div>

      {/* Excel-Style Live Status Bar for Selected Rows */}
      {selectedStatusSummary && (
        <div className="no-print sticky bottom-2 z-30 bg-slate-900 text-white rounded-lg shadow-lg px-4 py-2 flex flex-wrap items-center justify-between gap-3 text-xs border border-slate-700">
          <div className="flex flex-wrap items-center gap-3 font-mono-num">
            <span className="px-2 py-0.5 rounded bg-indigo-600 font-bold text-[11px]">
              EXCEL STATUS BAR
            </span>
            <span>
              Selected: <strong>{selectedStatusSummary.count} rows</strong>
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
            onClick={() => setSelectedRows(new Set())}
            className="px-2.5 py-1 text-[11px] font-semibold bg-white/10 hover:bg-white/20 rounded"
          >
            Clear Selection
          </button>
        </div>
      )}
    </div>
  );
});
