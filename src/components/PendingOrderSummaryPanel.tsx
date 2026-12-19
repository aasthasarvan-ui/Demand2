import React, { useMemo, useState } from 'react';
import ExcelJS from 'exceljs';
import {
  AlertTriangle,
  Building2,
  CheckCircle2,
  ChevronDown,
  ChevronUp,
  Copy,
  Download,
  Factory,
  Layers,
  Package,
  Route as RouteIcon,
  Search,
} from 'lucide-react';
import {
  ArchiveRecord,
  CleanedOrderRow,
  FgDeductionMode,
  FgStockItem,
  ToastNotice,
  WorkspaceOpsConfig,
} from '../types/demand';
import {
  buildCommittedFgBySku,
  buildOrderPlanKey,
  buildPlannedQtyMap,
  localDateIso,
  normalizeSkuKey,
  parseUnitWeightKg,
} from '../utils/demandEngine';
import { buildEffectiveFgStock, computeOrderAgingDays } from '../utils/opsEngine';
import { copyTextToClipboard } from '../utils/clipboard';

export type PendingSummarySubTab =
  | 'plant'
  | 'route'
  | 'variant'
  | 'production_plan'
  | 'channel_matrix';

interface PendingOrderSummaryPanelProps {
  allRows: CleanedOrderRow[];
  filteredRows: CleanedOrderRow[];
  isFiltered: boolean;
  archive: ArchiveRecord[];
  effectiveFgStock: FgStockItem[];
  opsConfig: WorkspaceOpsConfig;
  fgDeductionMode: FgDeductionMode;
  defaultBagWeightKg: number;
  onSelectRouteFilter?: (route: string) => void;
  onJumpToRoutePlanner?: (route: string) => void;
  onToast?: (tone: ToastNotice['type'], title: string, message?: string) => void;
}

interface PlantSummaryRow {
  plantCode: string;
  distChannels: string[];
  routeCount: number;
  partyCount: number;
  soCount: number;
  variantCount: number;
  sapOpenBags: number;
  pendingMt: number;
  plannedBags: number;
  unplannedBags: number;
  overdue3PlusBags: number;
  estTrucks: number;
}

interface RouteSummaryRow {
  route: string;
  channelKind: string;
  plants: string[];
  partyCount: number;
  soCount: number;
  variantCount: number;
  sapOpenBags: number;
  pendingMt: number;
  plannedBags: number;
  unplannedBags: number;
  maxAgeDays: number | null;
  overdue3PlusBags: number;
  estTrucks: number;
}

interface VariantSummaryRow {
  normKey: string;
  materialCode: string;
  productDescription: string;
  plants: string[];
  routeCount: number;
  partyCount: number;
  sapOpenBags: number;
  plannedBags: number;
  unplannedBags: number;
  pendingMt: number;
  unitWeightKg: number;
  livePhysicalFg: number;
  committedFg: number;
  readyFg: number;
  pipelineQty: number;
  pipelineEta: string;
  shortBags: number;
  netProduceBags: number;
  netProduceMt: number;
  blockedVehiclesCount: number;
  overdue3PlusBags: number;
  status: 'OK' | 'PIPE_COVERS' | 'SHORT';
  priorityRank: 'CRITICAL' | 'HIGH' | 'PIPELINE' | 'COVERED';
}

interface ChannelSummaryRow {
  distChannel: string;
  channelLabel: string;
  plantBreakdown: Record<string, number>;
  partyCount: number;
  soCount: number;
  sapOpenBags: number;
  plannedBags: number;
  unplannedBags: number;
  pendingMt: number;
}

export const PendingOrderSummaryPanel: React.FC<PendingOrderSummaryPanelProps> = ({
  allRows,
  filteredRows,
  isFiltered,
  archive,
  effectiveFgStock,
  opsConfig,
  fgDeductionMode,
  defaultBagWeightKg,
  onSelectRouteFilter,
  onJumpToRoutePlanner,
  onToast,
}) => {
  const [collapsed, setCollapsed] = useState(false);
  const [activeSubTab, setActiveSubTab] = useState<PendingSummarySubTab>('plant');
  const [useFilteredScope, setUseFilteredScope] = useState(false);
  const [plantFilter, setPlantFilter] = useState<string>('ALL');
  const [summarySearch, setSummarySearch] = useState('');
  const [variantStatusFilter, setVariantStatusFilter] = useState<'ALL' | 'SHORT_ONLY' | 'OK_ONLY'>('ALL');
  const [prodOnlyNeed, setProdOnlyNeed] = useState(true);

  const scopeRows = useMemo(() => {
    const base = useFilteredScope && isFiltered ? filteredRows : allRows;
    if (plantFilter === 'ALL') return base;
    return base.filter((r) => (r.plantCode || 'UNSPECIFIED').trim() === plantFilter);
  }, [useFilteredScope, isFiltered, filteredRows, allRows, plantFilter]);

  const availablePlants = useMemo(() => {
    const set = new Set<string>();
    allRows.forEach((r) => {
      const p = (r.plantCode || '').trim();
      if (p) set.add(p);
    });
    return Array.from(set).sort();
  }, [allRows]);

  const computed = useMemo(() => {
    const todayIso = localDateIso();
    const plannedMap = buildPlannedQtyMap(archive);
    const liveFg = buildEffectiveFgStock(effectiveFgStock, []);
    const committedBySku = buildCommittedFgBySku(archive, fgDeductionMode, undefined, {
      fgStock: liveFg,
      fgBaselineAt: opsConfig.fgBaselineAt,
    });

    const fgBySku = new Map<string, { qty: number; desc: string }>();
    for (const item of liveFg) {
      const nk = normalizeSkuKey(item.materialCode);
      if (!nk) continue;
      const cur = fgBySku.get(nk);
      if (!cur) {
        fgBySku.set(nk, {
          qty: Number(item.stockQty) || 0,
          desc: item.productDescription || item.materialCode,
        });
      } else {
        cur.qty += Number(item.stockQty) || 0;
      }
    }

    const pipeBySku = new Map<string, { qty: number; eta: string }>();
    for (const pipe of opsConfig.millPipeline || []) {
      if (pipe.status === 'CANCELLED' || pipe.status === 'READY') continue;
      const rem = Math.max(0, (Number(pipe.expectedQty) || 0) - (Number(pipe.receivedQty) || 0));
      if (rem <= 0) continue;
      const nk = normalizeSkuKey(pipe.materialCode);
      if (!nk) continue;
      const prev = pipeBySku.get(nk);
      if (!prev) {
        pipeBySku.set(nk, { qty: rem, eta: pipe.etaTime || '' });
      } else {
        prev.qty += rem;
        if (pipe.etaTime && (!prev.eta || pipe.etaTime < prev.eta)) prev.eta = pipe.etaTime;
      }
    }

    const blockedVehBySku = new Map<string, Set<string>>();
    for (const rec of archive) {
      if ((rec.sapObdNo || '').trim()) continue;
      const nk = normalizeSkuKey(rec.materialCode);
      if (!nk) continue;
      if (!blockedVehBySku.has(nk)) blockedVehBySku.set(nk, new Set());
      blockedVehBySku.get(nk)!.add((rec.vehicleNo || rec.demandId).trim().toUpperCase());
    }

    // Track consumed planned quantities carefully across split rows with identical key
    const consumedPlanByKey = new Map<string, number>();

    const plantBuckets = new Map<
      string,
      {
        distChannels: Set<string>;
        routes: Set<string>;
        parties: Set<string>;
        sos: Set<string>;
        variants: Set<string>;
        sapOpenBags: number;
        pendingMt: number;
        plannedBags: number;
        unplannedBags: number;
        overdue3PlusBags: number;
      }
    >();

    const routeBuckets = new Map<
      string,
      {
        channels: Set<string>;
        plants: Set<string>;
        parties: Set<string>;
        sos: Set<string>;
        variants: Set<string>;
        sapOpenBags: number;
        pendingMt: number;
        plannedBags: number;
        unplannedBags: number;
        maxAgeDays: number | null;
        overdue3PlusBags: number;
      }
    >();

    const variantBuckets = new Map<
      string,
      {
        materialCode: string;
        productDescription: string;
        plants: Set<string>;
        routes: Set<string>;
        parties: Set<string>;
        sapOpenBags: number;
        plannedBags: number;
        unplannedBags: number;
        pendingMt: number;
        unitWeightKg: number;
        overdue3PlusBags: number;
      }
    >();

    const channelBuckets = new Map<
      string,
      {
        distChannel: string;
        plantBreakdown: Record<string, number>;
        parties: Set<string>;
        sos: Set<string>;
        sapOpenBags: number;
        plannedBags: number;
        unplannedBags: number;
        pendingMt: number;
      }
    >();

    const agingTotals = { fresh01: 0, mid2: 0, warn36: 0, crit7Plus: 0, unknownDate: 0 };

    for (const row of scopeRows) {
      const openQty = Math.max(0, Number(row.openQuantity) || 0);
      if (openQty <= 0) continue;

      const planKey = buildOrderPlanKey(
        row.drCode,
        row.salesOrder,
        row.productCode,
        row.agency,
        row.posCode || '',
        row.partyName
      );
      const totalAvailPlanned = planKey ? plannedMap.get(planKey) || 0 : 0;
      const alreadyConsumed = planKey ? consumedPlanByKey.get(planKey) || 0 : 0;
      const remPlanForKey = Math.max(0, totalAvailPlanned - alreadyConsumed);
      const linePlanned = Math.min(openQty, remPlanForKey);
      if (planKey && linePlanned > 0) {
        consumedPlanByKey.set(planKey, alreadyConsumed + linePlanned);
      }
      const lineUnplanned = Math.max(0, openQty - linePlanned);

      const { kg: unitKg } = parseUnitWeightKg(
        (row.productDescription || '').trim() || row.productCode,
        defaultBagWeightKg || 50
      );
      const lineMt = (openQty * unitKg) / 1000;

      const plant = (row.plantCode || 'UNSPECIFIED').trim() || 'UNSPECIFIED';
      const route = (row.route || 'NO ROUTE').trim() || 'NO ROUTE';
      const distCh = (row.distributionChannel || (row.channel === 'OPEN_MARKET' ? '03' : row.channel === 'POS' ? 'POS' : 'STD')).trim();
      const partyId = (row.drCode || row.partyName || row.salesOrder).trim().toUpperCase();
      const so = (row.salesOrder || '').trim().toUpperCase();
      const matCode = (row.productCode || '').trim().toUpperCase();
      const normSku = normalizeSkuKey(matCode || row.productDescription || '');

      const ageDays = computeOrderAgingDays(row.orderDate, todayIso);
      const isOverdue3Plus = ageDays !== null && ageDays >= 3;
      if (ageDays === null) agingTotals.unknownDate += openQty;
      else if (ageDays <= 1) agingTotals.fresh01 += openQty;
      else if (ageDays === 2) agingTotals.mid2 += openQty;
      else if (ageDays <= 6) agingTotals.warn36 += openQty;
      else agingTotals.crit7Plus += openQty;

      // Plant bucket
      let pb = plantBuckets.get(plant);
      if (!pb) {
        pb = {
          distChannels: new Set(),
          routes: new Set(),
          parties: new Set(),
          sos: new Set(),
          variants: new Set(),
          sapOpenBags: 0,
          pendingMt: 0,
          plannedBags: 0,
          unplannedBags: 0,
          overdue3PlusBags: 0,
        };
        plantBuckets.set(plant, pb);
      }
      if (distCh) pb.distChannels.add(distCh);
      if (route) pb.routes.add(route);
      if (partyId) pb.parties.add(partyId);
      if (so) pb.sos.add(so);
      if (normSku) pb.variants.add(normSku);
      pb.sapOpenBags += openQty;
      pb.pendingMt += lineMt;
      pb.plannedBags += linePlanned;
      pb.unplannedBags += lineUnplanned;
      if (isOverdue3Plus) pb.overdue3PlusBags += openQty;

      // Route bucket
      let rb = routeBuckets.get(route);
      if (!rb) {
        rb = {
          channels: new Set(),
          plants: new Set(),
          parties: new Set(),
          sos: new Set(),
          variants: new Set(),
          sapOpenBags: 0,
          pendingMt: 0,
          plannedBags: 0,
          unplannedBags: 0,
          maxAgeDays: null,
          overdue3PlusBags: 0,
        };
        routeBuckets.set(route, rb);
      }
      rb.channels.add(row.channel === 'OPEN_MARKET' || distCh === '03' ? 'OpenMarket' : row.channel === 'POS' || row.posCode ? 'POS' : 'Nestle/Std');
      rb.plants.add(plant);
      if (partyId) rb.parties.add(partyId);
      if (so) rb.sos.add(so);
      if (normSku) rb.variants.add(normSku);
      rb.sapOpenBags += openQty;
      rb.pendingMt += lineMt;
      rb.plannedBags += linePlanned;
      rb.unplannedBags += lineUnplanned;
      if (ageDays !== null && (rb.maxAgeDays === null || ageDays > rb.maxAgeDays)) {
        rb.maxAgeDays = ageDays;
      }
      if (isOverdue3Plus) rb.overdue3PlusBags += openQty;

      // Variant bucket
      const skuKey = normSku || matCode;
      let vb = variantBuckets.get(skuKey);
      if (!vb) {
        vb = {
          materialCode: matCode || skuKey,
          productDescription: row.productDescription || matCode || skuKey,
          plants: new Set(),
          routes: new Set(),
          parties: new Set(),
          sapOpenBags: 0,
          plannedBags: 0,
          unplannedBags: 0,
          pendingMt: 0,
          unitWeightKg: unitKg,
          overdue3PlusBags: 0,
        };
        variantBuckets.set(skuKey, vb);
      }
      vb.plants.add(plant);
      vb.routes.add(route);
      if (partyId) vb.parties.add(partyId);
      vb.sapOpenBags += openQty;
      vb.plannedBags += linePlanned;
      vb.unplannedBags += lineUnplanned;
      vb.pendingMt += lineMt;
      if (isOverdue3Plus) vb.overdue3PlusBags += openQty;

      // Dist Channel bucket
      let cb = channelBuckets.get(distCh);
      if (!cb) {
        cb = {
          distChannel: distCh,
          plantBreakdown: {},
          parties: new Set(),
          sos: new Set(),
          sapOpenBags: 0,
          plannedBags: 0,
          unplannedBags: 0,
          pendingMt: 0,
        };
        channelBuckets.set(distCh, cb);
      }
      cb.plantBreakdown[plant] = (cb.plantBreakdown[plant] || 0) + openQty;
      if (partyId) cb.parties.add(partyId);
      if (so) cb.sos.add(so);
      cb.sapOpenBags += openQty;
      cb.plannedBags += linePlanned;
      cb.unplannedBags += lineUnplanned;
      cb.pendingMt += lineMt;
    }

    const plantRows: PlantSummaryRow[] = Array.from(plantBuckets.entries())
      .map(([plantCode, b]) => ({
        plantCode,
        distChannels: Array.from(b.distChannels).sort(),
        routeCount: b.routes.size,
        partyCount: b.parties.size,
        soCount: b.sos.size,
        variantCount: b.variants.size,
        sapOpenBags: b.sapOpenBags,
        pendingMt: b.pendingMt,
        plannedBags: b.plannedBags,
        unplannedBags: b.unplannedBags,
        overdue3PlusBags: b.overdue3PlusBags,
        estTrucks: Math.max(1, Math.ceil(b.pendingMt / 18)),
      }))
      .sort((a, b) => b.sapOpenBags - a.sapOpenBags);

    const routeRows: RouteSummaryRow[] = Array.from(routeBuckets.entries())
      .map(([route, b]) => ({
        route,
        channelKind: Array.from(b.channels).join(' / '),
        plants: Array.from(b.plants).sort(),
        partyCount: b.parties.size,
        soCount: b.sos.size,
        variantCount: b.variants.size,
        sapOpenBags: b.sapOpenBags,
        pendingMt: b.pendingMt,
        plannedBags: b.plannedBags,
        unplannedBags: b.unplannedBags,
        maxAgeDays: b.maxAgeDays,
        overdue3PlusBags: b.overdue3PlusBags,
        estTrucks: Math.max(1, Math.ceil(b.pendingMt / 18)),
      }))
      .sort((a, b) => b.unplannedBags - a.unplannedBags || b.sapOpenBags - a.sapOpenBags);

    const hasFgMaster = liveFg.length > 0;
    const variantRows: VariantSummaryRow[] = Array.from(variantBuckets.entries())
      .map(([normKey, vb]) => {
        const fgEntry = fgBySku.get(normKey);
        const livePhysicalFg = Math.round(fgEntry?.qty || 0);
        const committedFg = Math.round(committedBySku.get(normKey) || 0);
        const readyFg = livePhysicalFg - committedFg;
        const pipe = pipeBySku.get(normKey);
        const pipelineQty = Math.round(pipe?.qty || 0);
        const pipelineEta = pipe?.eta || '';

        // Balance against remaining unplanned pending orders (plus any already negative readyFg)
        const shortBags = hasFgMaster
          ? Math.max(0, vb.unplannedBags - Math.max(0, readyFg)) + (readyFg < 0 ? Math.abs(readyFg) : 0)
          : vb.unplannedBags;
        const netProduceBags = hasFgMaster ? Math.max(0, shortBags - pipelineQty) : vb.unplannedBags;
        const netProduceMt = (netProduceBags * vb.unitWeightKg) / 1000;
        const blockedVehiclesCount = blockedVehBySku.get(normKey)?.size || 0;

        const status: VariantSummaryRow['status'] =
          shortBags <= 0 ? 'OK' : netProduceBags === 0 && pipelineQty > 0 ? 'PIPE_COVERS' : 'SHORT';

        const priorityRank: VariantSummaryRow['priorityRank'] =
          shortBags <= 0
            ? 'COVERED'
            : netProduceBags === 0 && pipelineQty > 0
            ? 'PIPELINE'
            : blockedVehiclesCount > 0 || vb.overdue3PlusBags > 0
            ? 'CRITICAL'
            : 'HIGH';

        return {
          normKey,
          materialCode: vb.materialCode,
          productDescription: vb.productDescription,
          plants: Array.from(vb.plants).sort(),
          routeCount: vb.routes.size,
          partyCount: vb.parties.size,
          sapOpenBags: vb.sapOpenBags,
          plannedBags: vb.plannedBags,
          unplannedBags: vb.unplannedBags,
          pendingMt: vb.pendingMt,
          unitWeightKg: vb.unitWeightKg,
          livePhysicalFg,
          committedFg,
          readyFg,
          pipelineQty,
          pipelineEta,
          shortBags,
          netProduceBags,
          netProduceMt,
          blockedVehiclesCount,
          overdue3PlusBags: vb.overdue3PlusBags,
          status,
          priorityRank,
        };
      })
      .sort(
        (a, b) =>
          b.netProduceBags - a.netProduceBags ||
          b.shortBags - a.shortBags ||
          b.sapOpenBags - a.sapOpenBags
      );

    const channelRows: ChannelSummaryRow[] = Array.from(channelBuckets.values())
      .map((cb) => ({
        distChannel: cb.distChannel,
        channelLabel:
          cb.distChannel === '03'
            ? 'OpenMarket (03)'
            : cb.distChannel === '10' || cb.distChannel === '16'
            ? `Nestle (${cb.distChannel})`
            : cb.distChannel === 'POS'
            ? 'POS Direct'
            : `Channel ${cb.distChannel}`,
        plantBreakdown: cb.plantBreakdown,
        partyCount: cb.parties.size,
        soCount: cb.sos.size,
        sapOpenBags: cb.sapOpenBags,
        plannedBags: cb.plannedBags,
        unplannedBags: cb.unplannedBags,
        pendingMt: cb.pendingMt,
      }))
      .sort((a, b) => b.sapOpenBags - a.sapOpenBags);

    const totals = {
      sapOpenBags: plantRows.reduce((s, r) => s + r.sapOpenBags, 0),
      pendingMt: plantRows.reduce((s, r) => s + r.pendingMt, 0),
      plannedBags: plantRows.reduce((s, r) => s + r.plannedBags, 0),
      unplannedBags: plantRows.reduce((s, r) => s + r.unplannedBags, 0),
      overdue3PlusBags: plantRows.reduce((s, r) => s + r.overdue3PlusBags, 0),
      shortVariantCount: variantRows.filter((v) => v.shortBags > 0).length,
      totalShortBags: variantRows.reduce((s, v) => s + v.shortBags, 0),
      totalNetProduceBags: variantRows.reduce((s, v) => s + v.netProduceBags, 0),
      totalNetProduceMt: variantRows.reduce((s, v) => s + v.netProduceMt, 0),
      hasFgMaster,
    };

    return {
      plantRows,
      routeRows,
      variantRows,
      channelRows,
      agingTotals,
      totals,
    };
  }, [scopeRows, archive, effectiveFgStock, opsConfig, fgDeductionMode, defaultBagWeightKg]);

  const q = summarySearch.trim().toLowerCase();

  const visiblePlantRows = useMemo(
    () =>
      !q
        ? computed.plantRows
        : computed.plantRows.filter(
            (r) =>
              r.plantCode.toLowerCase().includes(q) ||
              r.distChannels.some((d) => d.toLowerCase().includes(q))
          ),
    [computed.plantRows, q]
  );

  const visibleRouteRows = useMemo(
    () =>
      !q
        ? computed.routeRows
        : computed.routeRows.filter(
            (r) =>
              r.route.toLowerCase().includes(q) ||
              r.channelKind.toLowerCase().includes(q) ||
              r.plants.some((p) => p.toLowerCase().includes(q))
          ),
    [computed.routeRows, q]
  );

  const visibleVariantRows = useMemo(() => {
    let base = computed.variantRows;
    if (variantStatusFilter === 'SHORT_ONLY') {
      base = base.filter((v) => v.shortBags > 0);
    } else if (variantStatusFilter === 'OK_ONLY') {
      base = base.filter((v) => v.shortBags === 0);
    }
    if (!q) return base;
    return base.filter(
      (v) =>
        v.materialCode.toLowerCase().includes(q) ||
        v.productDescription.toLowerCase().includes(q) ||
        v.plants.some((p) => p.toLowerCase().includes(q))
    );
  }, [computed.variantRows, variantStatusFilter, q]);

  const visibleProductionRows = useMemo(() => {
    let base = computed.variantRows;
    if (prodOnlyNeed) {
      base = base.filter((v) => v.netProduceBags > 0 || v.shortBags > 0);
    }
    if (q) {
      base = base.filter(
        (v) =>
          v.materialCode.toLowerCase().includes(q) ||
          v.productDescription.toLowerCase().includes(q) ||
          v.plants.some((p) => p.toLowerCase().includes(q))
      );
    }
    const rankScore = (p: VariantSummaryRow['priorityRank']) =>
      p === 'CRITICAL' ? 4 : p === 'HIGH' ? 3 : p === 'PIPELINE' ? 2 : 1;
    return [...base].sort(
      (a, b) =>
        rankScore(b.priorityRank) - rankScore(a.priorityRank) ||
        b.netProduceBags - a.netProduceBags ||
        b.shortBags - a.shortBags
    );
  }, [computed.variantRows, prodOnlyNeed, q]);

  const handleCopyProductionPlanWhatsapp = async () => {
    const needRows = visibleProductionRows.filter((v) => v.netProduceBags > 0 || v.shortBags > 0);
    const lines = [
      `🏭 *ORDER PRODUCTION PLAN (${localDateIso()})*`,
      `Pending Orders: *${computed.totals.sapOpenBags.toLocaleString()}b* (${computed.totals.pendingMt.toFixed(1)} MT) · Unplanned: *${computed.totals.unplannedBags.toLocaleString()}b*`,
      `Net To Produce: *${computed.totals.totalNetProduceBags.toLocaleString()} bags* (${computed.totals.totalNetProduceMt.toFixed(1)} MT) across *${needRows.length}* variants`,
      ``,
      ...needRows.slice(0, 25).map(
        (r, i) =>
          `${i + 1}. [${r.priorityRank}] *${r.productDescription}* (${r.materialCode}) [P:${r.plants.join(',')}] — Need: *${r.netProduceBags}b* (${r.netProduceMt.toFixed(1)}T) | Order:${r.unplannedBags} ReadyFG:${r.readyFg}${r.pipelineQty > 0 ? ` Pipe:+${r.pipelineQty}` : ''}`
      ),
    ];
    const ok = await copyTextToClipboard(lines.join('\n'), 'Order Production Plan');
    if (ok) {
      onToast?.('success', 'Production Plan Copied', 'WhatsApp ready Order Production Plan copy ho gaya.');
    }
  };

  const handleExportMultiSheetExcel = async () => {
    try {
      const wb = new ExcelJS.Workbook();
      wb.creator = 'GaadiDispatch Pending Summary';
      wb.created = new Date();

      const addSheet = (
        name: string,
        title: string,
        headerArgb: string,
        headers: string[],
        rows: Array<Array<string | number>>
      ) => {
        const ws = wb.addWorksheet(name);
        const lastCol = ws.getColumn(headers.length).letter || 'Z';
        ws.mergeCells(`A1:${lastCol}1`);
        const tCell = ws.getCell('A1');
        tCell.value = title;
        tCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: headerArgb } };
        tCell.font = { name: 'Calibri', size: 12, bold: true, color: { argb: 'FFFFFFFF' } };
        tCell.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
        ws.getRow(1).height = 24;

        const hdrRow = ws.getRow(2);
        headers.forEach((h, idx) => {
          const c = hdrRow.getCell(idx + 1);
          c.value = h;
          c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1F4E78' } };
          c.font = { name: 'Calibri', size: 10.5, bold: true, color: { argb: 'FFFFFFFF' } };
          c.alignment = { vertical: 'middle', horizontal: 'center' };
        });
        hdrRow.height = 22;

        rows.forEach((r, rIdx) => {
          const row = ws.getRow(rIdx + 3);
          r.forEach((v, cIdx) => {
            const cell = row.getCell(cIdx + 1);
            cell.value = v;
            cell.font = { name: 'Calibri', size: 10 };
            cell.border = {
              top: { style: 'thin', color: { argb: 'FFD4D4D4' } },
              bottom: { style: 'thin', color: { argb: 'FFD4D4D4' } },
              left: { style: 'thin', color: { argb: 'FFD4D4D4' } },
              right: { style: 'thin', color: { argb: 'FFD4D4D4' } },
            };
          });
        });

        ws.columns.forEach((col, i) => {
          let maxLen = (headers[i] || '').length + 4;
          rows.slice(0, 120).forEach((r) => {
            maxLen = Math.max(maxLen, String(r[i] ?? '').length + 3);
          });
          col.width = Math.min(44, Math.max(10, maxLen));
        });
        ws.views = [{ state: 'frozen', ySplit: 2 }];
      };

      addSheet(
        '1_Plant_Wise',
        `Plant-Wise Pending Order Summary (${localDateIso()})`,
        'FF217346',
        [
          '#',
          'Plant',
          'Dist Channels',
          'Routes',
          'Parties',
          'Sales Orders',
          'Variants',
          'SAP Open Bags',
          'Pending MT',
          'Planned Bags',
          'Unplanned Bags',
          '3d+ Overdue Bags',
          'Est Trucks (18T)',
        ],
        [
          ...computed.plantRows.map((p, i) => [
            i + 1,
            p.plantCode,
            p.distChannels.join(', '),
            p.routeCount,
            p.partyCount,
            p.soCount,
            p.variantCount,
            p.sapOpenBags,
            Number(p.pendingMt.toFixed(2)),
            p.plannedBags,
            p.unplannedBags,
            p.overdue3PlusBags,
            p.estTrucks,
          ]),
          [
            '',
            'GRAND TOTAL',
            '',
            '',
            '',
            '',
            '',
            computed.totals.sapOpenBags,
            Number(computed.totals.pendingMt.toFixed(2)),
            computed.totals.plannedBags,
            computed.totals.unplannedBags,
            computed.totals.overdue3PlusBags,
            Math.max(1, Math.ceil(computed.totals.pendingMt / 18)),
          ],
        ]
      );

      addSheet(
        '2_Route_Wise',
        `Route-Wise Pending Order Summary (${localDateIso()})`,
        'FF1E3A8A',
        [
          '#',
          'Route',
          'Channel',
          'Plants',
          'Parties',
          'Sales Orders',
          'Variants',
          'SAP Open Bags',
          'Pending MT',
          'Planned Bags',
          'Unplanned Bags',
          'Max Age (d)',
          '3d+ Overdue Bags',
          'Est Trucks',
        ],
        computed.routeRows.map((r, i) => [
          i + 1,
          r.route,
          r.channelKind,
          r.plants.join(', '),
          r.partyCount,
          r.soCount,
          r.variantCount,
          r.sapOpenBags,
          Number(r.pendingMt.toFixed(2)),
          r.plannedBags,
          r.unplannedBags,
          r.maxAgeDays ?? '',
          r.overdue3PlusBags,
          r.estTrucks,
        ])
      );

      addSheet(
        '3_Variant_Wise',
        `Variant-Wise Pending Orders vs FG Stock (${localDateIso()})`,
        'FF581C87',
        [
          '#',
          'Material Code',
          'Product Description',
          'Plants',
          'Parties',
          'SAP Open Bags',
          'Planned Bags',
          'Unplanned Bags',
          'Pending MT',
          'Opening+Prod FG',
          'Committed FG',
          'Ready Avail FG',
          'Mill Pipe',
          'Short Bags',
          'Status',
        ],
        computed.variantRows.map((v, i) => [
          i + 1,
          v.materialCode,
          v.productDescription,
          v.plants.join(', '),
          v.partyCount,
          v.sapOpenBags,
          v.plannedBags,
          v.unplannedBags,
          Number(v.pendingMt.toFixed(2)),
          v.livePhysicalFg,
          v.committedFg,
          v.readyFg,
          v.pipelineQty,
          v.shortBags,
          v.status,
        ])
      );

      addSheet(
        '4_Order_Production_Plan',
        `Mill Order Production Plan from Pending Orders (${localDateIso()})`,
        'FF9A3412',
        [
          '#',
          'Priority',
          'Material Code',
          'Variant Description',
          'Plants',
          'Unplanned Order Bags',
          'Ready Avail FG',
          'Incoming Mill Pipe',
          'Pipeline ETA',
          'Net To Produce (Bags)',
          'Net To Produce (MT)',
          'Blocked Trucks',
          '3d+ Overdue Order Bags',
        ],
        computed.variantRows
          .filter((v) => v.shortBags > 0 || v.netProduceBags > 0)
          .map((v, i) => [
            i + 1,
            v.priorityRank,
            v.materialCode,
            v.productDescription,
            v.plants.join(', '),
            v.unplannedBags,
            v.readyFg,
            v.pipelineQty,
            v.pipelineEta,
            v.netProduceBags,
            Number(v.netProduceMt.toFixed(2)),
            v.blockedVehiclesCount,
            v.overdue3PlusBags,
          ])
      );

      const buf = await wb.xlsx.writeBuffer();
      const blob = new Blob([buf], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `Pending_Orders_Executive_Summary_${localDateIso()}.xlsx`;
      a.click();
      URL.revokeObjectURL(url);
      onToast?.(
        'success',
        'Excel Summary Exported',
        'Plant, Route, Variant aur Order Production Plan ke 4 sheets download ho gaye.'
      );
    } catch (err) {
      onToast?.(
        'error',
        'Export Failed',
        err instanceof Error ? err.message : 'Unable to export summary.'
      );
    }
  };

  if (allRows.length === 0) return null;

  return (
    <section className="no-print bg-white border border-slate-200 rounded-lg overflow-hidden">
      {/* Header Bar */}
      <div className="gd-xl-section-bar px-4 py-2.5 bg-slate-900 text-white flex flex-wrap items-center justify-between gap-2">
        <div className="flex flex-wrap items-center gap-2 min-w-0">
          <Factory className="w-4 h-4 text-emerald-300 shrink-0" />
          <h2 className="text-xs sm:text-sm font-bold tracking-wide uppercase">
            Pending Order Executive Summary — Plant · Route · Variant · Order Production Plan
          </h2>
          <span className="font-mono-num text-[11px] px-2 py-0.5 rounded bg-white/15 text-emerald-100">
            {computed.totals.sapOpenBags.toLocaleString()}b ({computed.totals.pendingMt.toFixed(1)} MT) ·{' '}
            {computed.plantRows.length} Plant(s) · {computed.routeRows.length} Route(s) ·{' '}
            {computed.variantRows.length} SKUs
          </span>
        </div>

        <div className="flex flex-wrap items-center gap-1.5 shrink-0">
          {isFiltered && (
            <button
              type="button"
              onClick={() => setUseFilteredScope((v) => !v)}
              className={`px-2 py-1 text-[11px] font-semibold rounded border transition-colors ${
                useFilteredScope
                  ? 'bg-amber-400 text-slate-950 border-amber-300'
                  : 'bg-white/10 text-white border-white/25 hover:bg-white/20'
              }`}
              title="Toggle between All Pending Orders vs Filtered Rows below"
            >
              Scope: {useFilteredScope ? `Filtered (${filteredRows.length})` : `All (${allRows.length})`}
            </button>
          )}

          <button
            type="button"
            onClick={() => void handleCopyProductionPlanWhatsapp()}
            title="Copy Order Production Plan for WhatsApp / Mill"
            className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold bg-emerald-600 hover:bg-emerald-700 text-white rounded border border-emerald-500 transition-colors"
          >
            <Copy className="w-3 h-3" />
            Copy Prod Plan
          </button>

          <button
            type="button"
            onClick={() => void handleExportMultiSheetExcel()}
            title="Export Plant, Route, Variant & Order Production Plan (.xlsx)"
            className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-bold bg-white text-slate-900 hover:bg-emerald-50 rounded border border-white transition-colors"
          >
            <Download className="w-3 h-3 text-emerald-700" />
            Export Summary (.xlsx)
          </button>

          <button
            type="button"
            onClick={() => setCollapsed((v) => !v)}
            className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold bg-white/15 hover:bg-white/25 text-white rounded border border-white/25"
          >
            {collapsed ? (
              <>
                <ChevronDown className="w-3.5 h-3.5" /> Expand
              </>
            ) : (
              <>
                <ChevronUp className="w-3.5 h-3.5" /> Hide
              </>
            )}
          </button>
        </div>
      </div>

      {!collapsed && (
        <div className="p-3.5 space-y-3">
          {/* Executive KPI Strip */}
          <div className="gd-kpi-strip grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-6 border border-slate-200 rounded-md divide-y sm:divide-y-0 sm:divide-x divide-slate-200 bg-slate-50/70">
            <div className="gd-kpi-card px-3 py-2">
              <div className="text-[10px] font-semibold uppercase text-slate-500">SAP Open Qty</div>
              <div className="gd-kpi-val text-base font-bold font-mono-num text-slate-900">
                {computed.totals.sapOpenBags.toLocaleString()}b
              </div>
              <div className="text-[10px] font-mono-num text-slate-500">
                {computed.totals.pendingMt.toFixed(1)} MT
              </div>
            </div>
            <div className="gd-kpi-card px-3 py-2">
              <div className="text-[10px] font-semibold uppercase text-slate-500">Planned in Archive</div>
              <div className="gd-kpi-val text-base font-bold font-mono-num text-emerald-700">
                {computed.totals.plannedBags.toLocaleString()}b
              </div>
              <div className="text-[10px] font-mono-num text-slate-500">
                {computed.totals.sapOpenBags > 0
                  ? `${Math.round((computed.totals.plannedBags / computed.totals.sapOpenBags) * 100)}% planned`
                  : '0%'}
              </div>
            </div>
            <div className="gd-kpi-card px-3 py-2">
              <div className="text-[10px] font-semibold uppercase text-slate-500">Net Unplanned</div>
              <div className="gd-kpi-val text-base font-bold font-mono-num text-blue-700">
                {computed.totals.unplannedBags.toLocaleString()}b
              </div>
              <div className="text-[10px] font-mono-num text-slate-500">
                ~{Math.max(1, Math.ceil((computed.totals.unplannedBags * (defaultBagWeightKg || 50)) / 1000 / 18))} Trucks
              </div>
            </div>
            <div className="gd-kpi-card px-3 py-2">
              <div className="text-[10px] font-semibold uppercase text-slate-500">Short Variants</div>
              <div
                className={`gd-kpi-val text-base font-bold font-mono-num ${
                  computed.totals.shortVariantCount > 0 ? 'text-red-700' : 'text-emerald-700'
                }`}
              >
                {computed.totals.hasFgMaster ? computed.totals.shortVariantCount : 'No FG'}
              </div>
              <div className="text-[10px] font-mono-num text-slate-500">
                {computed.totals.hasFgMaster
                  ? `${computed.totals.totalShortBags.toLocaleString()}b gross short`
                  : 'Upload MB52 FG'}
              </div>
            </div>
            <div className="gd-kpi-card px-3 py-2 bg-amber-50/70">
              <div className="text-[10px] font-semibold uppercase text-amber-900">Net To Produce</div>
              <div className="gd-kpi-val text-base font-bold font-mono-num text-amber-950">
                {computed.totals.totalNetProduceBags.toLocaleString()}b
              </div>
              <div className="text-[10px] font-mono-num text-amber-800">
                {computed.totals.totalNetProduceMt.toFixed(1)} MT Mill Plan
              </div>
            </div>
            <div className="gd-kpi-card px-3 py-2">
              <div className="text-[10px] font-semibold uppercase text-slate-500">3d+ Overdue Orders</div>
              <div
                className={`gd-kpi-val text-base font-bold font-mono-num ${
                  computed.totals.overdue3PlusBags > 0 ? 'text-rose-700' : 'text-slate-700'
                }`}
              >
                {computed.totals.overdue3PlusBags.toLocaleString()}b
              </div>
              <div className="text-[10px] font-mono-num text-slate-500">
                7d+ crit: {computed.agingTotals.crit7Plus.toLocaleString()}b
              </div>
            </div>
          </div>

          {/* Sub-Tabs + Quick Filter Controls */}
          <div className="flex flex-wrap items-center justify-between gap-2 bg-slate-50 border border-slate-200 rounded-md p-1.5">
            <div className="flex flex-wrap items-center gap-1">
              {[
                {
                  id: 'plant' as PendingSummarySubTab,
                  label: `Plant Wise (${computed.plantRows.length})`,
                  icon: Building2,
                },
                {
                  id: 'route' as PendingSummarySubTab,
                  label: `Route Wise (${computed.routeRows.length})`,
                  icon: RouteIcon,
                },
                {
                  id: 'variant' as PendingSummarySubTab,
                  label: `Variant Wise (${computed.variantRows.length})`,
                  icon: Package,
                },
                {
                  id: 'production_plan' as PendingSummarySubTab,
                  label: `Order Production Plan (${
                    computed.variantRows.filter((v) => v.netProduceBags > 0 || v.shortBags > 0).length
                  })`,
                  icon: Factory,
                },
                {
                  id: 'channel_matrix' as PendingSummarySubTab,
                  label: `Channel × Plant & Ageing`,
                  icon: Layers,
                },
              ].map((t) => {
                const Icon = t.icon;
                const active = activeSubTab === t.id;
                return (
                  <button
                    key={t.id}
                    type="button"
                    onClick={() => setActiveSubTab(t.id)}
                    className={`gd-subtab-btn inline-flex items-center gap-1.5 px-2.5 py-1 text-xs font-semibold rounded border transition-colors ${
                      active
                        ? 'bg-slate-900 text-white border-slate-900'
                        : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-100'
                    }`}
                  >
                    <Icon className="w-3.5 h-3.5 shrink-0" />
                    <span>{t.label}</span>
                  </button>
                );
              })}
            </div>

            <div className="flex flex-wrap items-center gap-1.5">
              {availablePlants.length > 0 && (
                <select
                  aria-label="Filter summary by plant"
                  value={plantFilter}
                  onChange={(e) => setPlantFilter(e.target.value)}
                  className="px-2 py-1 text-xs border border-slate-300 rounded bg-white text-slate-800 font-semibold"
                >
                  <option value="ALL">All Plants ({availablePlants.length})</option>
                  {availablePlants.map((p) => (
                    <option key={p} value={p}>
                      Plant {p}
                    </option>
                  ))}
                </select>
              )}

              <div className="relative">
                <Search className="w-3 h-3 text-slate-400 absolute left-2 top-1/2 -translate-y-1/2 pointer-events-none" />
                <input
                  type="text"
                  value={summarySearch}
                  onChange={(e) => setSummarySearch(e.target.value)}
                  placeholder="Filter plant, route, SKU..."
                  className="pl-6 pr-2.5 py-1 text-xs border border-slate-300 rounded bg-white w-44"
                />
              </div>
            </div>
          </div>

          {/* 1. PLANT-WISE SUMMARY */}
          {activeSubTab === 'plant' && (
            <div className="overflow-x-auto border border-slate-200 rounded-md">
              <table className="w-full border-collapse text-xs">
                <thead>
                  <tr className="bg-[#1F4E78] text-white">
                    <th className="px-2.5 py-2 text-center">#</th>
                    <th className="px-3 py-2 text-left">Plant Code</th>
                    <th className="px-3 py-2 text-left">Dist Channels</th>
                    <th className="px-2.5 py-2 text-right">Routes</th>
                    <th className="px-2.5 py-2 text-right">Parties</th>
                    <th className="px-2.5 py-2 text-right">Sales Orders</th>
                    <th className="px-2.5 py-2 text-right">Variants</th>
                    <th className="px-3 py-2 text-right">SAP Open (Bags)</th>
                    <th className="px-3 py-2 text-right">Pending MT</th>
                    <th className="px-3 py-2 text-right">Planned (Bags)</th>
                    <th className="px-3 py-2 text-right">Unplanned (Bags)</th>
                    <th className="px-3 py-2 text-right">3d+ Overdue</th>
                    <th className="px-2.5 py-2 text-right">Est. Trucks</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-200">
                  {visiblePlantRows.map((p, idx) => (
                    <tr
                      key={p.plantCode}
                      onClick={() => setPlantFilter((cur) => (cur === p.plantCode ? 'ALL' : p.plantCode))}
                      title="Click to toggle filter on this Plant across all tabs"
                      className="hover:bg-blue-50/50 cursor-pointer"
                    >
                      <td className="px-2.5 py-1.5 text-center font-mono-num text-slate-400">{idx + 1}</td>
                      <td className="px-3 py-1.5 font-mono-num font-bold text-slate-900">
                        Plant {p.plantCode}
                      </td>
                      <td className="px-3 py-1.5 font-mono-num text-slate-600">
                        {p.distChannels.join(', ') || '—'}
                      </td>
                      <td className="px-2.5 py-1.5 text-right font-mono-num">{p.routeCount}</td>
                      <td className="px-2.5 py-1.5 text-right font-mono-num">{p.partyCount}</td>
                      <td className="px-2.5 py-1.5 text-right font-mono-num">{p.soCount}</td>
                      <td className="px-2.5 py-1.5 text-right font-mono-num">{p.variantCount}</td>
                      <td className="px-3 py-1.5 text-right font-mono-num font-bold text-slate-900">
                        {p.sapOpenBags.toLocaleString()}
                      </td>
                      <td className="px-3 py-1.5 text-right font-mono-num text-slate-700">
                        {p.pendingMt.toFixed(2)}
                      </td>
                      <td className="px-3 py-1.5 text-right font-mono-num font-semibold text-emerald-700">
                        {p.plannedBags.toLocaleString()}
                      </td>
                      <td className="px-3 py-1.5 text-right font-mono-num font-bold text-blue-700">
                        {p.unplannedBags.toLocaleString()}
                      </td>
                      <td
                        className={`px-3 py-1.5 text-right font-mono-num font-semibold ${
                          p.overdue3PlusBags > 0 ? 'text-rose-700' : 'text-slate-400'
                        }`}
                      >
                        {p.overdue3PlusBags > 0 ? p.overdue3PlusBags.toLocaleString() : '—'}
                      </td>
                      <td className="px-2.5 py-1.5 text-right font-mono-num font-semibold text-slate-800">
                        {p.estTrucks}
                      </td>
                    </tr>
                  ))}
                  <tr className="bg-slate-100 font-bold text-slate-900 border-t-2 border-slate-300">
                    <td colSpan={7} className="px-3 py-2 text-right uppercase text-[11px]">
                      Grand Total
                    </td>
                    <td className="px-3 py-2 text-right font-mono-num">
                      {computed.totals.sapOpenBags.toLocaleString()}
                    </td>
                    <td className="px-3 py-2 text-right font-mono-num">
                      {computed.totals.pendingMt.toFixed(2)}
                    </td>
                    <td className="px-3 py-2 text-right font-mono-num text-emerald-800">
                      {computed.totals.plannedBags.toLocaleString()}
                    </td>
                    <td className="px-3 py-2 text-right font-mono-num text-blue-800">
                      {computed.totals.unplannedBags.toLocaleString()}
                    </td>
                    <td className="px-3 py-2 text-right font-mono-num text-rose-800">
                      {computed.totals.overdue3PlusBags.toLocaleString()}
                    </td>
                    <td className="px-2.5 py-2 text-right font-mono-num">
                      {Math.max(1, Math.ceil(computed.totals.pendingMt / 18))}
                    </td>
                  </tr>
                </tbody>
              </table>
            </div>
          )}

          {/* 2. ROUTE-WISE SUMMARY */}
          {activeSubTab === 'route' && (
            <div className="overflow-x-auto max-h-[380px] overflow-y-auto border border-slate-200 rounded-md">
              <table className="w-full border-collapse text-xs">
                <thead className="sticky top-0 z-10">
                  <tr className="bg-[#1F4E78] text-white">
                    <th className="px-2.5 py-2 text-center">#</th>
                    <th className="px-3 py-2 text-left">Route</th>
                    <th className="px-3 py-2 text-left">Channel Type</th>
                    <th className="px-2.5 py-2 text-left">Plants</th>
                    <th className="px-2.5 py-2 text-right">Parties</th>
                    <th className="px-2.5 py-2 text-right">SOs</th>
                    <th className="px-2.5 py-2 text-right">SKUs</th>
                    <th className="px-3 py-2 text-right">SAP Open</th>
                    <th className="px-3 py-2 text-right">MT</th>
                    <th className="px-3 py-2 text-right">Planned</th>
                    <th className="px-3 py-2 text-right">Unplanned</th>
                    <th className="px-2.5 py-2 text-right">Max Age</th>
                    <th className="px-2.5 py-2 text-right">Est. Trucks</th>
                    {(onSelectRouteFilter || onJumpToRoutePlanner) && (
                      <th className="px-3 py-2 text-center">Action</th>
                    )}
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-200">
                  {visibleRouteRows.map((r, idx) => (
                    <tr key={r.route} className="hover:bg-slate-50">
                      <td className="px-2.5 py-1.5 text-center font-mono-num text-slate-400">{idx + 1}</td>
                      <td className="px-3 py-1.5 font-mono-num font-bold text-slate-900">{r.route}</td>
                      <td className="px-3 py-1.5 text-slate-600">{r.channelKind}</td>
                      <td className="px-2.5 py-1.5 font-mono-num text-slate-700">{r.plants.join(', ')}</td>
                      <td className="px-2.5 py-1.5 text-right font-mono-num">{r.partyCount}</td>
                      <td className="px-2.5 py-1.5 text-right font-mono-num">{r.soCount}</td>
                      <td className="px-2.5 py-1.5 text-right font-mono-num">{r.variantCount}</td>
                      <td className="px-3 py-1.5 text-right font-mono-num font-semibold text-slate-900">
                        {r.sapOpenBags.toLocaleString()}
                      </td>
                      <td className="px-3 py-1.5 text-right font-mono-num text-slate-700">
                        {r.pendingMt.toFixed(1)}
                      </td>
                      <td className="px-3 py-1.5 text-right font-mono-num text-emerald-700 font-semibold">
                        {r.plannedBags.toLocaleString()}
                      </td>
                      <td className="px-3 py-1.5 text-right font-mono-num font-bold text-blue-700">
                        {r.unplannedBags.toLocaleString()}
                      </td>
                      <td className="px-2.5 py-1.5 text-right font-mono-num">
                        {r.maxAgeDays !== null ? (
                          <span
                            className={`px-1.5 py-0.5 rounded text-[10px] font-bold ${
                              r.maxAgeDays >= 7
                                ? 'bg-red-100 text-red-900'
                                : r.maxAgeDays >= 3
                                ? 'bg-amber-100 text-amber-900'
                                : 'bg-slate-100 text-slate-700'
                            }`}
                          >
                            {r.maxAgeDays}d
                          </span>
                        ) : (
                          '—'
                        )}
                      </td>
                      <td className="px-2.5 py-1.5 text-right font-mono-num font-semibold">{r.estTrucks}</td>
                      {(onSelectRouteFilter || onJumpToRoutePlanner) && (
                        <td className="px-3 py-1.5 text-center whitespace-nowrap">
                          <div className="inline-flex items-center gap-1">
                            {onSelectRouteFilter && (
                              <button
                                type="button"
                                onClick={() => onSelectRouteFilter(r.route)}
                                className="px-1.5 py-0.5 rounded border border-slate-300 bg-white hover:bg-slate-100 text-[10px] font-semibold text-slate-700"
                              >
                                Filter
                              </button>
                            )}
                            {onJumpToRoutePlanner && r.route !== 'NO ROUTE' && r.route !== '#' && (
                              <button
                                type="button"
                                onClick={() => onJumpToRoutePlanner(r.route)}
                                className="px-1.5 py-0.5 rounded bg-blue-700 hover:bg-blue-800 text-white text-[10px] font-semibold"
                              >
                                Plan Route
                              </button>
                            )}
                          </div>
                        </td>
                      )}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}

          {/* 3. VARIANT-WISE PENDING SUMMARY */}
          {activeSubTab === 'variant' && (
            <div className="space-y-2">
              <div className="flex flex-wrap items-center justify-between gap-2 text-xs">
                <div className="inline-flex items-center gap-1 bg-slate-100 p-0.5 rounded border border-slate-200">
                  {[
                    { id: 'ALL' as const, label: `All Variants (${computed.variantRows.length})` },
                    {
                      id: 'SHORT_ONLY' as const,
                      label: `Short Only (${computed.totals.shortVariantCount})`,
                    },
                    {
                      id: 'OK_ONLY' as const,
                      label: `FG Covered (${computed.variantRows.length - computed.totals.shortVariantCount})`,
                    },
                  ].map((f) => (
                    <button
                      key={f.id}
                      type="button"
                      onClick={() => setVariantStatusFilter(f.id)}
                      className={`px-2 py-0.5 rounded text-[11px] font-semibold ${
                        variantStatusFilter === f.id
                          ? 'bg-slate-900 text-white'
                          : 'text-slate-700 hover:bg-white'
                      }`}
                    >
                      {f.label}
                    </button>
                  ))}
                </div>
                {!computed.totals.hasFgMaster && (
                  <span className="text-[11px] text-amber-800 bg-amber-50 border border-amber-200 px-2 py-0.5 rounded">
                    FG Stock (MB52) import hone par Live Shortage automatic minus hogi.
                  </span>
                )}
              </div>

              <div className="overflow-x-auto max-h-[380px] overflow-y-auto border border-slate-200 rounded-md">
                <table className="w-full border-collapse text-xs">
                  <thead className="sticky top-0 z-10">
                    <tr className="bg-[#1F4E78] text-white">
                      <th className="px-2.5 py-2 text-center">#</th>
                      <th className="px-3 py-2 text-left">Material Code</th>
                      <th className="px-3 py-2 text-left">Variant / SKU Description</th>
                      <th className="px-2.5 py-2 text-left">Plants</th>
                      <th className="px-2.5 py-2 text-right">Parties</th>
                      <th className="px-3 py-2 text-right">SAP Open</th>
                      <th className="px-3 py-2 text-right">Planned</th>
                      <th className="px-3 py-2 text-right">Unplanned</th>
                      <th className="px-3 py-2 text-right">MT</th>
                      <th className="px-3 py-2 text-right">Open+Prod FG</th>
                      <th className="px-3 py-2 text-right">Ready FG</th>
                      <th className="px-3 py-2 text-right">Mill Pipe</th>
                      <th className="px-3 py-2 text-right">Short / Balance</th>
                      <th className="px-3 py-2 text-center">Status</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-200">
                    {visibleVariantRows.map((v, idx) => (
                      <tr
                        key={v.normKey}
                        className={
                          v.status === 'SHORT'
                            ? 'bg-red-50/45 hover:bg-red-50/80'
                            : v.status === 'PIPE_COVERS'
                            ? 'bg-amber-50/50 hover:bg-amber-50/80'
                            : 'hover:bg-slate-50'
                        }
                      >
                        <td className="px-2.5 py-1.5 text-center font-mono-num text-slate-400">{idx + 1}</td>
                        <td className="px-3 py-1.5 font-mono-num font-bold text-slate-900 whitespace-nowrap">
                          {v.materialCode}
                        </td>
                        <td className="px-3 py-1.5 font-medium text-slate-900">{v.productDescription}</td>
                        <td className="px-2.5 py-1.5 font-mono-num text-slate-600">{v.plants.join(', ')}</td>
                        <td className="px-2.5 py-1.5 text-right font-mono-num">{v.partyCount}</td>
                        <td className="px-3 py-1.5 text-right font-mono-num font-semibold">
                          {v.sapOpenBags.toLocaleString()}
                        </td>
                        <td className="px-3 py-1.5 text-right font-mono-num text-emerald-700">
                          {v.plannedBags.toLocaleString()}
                        </td>
                        <td className="px-3 py-1.5 text-right font-mono-num font-bold text-blue-700">
                          {v.unplannedBags.toLocaleString()}
                        </td>
                        <td className="px-3 py-1.5 text-right font-mono-num text-slate-700">
                          {v.pendingMt.toFixed(1)}
                        </td>
                        <td className="px-3 py-1.5 text-right font-mono-num text-slate-700">
                          {v.livePhysicalFg.toLocaleString()}
                        </td>
                        <td
                          className={`px-3 py-1.5 text-right font-mono-num font-semibold ${
                            v.readyFg < 0 ? 'text-red-700' : 'text-slate-900'
                          }`}
                        >
                          {v.readyFg.toLocaleString()}
                        </td>
                        <td className="px-3 py-1.5 text-right font-mono-num text-amber-800">
                          {v.pipelineQty > 0 ? `+${v.pipelineQty.toLocaleString()}` : '—'}
                        </td>
                        <td
                          className={`px-3 py-1.5 text-right font-mono-num font-bold ${
                            v.shortBags > 0 ? 'text-red-700' : 'text-emerald-700'
                          }`}
                        >
                          {v.shortBags > 0
                            ? `−${v.shortBags.toLocaleString()}`
                            : `+${Math.max(0, v.readyFg - v.unplannedBags).toLocaleString()}`}
                        </td>
                        <td className="px-3 py-1.5 text-center whitespace-nowrap">
                          {v.status === 'OK' ? (
                            <span className="inline-flex items-center gap-1 px-1.5 py-0.5 rounded bg-emerald-100 text-emerald-900 text-[10px] font-bold">
                              <CheckCircle2 className="w-3 h-3" /> OK
                            </span>
                          ) : v.status === 'PIPE_COVERS' ? (
                            <span className="inline-flex items-center gap-1 px-1.5 py-0.5 rounded bg-amber-100 text-amber-900 text-[10px] font-bold">
                              PIPE COVERS
                            </span>
                          ) : (
                            <span className="inline-flex items-center gap-1 px-1.5 py-0.5 rounded bg-red-100 text-red-900 text-[10px] font-bold">
                              <AlertTriangle className="w-3 h-3" /> SHORT
                            </span>
                          )}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          )}

          {/* 4. ORDER PRODUCTION PLAN */}
          {activeSubTab === 'production_plan' && (
            <div className="space-y-2">
              <div className="flex flex-wrap items-center justify-between gap-2 text-xs bg-amber-50 border border-amber-200 rounded-md px-3 py-2">
                <div className="text-amber-950">
                  <strong>Order Production Plan Logic:</strong> Unplanned Pending Orders + Parked/Unpunched Committed − Live Ready FG (Opening + Daytime Mill Prod) − Incoming Mill Pipeline ={' '}
                  <strong className="font-mono-num text-red-800">
                    Net Produce: {computed.totals.totalNetProduceBags.toLocaleString()} bags (
                    {computed.totals.totalNetProduceMt.toFixed(1)} MT)
                  </strong>
                </div>
                <label className="inline-flex items-center gap-1.5 cursor-pointer font-semibold text-amber-950 select-none">
                  <input
                    type="checkbox"
                    checked={prodOnlyNeed}
                    onChange={(e) => setProdOnlyNeed(e.target.checked)}
                    className="rounded border-amber-400 text-amber-700"
                  />
                  Sirf Production Need Wale SKUs Dikhayein
                </label>
              </div>

              <div className="overflow-x-auto max-h-[380px] overflow-y-auto border border-slate-200 rounded-md">
                <table className="w-full border-collapse text-xs">
                  <thead className="sticky top-0 z-10">
                    <tr className="bg-[#9A3412] text-white">
                      <th className="px-2.5 py-2 text-center">#</th>
                      <th className="px-2.5 py-2 text-center">Priority</th>
                      <th className="px-3 py-2 text-left">Material Code</th>
                      <th className="px-3 py-2 text-left">Variant / SKU</th>
                      <th className="px-2.5 py-2 text-left">Plants</th>
                      <th className="px-3 py-2 text-right">Order Need</th>
                      <th className="px-3 py-2 text-right">Ready FG</th>
                      <th className="px-3 py-2 text-right">Mill Pipe (+ETA)</th>
                      <th className="px-3 py-2 text-right bg-[#7C2D12]">TO PRODUCE (Bags)</th>
                      <th className="px-3 py-2 text-right bg-[#7C2D12]">TO PRODUCE (MT)</th>
                      <th className="px-2.5 py-2 text-right">Blocked Trucks</th>
                      <th className="px-2.5 py-2 text-right">3d+ Overdue</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-200">
                    {visibleProductionRows.map((v, idx) => (
                      <tr
                        key={v.normKey}
                        className={
                          v.priorityRank === 'CRITICAL'
                            ? 'bg-red-50/75 hover:bg-red-100/70'
                            : v.priorityRank === 'HIGH'
                            ? 'bg-amber-50/45 hover:bg-amber-50/80'
                            : 'hover:bg-slate-50'
                        }
                      >
                        <td className="px-2.5 py-1.5 text-center font-mono-num text-slate-500">{idx + 1}</td>
                        <td className="px-2.5 py-1.5 text-center whitespace-nowrap">
                          <span
                            className={`px-1.5 py-0.5 rounded text-[10px] font-bold ${
                              v.priorityRank === 'CRITICAL'
                                ? 'bg-red-700 text-white'
                                : v.priorityRank === 'HIGH'
                                ? 'bg-amber-600 text-white'
                                : v.priorityRank === 'PIPELINE'
                                ? 'bg-sky-100 text-sky-900 border border-sky-300'
                                : 'bg-emerald-100 text-emerald-900'
                            }`}
                          >
                            {v.priorityRank}
                          </span>
                        </td>
                        <td className="px-3 py-1.5 font-mono-num font-bold text-slate-900 whitespace-nowrap">
                          {v.materialCode}
                        </td>
                        <td className="px-3 py-1.5 font-medium text-slate-900">{v.productDescription}</td>
                        <td className="px-2.5 py-1.5 font-mono-num text-slate-600">{v.plants.join(', ')}</td>
                        <td className="px-3 py-1.5 text-right font-mono-num font-semibold text-blue-800">
                          {v.unplannedBags.toLocaleString()}
                        </td>
                        <td className="px-3 py-1.5 text-right font-mono-num">
                          {v.readyFg.toLocaleString()}
                        </td>
                        <td className="px-3 py-1.5 text-right font-mono-num text-amber-800">
                          {v.pipelineQty > 0
                            ? `+${v.pipelineQty.toLocaleString()}${v.pipelineEta ? ` (${v.pipelineEta})` : ''}`
                            : '—'}
                        </td>
                        <td className="px-3 py-1.5 text-right font-mono-num font-extrabold text-red-800 bg-red-50/60">
                          {v.netProduceBags.toLocaleString()}
                        </td>
                        <td className="px-3 py-1.5 text-right font-mono-num font-bold text-red-800 bg-red-50/60">
                          {v.netProduceMt.toFixed(2)}
                        </td>
                        <td className="px-2.5 py-1.5 text-right font-mono-num">
                          {v.blockedVehiclesCount > 0 ? (
                            <span className="font-bold text-rose-700">{v.blockedVehiclesCount}T</span>
                          ) : (
                            '0'
                          )}
                        </td>
                        <td className="px-2.5 py-1.5 text-right font-mono-num">
                          {v.overdue3PlusBags > 0 ? (
                            <span className="font-semibold text-rose-700">
                              {v.overdue3PlusBags.toLocaleString()}
                            </span>
                          ) : (
                            '—'
                          )}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          )}

          {/* 5. CHANNEL x PLANT & AGEING SUMMARY */}
          {activeSubTab === 'channel_matrix' && (
            <div className="grid grid-cols-1 lg:grid-cols-12 gap-3 items-start">
              <div className="lg:col-span-8 overflow-x-auto border border-slate-200 rounded-md">
                <table className="w-full border-collapse text-xs">
                  <thead>
                    <tr className="bg-[#1F4E78] text-white">
                      <th className="px-3 py-2 text-left">Distribution Channel</th>
                      {availablePlants.map((p) => (
                        <th key={p} className="px-2.5 py-2 text-right font-mono-num">
                          Plant {p}
                        </th>
                      ))}
                      <th className="px-2.5 py-2 text-right">Parties</th>
                      <th className="px-2.5 py-2 text-right">SOs</th>
                      <th className="px-3 py-2 text-right">Total Bags</th>
                      <th className="px-3 py-2 text-right">Unplanned</th>
                      <th className="px-3 py-2 text-right">MT</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-200">
                    {computed.channelRows.map((ch) => (
                      <tr key={ch.distChannel} className="hover:bg-slate-50">
                        <td className="px-3 py-1.5 font-semibold text-slate-900">{ch.channelLabel}</td>
                        {availablePlants.map((p) => (
                          <td key={p} className="px-2.5 py-1.5 text-right font-mono-num">
                            {(ch.plantBreakdown[p] || 0) > 0
                              ? (ch.plantBreakdown[p] || 0).toLocaleString()
                              : '—'}
                          </td>
                        ))}
                        <td className="px-2.5 py-1.5 text-right font-mono-num">{ch.partyCount}</td>
                        <td className="px-2.5 py-1.5 text-right font-mono-num">{ch.soCount}</td>
                        <td className="px-3 py-1.5 text-right font-mono-num font-bold">
                          {ch.sapOpenBags.toLocaleString()}
                        </td>
                        <td className="px-3 py-1.5 text-right font-mono-num font-bold text-blue-700">
                          {ch.unplannedBags.toLocaleString()}
                        </td>
                        <td className="px-3 py-1.5 text-right font-mono-num">
                          {ch.pendingMt.toFixed(1)}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>

              <div className="lg:col-span-4 border border-slate-200 rounded-md overflow-hidden">
                <div className="px-3 py-2 bg-slate-100 border-b border-slate-200 font-bold text-xs text-slate-800">
                  Order Date Ageing Breakdown
                </div>
                <table className="w-full border-collapse text-xs">
                  <tbody className="divide-y divide-slate-200">
                    <tr>
                      <td className="px-3 py-1.5 text-emerald-800 font-semibold">0–1 Day (Fresh)</td>
                      <td className="px-3 py-1.5 text-right font-mono-num font-bold">
                        {computed.agingTotals.fresh01.toLocaleString()}b
                      </td>
                    </tr>
                    <tr>
                      <td className="px-3 py-1.5 text-slate-700 font-semibold">2 Days</td>
                      <td className="px-3 py-1.5 text-right font-mono-num font-bold">
                        {computed.agingTotals.mid2.toLocaleString()}b
                      </td>
                    </tr>
                    <tr className="bg-amber-50/60">
                      <td className="px-3 py-1.5 text-amber-900 font-semibold">3–6 Days (Warning)</td>
                      <td className="px-3 py-1.5 text-right font-mono-num font-bold text-amber-900">
                        {computed.agingTotals.warn36.toLocaleString()}b
                      </td>
                    </tr>
                    <tr className="bg-red-50/60">
                      <td className="px-3 py-1.5 text-red-900 font-semibold">7+ Days (Critical Overdue)</td>
                      <td className="px-3 py-1.5 text-right font-mono-num font-bold text-red-800">
                        {computed.agingTotals.crit7Plus.toLocaleString()}b
                      </td>
                    </tr>
                    {computed.agingTotals.unknownDate > 0 && (
                      <tr>
                        <td className="px-3 py-1.5 text-slate-500">No Order Date</td>
                        <td className="px-3 py-1.5 text-right font-mono-num">
                          {computed.agingTotals.unknownDate.toLocaleString()}b
                        </td>
                      </tr>
                    )}
                  </tbody>
                </table>
              </div>
            </div>
          )}
        </div>
      )}
    </section>
  );
};
