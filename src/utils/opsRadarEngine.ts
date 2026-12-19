import { jsPDF } from 'jspdf';
import {
  AdjacentRoutePair,
  AgencyRule,
  AgencyRuleStatus,
  ArchiveRecord,
  CleanedOrderRow,
  DemandLogisticsMeta,
  DockStageId,
  FgDeductionMode,
  FgProductionReceipt,
  FgStockItem,
  MillPipelineBatch,
  RouteFreightRateCard,
  VehicleDirectoryEntry,
  WorkspaceBrandingConfig,
} from '../types/demand';
import {
  buildOrderPlanKey,
  buildPartialReducedMaterialRows,
  buildPlannedQtyMap,
  computeOrderAgeDays,
  extractAgency,
  formatDisplayDate,
  getDemandMetaEntry,
  isArchiveDeducted,
  localDateIso,
  normalizeDateIso,
  normalizeSkuKey,
  parseFlexibleDateTimeMs,
  parseUnitWeightKg,
  routeMatches,
} from './demandEngine';
import { buildLiveFgBalanceRows, evaluateRouteFreightRate } from './opsEngine';
import { getDisplayBrandName } from './documentBranding';

/* =========================================================
   1. PARTY FILL-RATE & CUT-LOSS SCOREBOARD
   ========================================================= */
export interface PartyFillRateRow {
  partyKey: string;
  drCode: string;
  agNo: string;
  partyName: string;
  routes: string[];
  orderedBags: number;
  plannedDispatchedBags: number;
  billedObdBags: number;
  pendingOpenBags: number;
  reducedCutBags: number;
  fillRatePct: number;
  serviceTier: 'HEALTHY' | 'WATCH' | 'CRITICAL';
  topCutReason: string;
  ruleStatus: AgencyRuleStatus;
  creditBlockNote: string;
  demandsCount: number;
  latestDemandId: string;
  quickToken: string;
}

export interface PartyFillRateReport {
  rows: PartyFillRateRow[];
  totalParties: number;
  criticalCount: number;
  watchCount: number;
  healthyCount: number;
  totalOrderedBags: number;
  totalPlannedBags: number;
  totalCutBags: number;
  overallFillRatePct: number;
}

export function buildPartyFillRateScoreboard(params: {
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  agencyRules?: Record<string, AgencyRule>;
}): PartyFillRateReport {
  const { cleanedData, archive, agencyRules = {} } = params;
  const plannedMap = buildPlannedQtyMap(archive);
  const partialData = buildPartialReducedMaterialRows(cleanedData, archive);

  interface Bucket {
    partyKey: string;
    drCode: string;
    agNo: string;
    partyName: string;
    routes: Set<string>;
    plannedDispatchedBags: number;
    billedObdBags: number;
    pendingOpenBags: number;
    reducedCutBags: number;
    deductedCutBags: number;
    reasons: Map<string, number>;
    creditBlockNote: string;
    demandIds: Set<string>;
    latestDemandId: string;
    latestMs: number;
  }

  const buckets = new Map<string, Bucket>();
  const ensureBucket = (
    drCode: string,
    agNo: string,
    partyName: string
  ): Bucket => {
    const cleanDr = (drCode || '').trim().toUpperCase();
    const cleanAg = (agNo || '').trim().toUpperCase();
    const cleanName = (partyName || '').trim();
    const key = cleanDr || (cleanAg ? `AG:${cleanAg}` : cleanName.toUpperCase()) || 'UNKNOWN';
    let b = buckets.get(key);
    if (!b) {
      b = {
        partyKey: key,
        drCode: cleanDr,
        agNo: cleanAg,
        partyName: cleanName || cleanDr || cleanAg || 'Party',
        routes: new Set<string>(),
        plannedDispatchedBags: 0,
        billedObdBags: 0,
        pendingOpenBags: 0,
        reducedCutBags: 0,
        deductedCutBags: 0,
        reasons: new Map<string, number>(),
        creditBlockNote: '',
        demandIds: new Set<string>(),
        latestDemandId: '',
        latestMs: 0,
      };
      buckets.set(key, b);
    } else {
      if (!b.drCode && cleanDr) b.drCode = cleanDr;
      if (!b.agNo && cleanAg) b.agNo = cleanAg;
      if ((!b.partyName || b.partyName === 'Party') && cleanName) b.partyName = cleanName;
    }
    return b;
  };

  for (const row of cleanedData) {
    const openQty = Math.max(0, Number(row.openQuantity) || 0);
    const ag = extractAgency(row.agency, row.partyName);
    const b = ensureBucket(row.drCode, ag, row.partyName);
    if (row.route?.trim()) b.routes.add(row.route.trim().toUpperCase());
    if (row.creditBlock?.trim() && !b.creditBlockNote) {
      b.creditBlockNote = row.creditBlock.trim();
    } else if (row.deliveryBlock?.trim() && !b.creditBlockNote) {
      b.creditBlockNote = row.deliveryBlock.trim();
    }

    const planKey = buildOrderPlanKey(
      row.drCode,
      row.salesOrder,
      row.productCode,
      row.agency,
      row.posCode || '',
      row.partyName
    );
    const alreadyPlanned = planKey ? plannedMap.get(planKey) || 0 : 0;
    const unplanned = Math.max(0, openQty - alreadyPlanned);
    b.pendingOpenBags += unplanned;
  }

  for (const rec of archive) {
    const qty = Math.max(0, Number(rec.qty) || 0);
    const b = ensureBucket(rec.drCode, rec.agNo, rec.partyName);
    if (rec.route?.trim()) b.routes.add(rec.route.trim().toUpperCase());
    if (isArchiveDeducted(rec)) {
      const orig = Math.max(0, Number(rec.originalPendingQty) || 0);
      if (orig > qty) {
        b.deductedCutBags += orig - qty;
      }
    }
    if (qty <= 0) continue;
    b.plannedDispatchedBags += qty;
    if ((rec.sapObdNo || '').trim()) {
      b.billedObdBags += qty;
    }
    if (rec.demandId?.trim()) {
      b.demandIds.add(rec.demandId.trim());
      const ms = parseFlexibleDateTimeMs(rec.dateTime || '') ?? 0;
      if (ms >= b.latestMs) {
        b.latestMs = ms;
        b.latestDemandId = rec.demandId.trim();
      }
    }
  }

  for (const pRow of partialData.rows) {
    if (pRow.reducedQty <= 0) continue;
    const b = ensureBucket(pRow.drCode, pRow.agNo, pRow.partyName);
    b.reducedCutBags += pRow.reducedQty;
    const reason = (pRow.reason || 'Manual Quantity Cut').trim();
    b.reasons.set(reason, (b.reasons.get(reason) || 0) + pRow.reducedQty);
  }

  const rows: PartyFillRateRow[] = [];
  let criticalCount = 0;
  let watchCount = 0;
  let healthyCount = 0;
  let totalOrderedBags = 0;
  let totalPlannedBags = 0;
  let totalCutBags = 0;

  buckets.forEach((b) => {
    const activeNonDeductedCut = Math.max(0, b.reducedCutBags - b.deductedCutBags);
    const cutTotal = b.deductedCutBags + Math.max(b.pendingOpenBags, activeNonDeductedCut);
    const effectiveOrdered = b.plannedDispatchedBags + cutTotal;
    if (effectiveOrdered <= 0) return;

    const fillRatePct = Math.min(
      100,
      Math.round((b.plannedDispatchedBags / effectiveOrdered) * 100)
    );
    const serviceTier: PartyFillRateRow['serviceTier'] =
      fillRatePct >= 90 ? 'HEALTHY' : fillRatePct >= 70 ? 'WATCH' : 'CRITICAL';
    if (serviceTier === 'CRITICAL') criticalCount += 1;
    else if (serviceTier === 'WATCH') watchCount += 1;
    else healthyCount += 1;

    const topReasonEntry = Array.from(b.reasons.entries()).sort((x, y) => y[1] - x[1])[0];
    const topCutReason = topReasonEntry
      ? topReasonEntry[0]
      : b.creditBlockNote
      ? `Block: ${b.creditBlockNote}`
      : b.pendingOpenBags > 0
      ? 'Pending Truck Plan'
      : '—';

    const rule = b.drCode ? agencyRules[b.drCode] : undefined;

    totalOrderedBags += effectiveOrdered;
    totalPlannedBags += b.plannedDispatchedBags;
    totalCutBags += cutTotal;

    rows.push({
      partyKey: b.partyKey,
      drCode: b.drCode,
      agNo: b.agNo,
      partyName: b.partyName,
      routes: Array.from(b.routes).sort(),
      orderedBags: effectiveOrdered,
      plannedDispatchedBags: b.plannedDispatchedBags,
      billedObdBags: b.billedObdBags,
      pendingOpenBags: b.pendingOpenBags,
      reducedCutBags: b.reducedCutBags,
      fillRatePct,
      serviceTier,
      topCutReason,
      ruleStatus: rule?.status || 'NORMAL',
      creditBlockNote: b.creditBlockNote || rule?.note || '',
      demandsCount: b.demandIds.size,
      latestDemandId: b.latestDemandId,
      quickToken: b.agNo || b.drCode || b.partyName,
    });
  });

  rows.sort(
    (a, b) =>
      a.fillRatePct - b.fillRatePct ||
      b.reducedCutBags + b.pendingOpenBags - (a.reducedCutBags + a.pendingOpenBags) ||
      b.orderedBags - a.orderedBags
  );

  const overallFillRatePct =
    totalOrderedBags > 0 ? Math.min(100, Math.round((totalPlannedBags / totalOrderedBags) * 100)) : 100;

  return {
    rows,
    totalParties: rows.length,
    criticalCount,
    watchCount,
    healthyCount,
    totalOrderedBags,
    totalPlannedBags,
    totalCutBags,
    overallFillRatePct,
  };
}

/* =========================================================
   2. UNDER-LOAD DEAD-FREIGHT & ROUTE LEAK AUDIT
   ========================================================= */
export interface DeadFreightDemandRow {
  demandId: string;
  dateIso: string;
  vehicleNo: string;
  colorCode: string;
  route: string;
  transporterName: string;
  bags: number;
  actualMt: number;
  capacityMt: number;
  unusedMt: number;
  utilizationPct: number;
  freightAmount: number;
  freightMode: string;
  actualPerMt: number;
  idealPerMt: number;
  estimatedWasteRupees: number;
  hasObd: boolean;
  isHold: boolean;
  leakLevel: 'SEVERE' | 'MODERATE' | 'OPTIMAL' | 'NO_CAPACITY';
}

export interface DeadFreightMergeSuggestion {
  demandIdA: string;
  vehicleA: string;
  routeA: string;
  mtA: number;
  demandIdB: string;
  vehicleB: string;
  routeB: string;
  mtB: number;
  combinedMt: number;
  targetCapacityMt: number;
  combinedUtilPct: number;
  relationLabel: string;
}

export interface DeadFreightAuditReport {
  rows: DeadFreightDemandRow[];
  mergeSuggestions: DeadFreightMergeSuggestion[];
  totalDemandsAudited: number;
  underLoadedCount: number;
  totalUnusedMt: number;
  totalEstimatedWasteRupees: number;
  avgUtilizationPct: number;
}

export function buildDeadFreightAuditReport(params: {
  archive: ArchiveRecord[];
  demandMeta: Record<string, DemandLogisticsMeta>;
  vehicleDirectory?: VehicleDirectoryEntry[];
  adjacentRoutePairs?: AdjacentRoutePair[];
  defaultBagWeightKg?: number;
  dateRange?: 'TODAY' | '7D' | '30D' | 'ALL';
  thresholdPct?: number;
}): DeadFreightAuditReport {
  const {
    archive,
    demandMeta,
    vehicleDirectory = [],
    adjacentRoutePairs = [],
    defaultBagWeightKg = 50,
    dateRange = 'ALL',
    thresholdPct = 85,
  } = params;

  const todayIso = localDateIso();
  const todayMs = Date.parse(`${todayIso}T00:00:00`);

  const dirByVeh = new Map<string, VehicleDirectoryEntry>();
  for (const v of vehicleDirectory) {
    const k = (v.vehicleNo || '').trim().toUpperCase().replace(/\s+/g, '');
    if (k && !dirByVeh.has(k)) dirByVeh.set(k, v);
  }

  const adjacentMap = new Map<string, Set<string>>();
  for (const p of adjacentRoutePairs) {
    const a = (p.routeA || '').trim().toUpperCase();
    const b = (p.routeB || '').trim().toUpperCase();
    if (!a || !b || a === b) continue;
    if (!adjacentMap.has(a)) adjacentMap.set(a, new Set());
    if (!adjacentMap.has(b)) adjacentMap.set(b, new Set());
    adjacentMap.get(a)!.add(b);
    adjacentMap.get(b)!.add(a);
  }

  const grouped = new Map<
    string,
    {
      demandId: string;
      dateIso: string;
      vehicleNo: string;
      colorCode: string;
      route: string;
      bags: number;
      kg: number;
      hasObd: boolean;
      routesSet: Set<string>;
    }
  >();

  for (const rec of archive) {
    const did = (rec.demandId || '').trim();
    if (!did) continue;
    const qty = Math.max(0, Number(rec.qty) || 0);
    if (qty <= 0) continue;
    const dIso = normalizeDateIso(rec.dateTime) || todayIso;

    if (dateRange === 'TODAY' && dIso !== todayIso) continue;
    if (dateRange === '7D' || dateRange === '30D') {
      const recMs = Date.parse(`${dIso}T00:00:00`);
      const maxDays = dateRange === '7D' ? 7 : 30;
      if (Number.isFinite(recMs) && Number.isFinite(todayMs)) {
        const diffDays = (todayMs - recMs) / (1000 * 60 * 60 * 24);
        if (diffDays > maxDays || diffDays < -2) continue;
      }
    }

    const { kg: uKg } = parseUnitWeightKg(rec.productDescription || '', defaultBagWeightKg);
    const rt = (rec.route || '').trim().toUpperCase();
    const g = grouped.get(did);
    if (g) {
      g.bags += qty;
      g.kg += qty * uKg;
      if (rt) g.routesSet.add(rt);
      if ((rec.sapObdNo || '').trim()) g.hasObd = true;
    } else {
      const routesSet = new Set<string>();
      if (rt) routesSet.add(rt);
      grouped.set(did, {
        demandId: did,
        dateIso: dIso,
        vehicleNo: (rec.vehicleNo || '').trim().toUpperCase(),
        colorCode: rec.colorCode || 'BLUE',
        route: rt || 'ALL',
        bags: qty,
        kg: qty * uKg,
        hasObd: Boolean((rec.sapObdNo || '').trim()),
        routesSet,
      });
    }
  }

  const rows: DeadFreightDemandRow[] = [];
  let underLoadedCount = 0;
  let totalUnusedMt = 0;
  let totalEstimatedWasteRupees = 0;
  let utilSum = 0;
  let utilCount = 0;

  grouped.forEach((g) => {
    const meta = getDemandMetaEntry(demandMeta, g.demandId);
    const vehKey = g.vehicleNo.replace(/\s+/g, '');
    const dir = dirByVeh.get(vehKey);
    const actualMt = g.kg / 1000;
    const capacityMt =
      Math.max(0, Number(meta?.truckCapacityMt) || 0) ||
      Math.max(0, Number(dir?.defaultCapacityMt) || 0);

    const freightAmount = Math.max(0, Number(meta?.freightAmount) || 0);
    const freightMode = meta?.freightMode || (freightAmount > 0 ? 'FIXED' : '—');
    const isHold =
      meta?.carryForwardStatus === 'POSTPONED_HOLD' ||
      g.vehicleNo.startsWith('HOLD');

    const utilizationPct =
      capacityMt > 0 ? Math.min(130, Math.round((actualMt / capacityMt) * 100)) : 0;
    const unusedMt = capacityMt > 0 ? Math.max(0, capacityMt - actualMt) : 0;
    const actualPerMt = actualMt > 0 && freightAmount > 0 ? Math.round(freightAmount / actualMt) : 0;
    const idealPerMt = capacityMt > 0 && freightAmount > 0 ? Math.round(freightAmount / capacityMt) : 0;

    let estimatedWasteRupees = 0;
    if (capacityMt > 0 && utilizationPct < thresholdPct && freightAmount > 0) {
      // Fixed or minimum-truck freight wastes proportional empty capacity
      const factor = freightMode === 'FIXED' ? 1 : 0.45;
      estimatedWasteRupees = Math.round(freightAmount * (unusedMt / capacityMt) * factor);
    }

    let leakLevel: DeadFreightDemandRow['leakLevel'] = 'NO_CAPACITY';
    if (capacityMt > 0) {
      utilSum += utilizationPct;
      utilCount += 1;
      if (utilizationPct < Math.max(50, thresholdPct - 15)) {
        leakLevel = 'SEVERE';
        underLoadedCount += 1;
      } else if (utilizationPct < thresholdPct) {
        leakLevel = 'MODERATE';
        underLoadedCount += 1;
      } else {
        leakLevel = 'OPTIMAL';
      }
      totalUnusedMt += unusedMt;
      totalEstimatedWasteRupees += estimatedWasteRupees;
    }

    const displayRoute =
      g.routesSet.size > 1
        ? Array.from(g.routesSet).slice(0, 2).join('+')
        : g.route || 'ALL';

    rows.push({
      demandId: g.demandId,
      dateIso: g.dateIso,
      vehicleNo: g.vehicleNo,
      colorCode: g.colorCode,
      route: displayRoute,
      transporterName: meta?.transporterName || dir?.transporterName || '—',
      bags: g.bags,
      actualMt,
      capacityMt,
      unusedMt,
      utilizationPct,
      freightAmount,
      freightMode,
      actualPerMt,
      idealPerMt,
      estimatedWasteRupees,
      hasObd: g.hasObd,
      isHold,
      leakLevel,
    });
  });

  rows.sort(
    (a, b) =>
      b.estimatedWasteRupees - a.estimatedWasteRupees ||
      b.unusedMt - a.unusedMt ||
      a.utilizationPct - b.utilizationPct
  );

  // Find active / unbilled 2-truck merge opportunities on same or adjacent route
  const mergeSuggestions: DeadFreightMergeSuggestion[] = [];
  const mergePool = rows.filter(
    (r) => !r.hasObd && r.capacityMt > 0 && r.utilizationPct < thresholdPct
  );
  const usedIds = new Set<string>();

  for (let i = 0; i < mergePool.length; i++) {
    const a = mergePool[i];
    if (usedIds.has(a.demandId)) continue;
    for (let j = i + 1; j < mergePool.length; j++) {
      const b = mergePool[j];
      if (usedIds.has(b.demandId)) continue;
      if (a.dateIso !== b.dateIso) continue;
      const targetCap = Math.max(a.capacityMt, b.capacityMt);
      const combinedMt = a.actualMt + b.actualMt;
      if (combinedMt > targetCap * 1.03) continue;

      const rtA = a.route.split('+')[0].trim().toUpperCase();
      const rtB = b.route.split('+')[0].trim().toUpperCase();
      const sameRoute = rtA && rtB && rtA === rtB;
      const isAdj = Boolean(rtA && rtB && adjacentMap.get(rtA)?.has(rtB));
      if (!sameRoute && !isAdj) continue;

      usedIds.add(a.demandId);
      usedIds.add(b.demandId);
      mergeSuggestions.push({
        demandIdA: a.demandId,
        vehicleA: a.vehicleNo,
        routeA: a.route,
        mtA: a.actualMt,
        demandIdB: b.demandId,
        vehicleB: b.vehicleNo,
        routeB: b.route,
        mtB: b.actualMt,
        combinedMt,
        targetCapacityMt: targetCap,
        combinedUtilPct: Math.min(105, Math.round((combinedMt / targetCap) * 100)),
        relationLabel: sameRoute ? `Same Route (${rtA})` : `Adjacent (${rtA} + ${rtB})`,
      });
      break;
    }
  }

  return {
    rows,
    mergeSuggestions,
    totalDemandsAudited: rows.length,
    underLoadedCount,
    totalUnusedMt,
    totalEstimatedWasteRupees,
    avgUtilizationPct: utilCount > 0 ? Math.round(utilSum / utilCount) : 0,
  };
}

/* =========================================================
   3. TRUCK TURNAROUND TIME (TAT) & DETENTION RADAR
   ========================================================= */
export interface TruckTatRow {
  demandId: string;
  dateIso: string;
  vehicleNo: string;
  colorCode: string;
  route: string;
  transporterName: string;
  driverName: string;
  bags: number;
  mt: number;
  dockStage: DockStageId;
  elapsedMins: number;
  elapsedLabel: string;
  detentionHours: number;
  detentionCharge: number;
  tatBand: 'FAST' | 'MODERATE' | 'CRITICAL';
  isCompleted: boolean;
}

export interface PlantBottleneckRow {
  plantOrSloc: string;
  trucksCount: number;
  slowTrucksCount: number;
  avgElapsedMins: number;
  totalBags: number;
}

export interface TruckTatDetentionReport {
  rows: TruckTatRow[];
  plantBottlenecks: PlantBottleneckRow[];
  totalTrucks: number;
  activeInYardCount: number;
  criticalDetentionCount: number;
  avgTatMins: number;
  totalDetentionCharge: number;
}

export function buildTruckTatDetentionReport(params: {
  archive: ArchiveRecord[];
  demandMeta: Record<string, DemandLogisticsMeta>;
  vehicleDirectory?: VehicleDirectoryEntry[];
  materialSlocs?: Record<string, string>;
  defaultBagWeightKg?: number;
  dateFilter?: 'TODAY' | '7D' | 'ALL';
  nowMs?: number;
}): TruckTatDetentionReport {
  const {
    archive,
    demandMeta,
    vehicleDirectory = [],
    materialSlocs = {},
    defaultBagWeightKg = 50,
    dateFilter = 'ALL',
    nowMs = Date.now(),
  } = params;

  const todayIso = localDateIso();
  const todayMs = Date.parse(`${todayIso}T00:00:00`);

  const dirByVeh = new Map<string, VehicleDirectoryEntry>();
  for (const v of vehicleDirectory) {
    const k = (v.vehicleNo || '').trim().toUpperCase().replace(/\s+/g, '');
    if (k && !dirByVeh.has(k)) dirByVeh.set(k, v);
  }

  const grouped = new Map<
    string,
    {
      demandId: string;
      dateIso: string;
      dateTime: string;
      vehicleNo: string;
      colorCode: string;
      route: string;
      bags: number;
      kg: number;
      plants: Set<string>;
    }
  >();

  for (const rec of archive) {
    const did = (rec.demandId || '').trim();
    if (!did) continue;
    const qty = Math.max(0, Number(rec.qty) || 0);
    if (qty <= 0) continue;
    const dIso = normalizeDateIso(rec.dateTime) || todayIso;

    if (dateFilter === 'TODAY' && dIso !== todayIso) continue;
    if (dateFilter === '7D') {
      const recMs = Date.parse(`${dIso}T00:00:00`);
      if (Number.isFinite(recMs) && Number.isFinite(todayMs)) {
        const diff = (todayMs - recMs) / (1000 * 60 * 60 * 24);
        if (diff > 7 || diff < -2) continue;
      }
    }

    const { kg: uKg } = parseUnitWeightKg(rec.productDescription || '', defaultBagWeightKg);
    const sloc =
      materialSlocs[normalizeSkuKey(rec.materialCode)] ||
      materialSlocs[(rec.materialCode || '').trim().toUpperCase()] ||
      rec.plantCode ||
      '';

    const g = grouped.get(did);
    if (g) {
      g.bags += qty;
      g.kg += qty * uKg;
      if (sloc.trim()) g.plants.add(sloc.trim().toUpperCase());
    } else {
      const plants = new Set<string>();
      if (sloc.trim()) plants.add(sloc.trim().toUpperCase());
      grouped.set(did, {
        demandId: did,
        dateIso: dIso,
        dateTime: rec.dateTime || '',
        vehicleNo: (rec.vehicleNo || '').trim().toUpperCase(),
        colorCode: rec.colorCode || 'BLUE',
        route: (rec.route || '').trim().toUpperCase() || 'ALL',
        bags: qty,
        kg: qty * uKg,
        plants,
      });
    }
  }

  const rows: TruckTatRow[] = [];
  const plantAgg = new Map<
    string,
    { trucks: number; slowTrucks: number; sumMins: number; totalBags: number }
  >();

  let activeInYardCount = 0;
  let criticalDetentionCount = 0;
  let totalTatMinsSum = 0;
  let totalDetentionCharge = 0;

  grouped.forEach((g) => {
    const meta = getDemandMetaEntry(demandMeta, g.demandId);
    const dir = dirByVeh.get(g.vehicleNo.replace(/\s+/g, ''));
    const dockStage: DockStageId = meta?.dockStage || 'PLANNED';
    const isCompleted = dockStage === 'OUT';

    const startMs =
      parseFlexibleDateTimeMs(meta?.loadingStartedAt || '') ??
      parseFlexibleDateTimeMs(g.dateTime) ??
      nowMs;
    const endMs = isCompleted
      ? parseFlexibleDateTimeMs(meta?.stageUpdatedAt || '') ?? nowMs
      : nowMs;

    const elapsedMins = Math.max(0, Math.round((endMs - startMs) / 60000));
    const hrs = Math.floor(elapsedMins / 60);
    const mins = elapsedMins % 60;
    const elapsedLabel = hrs > 0 ? `${hrs}h ${mins}m` : `${mins}m`;

    const detentionHours = Math.max(0, Number(meta?.detentionHours) || 0);
    const detentionCharge = Math.max(0, Number(meta?.detentionCharge) || 0);

    const tatBand: TruckTatRow['tatBand'] =
      elapsedMins > 180 || detentionHours > 0
        ? 'CRITICAL'
        : elapsedMins > 90
        ? 'MODERATE'
        : 'FAST';

    if (!isCompleted && dockStage !== 'PLANNED') activeInYardCount += 1;
    if (!isCompleted && dockStage === 'PLANNED' && elapsedMins > 30) activeInYardCount += 1;
    if (tatBand === 'CRITICAL') criticalDetentionCount += 1;

    totalTatMinsSum += elapsedMins;
    totalDetentionCharge += detentionCharge;

    const plantsToTrack = g.plants.size > 0 ? Array.from(g.plants) : ['GENERAL'];
    for (const pl of plantsToTrack) {
      const p = plantAgg.get(pl) || { trucks: 0, slowTrucks: 0, sumMins: 0, totalBags: 0 };
      p.trucks += 1;
      if (tatBand === 'CRITICAL') p.slowTrucks += 1;
      p.sumMins += elapsedMins;
      p.totalBags += g.bags;
      plantAgg.set(pl, p);
    }

    rows.push({
      demandId: g.demandId,
      dateIso: g.dateIso,
      vehicleNo: g.vehicleNo,
      colorCode: g.colorCode,
      route: g.route,
      transporterName: meta?.transporterName || dir?.transporterName || '—',
      driverName: meta?.driverName || dir?.driverName || '—',
      bags: g.bags,
      mt: g.kg / 1000,
      dockStage,
      elapsedMins,
      elapsedLabel,
      detentionHours,
      detentionCharge,
      tatBand,
      isCompleted,
    });
  });

  rows.sort((a, b) => {
    if (a.isCompleted !== b.isCompleted) return a.isCompleted ? 1 : -1;
    return b.elapsedMins - a.elapsedMins;
  });

  const plantBottlenecks: PlantBottleneckRow[] = Array.from(plantAgg.entries())
    .map(([plantOrSloc, v]) => ({
      plantOrSloc,
      trucksCount: v.trucks,
      slowTrucksCount: v.slowTrucks,
      avgElapsedMins: v.trucks > 0 ? Math.round(v.sumMins / v.trucks) : 0,
      totalBags: v.totalBags,
    }))
    .sort((a, b) => b.avgElapsedMins - a.avgElapsedMins || b.slowTrucksCount - a.slowTrucksCount);

  return {
    rows,
    plantBottlenecks,
    totalTrucks: rows.length,
    activeInYardCount,
    criticalDetentionCount,
    avgTatMins: rows.length > 0 ? Math.round(totalTatMinsSum / rows.length) : 0,
    totalDetentionCharge,
  };
}

/* =========================================================
   4. STALE SO & ORDER-EXPIRY RISK RADAR
   ========================================================= */
export interface StaleOrderRiskRow {
  rowId: string;
  salesOrder: string;
  orderDate: string;
  ageDays: number;
  drCode: string;
  agNo: string;
  posCode: string;
  partyName: string;
  route: string;
  materialCode: string;
  productDescription: string;
  unplannedBags: number;
  estimatedMt: number;
  fgReadyBags: number | null;
  fgStatus: 'READY' | 'PARTIAL_FG' | 'SHORT' | 'NO_FG_MASTER';
  creditBlock: string;
  quickToken: string;
}

export interface StaleOrderRiskReport {
  rows: StaleOrderRiskRow[];
  totalStaleLines: number;
  totalStaleBags: number;
  totalStaleMt: number;
  readyToClearLines: number;
  readyToClearBags: number;
  readyTokensForQuickInput: string[];
  routeBreakdown: Array<{ route: string; lines: number; bags: number; readyBags: number }>;
}

export function buildStaleOrderRiskRadar(params: {
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  fgStock?: FgStockItem[];
  openingFgStock?: FgStockItem[];
  productionReceipts?: FgProductionReceipt[];
  millPipeline?: MillPipelineBatch[];
  fgDeductionMode?: FgDeductionMode;
  fgBaselineAt?: string;
  materialSlocs?: Record<string, string>;
  defaultBagWeightKg?: number;
  minAgeDays?: number;
}): StaleOrderRiskReport {
  const {
    cleanedData,
    archive,
    fgStock = [],
    openingFgStock,
    productionReceipts = [],
    millPipeline = [],
    fgDeductionMode = 'UNPUNCHED',
    fgBaselineAt = '',
    materialSlocs = {},
    defaultBagWeightKg = 50,
    minAgeDays = 3,
  } = params;

  const plannedMap = buildPlannedQtyMap(archive);
  const hasFgMaster = fgStock.length > 0 || (openingFgStock || []).length > 0;
  const liveFgByNorm = new Map<string, number>();

  if (hasFgMaster) {
    const fgRows = buildLiveFgBalanceRows({
      cleanedData,
      archive,
      openingFgStock: openingFgStock || fgStock,
      productionReceipts,
      millPipeline,
      fgDeductionMode,
      fgBaselineAt,
      materialSlocs,
    });
    for (const r of fgRows) {
      const norm = normalizeSkuKey(r.materialCode);
      if (norm && !liveFgByNorm.has(norm)) {
        liveFgByNorm.set(norm, r.readyAvailable);
      }
    }
  }

  const rows: StaleOrderRiskRow[] = [];
  const routeAgg = new Map<string, { lines: number; bags: number; readyBags: number }>();
  const readyTokenSet = new Set<string>();

  let totalStaleBags = 0;
  let totalStaleMt = 0;
  let readyToClearLines = 0;
  let readyToClearBags = 0;

  for (const row of cleanedData) {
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
    const unplanned = Math.max(0, openQty - (planKey ? plannedMap.get(planKey) || 0 : 0));
    if (unplanned <= 0) continue;

    const ageDays = computeOrderAgeDays(row.orderDate);
    if (ageDays === null || ageDays < minAgeDays) continue;

    const { kg: uKg } = parseUnitWeightKg(row.productDescription || '', defaultBagWeightKg);
    const estMt = (unplanned * uKg) / 1000;
    const ag = extractAgency(row.agency, row.partyName);
    const rt = (row.route || '').trim().toUpperCase() || 'UNASSIGNED';

    let fgReadyBags: number | null = null;
    let fgStatus: StaleOrderRiskRow['fgStatus'] = 'NO_FG_MASTER';
    if (hasFgMaster) {
      const ready = liveFgByNorm.get(normalizeSkuKey(row.productCode)) ?? 0;
      fgReadyBags = ready;
      if (ready >= unplanned) {
        fgStatus = 'READY';
        readyToClearLines += 1;
        readyToClearBags += unplanned;
      } else if (ready > 0) {
        fgStatus = 'PARTIAL_FG';
      } else {
        fgStatus = 'SHORT';
      }
    }

    const token =
      (row.posCode || '').trim() ||
      ag ||
      (row.drCode || '').trim() ||
      (row.partyName || '').trim();
    if ((!hasFgMaster || fgStatus === 'READY') && !row.creditBlock && token) {
      readyTokenSet.add(token);
    }

    totalStaleBags += unplanned;
    totalStaleMt += estMt;

    const rAgg = routeAgg.get(rt) || { lines: 0, bags: 0, readyBags: 0 };
    rAgg.lines += 1;
    rAgg.bags += unplanned;
    if (fgStatus === 'READY' || !hasFgMaster) rAgg.readyBags += unplanned;
    routeAgg.set(rt, rAgg);

    rows.push({
      rowId: row.id,
      salesOrder: row.salesOrder || '—',
      orderDate: row.orderDate || '',
      ageDays,
      drCode: (row.drCode || '').trim().toUpperCase(),
      agNo: ag,
      posCode: (row.posCode || '').trim().toUpperCase(),
      partyName: row.partyName || row.drCode || 'Party',
      route: rt,
      materialCode: row.productCode || '',
      productDescription: row.productDescription || row.productCode || '',
      unplannedBags: unplanned,
      estimatedMt: estMt,
      fgReadyBags,
      fgStatus,
      creditBlock: (row.creditBlock || row.deliveryBlock || '').trim(),
      quickToken: token,
    });
  }

  rows.sort((a, b) => b.ageDays - a.ageDays || b.unplannedBags - a.unplannedBags);

  const routeBreakdown = Array.from(routeAgg.entries())
    .map(([route, v]) => ({ route, ...v }))
    .sort((a, b) => b.bags - a.bags);

  return {
    rows,
    totalStaleLines: rows.length,
    totalStaleBags,
    totalStaleMt,
    readyToClearLines,
    readyToClearBags,
    readyTokensForQuickInput: Array.from(readyTokenSet).slice(0, 12),
    routeBreakdown,
  };
}

/* =========================================================
   5. 1-CLICK "BOSS / PLANT HEAD" EVENING SCORECARD
   ========================================================= */
export interface BossShortSkuPriority {
  materialCode: string;
  productDescription: string;
  deficitBags: number;
  readyAvailable: number;
  pendingDemandAll: number;
}

export interface BossEveningScorecard {
  dateIso: string;
  totalDemands: number;
  billedObdDemands: number;
  pendingObdDemands: number;
  holdPostponedDemands: number;
  plannedBags: number;
  plannedMt: number;
  billedBags: number;
  billedMt: number;
  totalFreightSpend: number;
  avgFreightPerMt: number;
  benchmarkDiffPct: number | null;
  deadFreightLeakRupees: number;
  deadFreightTruckCount: number;
  staleOrderLinesCount: number;
  staleBagsCount: number;
  criticalDetentionCount: number;
  topShortFgSkus: BossShortSkuPriority[];
  routeBreakdown: Array<{ route: string; trucks: number; bags: number; mt: number; freight: number }>;
  carryForwardTrucks: Array<{ demandId: string; vehicleNo: string; route: string; bags: number; reason: string }>;
}

export function buildBossEveningScorecard(params: {
  dateIso?: string;
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  demandMeta: Record<string, DemandLogisticsMeta>;
  fgStock?: FgStockItem[];
  openingFgStock?: FgStockItem[];
  productionReceipts?: FgProductionReceipt[];
  millPipeline?: MillPipelineBatch[];
  vehicleDirectory?: VehicleDirectoryEntry[];
  routeRateCards?: RouteFreightRateCard[];
  materialSlocs?: Record<string, string>;
  fgDeductionMode?: FgDeductionMode;
  fgBaselineAt?: string;
  defaultBagWeightKg?: number;
}): BossEveningScorecard {
  const {
    dateIso = localDateIso(),
    cleanedData,
    archive,
    demandMeta,
    fgStock = [],
    openingFgStock,
    productionReceipts = [],
    millPipeline = [],
    vehicleDirectory = [],
    routeRateCards = [],
    materialSlocs = {},
    fgDeductionMode = 'UNPUNCHED',
    fgBaselineAt = '',
    defaultBagWeightKg = 50,
  } = params;

  const grouped = new Map<
    string,
    {
      demandId: string;
      vehicleNo: string;
      route: string;
      bags: number;
      kg: number;
      hasObd: boolean;
      isDeducted: boolean;
    }
  >();

  for (const rec of archive) {
    const dIso = normalizeDateIso(rec.dateTime) || localDateIso();
    if (dIso !== dateIso) continue;
    const did = (rec.demandId || '').trim();
    if (!did) continue;
    const qty = Math.max(0, Number(rec.qty) || 0);
    if (qty <= 0) continue;
    const { kg: uKg } = parseUnitWeightKg(rec.productDescription || '', defaultBagWeightKg);
    const rt = (rec.route || '').trim().toUpperCase() || 'ALL';
    const g = grouped.get(did);
    if (g) {
      g.bags += qty;
      g.kg += qty * uKg;
      if ((rec.sapObdNo || '').trim()) g.hasObd = true;
      if (isArchiveDeducted(rec)) g.isDeducted = true;
    } else {
      grouped.set(did, {
        demandId: did,
        vehicleNo: (rec.vehicleNo || '').trim().toUpperCase(),
        route: rt,
        bags: qty,
        kg: qty * uKg,
        hasObd: Boolean((rec.sapObdNo || '').trim()),
        isDeducted: isArchiveDeducted(rec),
      });
    }
  }

  let billedObdDemands = 0;
  let pendingObdDemands = 0;
  let holdPostponedDemands = 0;
  let plannedBags = 0;
  let plannedKg = 0;
  let billedBags = 0;
  let billedKg = 0;
  let totalFreightSpend = 0;
  let benchTotal = 0;
  let actualForBench = 0;

  const routeMap = new Map<string, { trucks: number; bags: number; mt: number; freight: number }>();
  const carryForwardTrucks: BossEveningScorecard['carryForwardTrucks'] = [];

  grouped.forEach((g) => {
    const meta = getDemandMetaEntry(demandMeta, g.demandId);
    const mt = g.kg / 1000;
    const isHold =
      meta?.carryForwardStatus === 'POSTPONED_HOLD' ||
      meta?.carryForwardStatus === 'CARRY_FORWARD' ||
      g.vehicleNo.startsWith('HOLD');

    if (isHold) {
      holdPostponedDemands += 1;
      carryForwardTrucks.push({
        demandId: g.demandId,
        vehicleNo: g.vehicleNo,
        route: g.route,
        bags: g.bags,
        reason: meta?.carryForwardReason || 'Postponed / Hold',
      });
    }

    if (g.hasObd) {
      billedObdDemands += 1;
      billedBags += g.bags;
      billedKg += g.kg;
    } else if (!isHold) {
      pendingObdDemands += 1;
    }

    plannedBags += g.bags;
    plannedKg += g.kg;

    const freight = Math.max(0, Number(meta?.freightAmount) || 0);
    totalFreightSpend += freight;
    if (freight > 0 && routeRateCards.length > 0) {
      const rateEval = evaluateRouteFreightRate(g.route, freight, g.bags, mt, routeRateCards);
      if (rateEval.benchmarkFreight > 0) {
        benchTotal += rateEval.benchmarkFreight;
        actualForBench += freight;
      }
    }

    const rEntry = routeMap.get(g.route) || { trucks: 0, bags: 0, mt: 0, freight: 0 };
    rEntry.trucks += 1;
    rEntry.bags += g.bags;
    rEntry.mt += mt;
    rEntry.freight += freight;
    routeMap.set(g.route, rEntry);
  });

  const plannedMt = plannedKg / 1000;
  const billedMt = billedKg / 1000;
  const avgFreightPerMt = plannedMt > 0 && totalFreightSpend > 0 ? Math.round(totalFreightSpend / plannedMt) : 0;
  const benchmarkDiffPct =
    benchTotal > 0 ? Math.round(((actualForBench - benchTotal) / benchTotal) * 100) : null;

  const deadFreight = buildDeadFreightAuditReport({
    archive,
    demandMeta,
    vehicleDirectory,
    defaultBagWeightKg,
    dateRange: 'ALL',
    thresholdPct: 85,
  });
  const todaysDeadFreight = deadFreight.rows.filter(
    (r) => r.dateIso === dateIso && (r.leakLevel === 'SEVERE' || r.leakLevel === 'MODERATE')
  );

  const tatReport = buildTruckTatDetentionReport({
    archive,
    demandMeta,
    vehicleDirectory,
    materialSlocs,
    defaultBagWeightKg,
    dateFilter: 'ALL',
  });
  const criticalDetentionForDate = tatReport.rows.filter(
    (r) => r.dateIso === dateIso && r.tatBand === 'CRITICAL'
  ).length;

  const staleReport = buildStaleOrderRiskRadar({
    cleanedData,
    archive,
    fgStock,
    openingFgStock,
    productionReceipts,
    millPipeline,
    fgDeductionMode,
    fgBaselineAt,
    materialSlocs,
    defaultBagWeightKg,
    minAgeDays: 3,
  });

  const hasFgMaster = fgStock.length > 0 || (openingFgStock || []).length > 0;
  let topShortFgSkus: BossShortSkuPriority[] = [];
  if (hasFgMaster) {
    const fgRows = buildLiveFgBalanceRows({
      cleanedData,
      archive,
      openingFgStock: openingFgStock || fgStock,
      productionReceipts,
      millPipeline,
      fgDeductionMode,
      fgBaselineAt,
      materialSlocs,
    });
    topShortFgSkus = fgRows
      .filter((r) => r.deficitNow > 0)
      .sort((a, b) => b.deficitNow - a.deficitNow)
      .slice(0, 6)
      .map((r) => ({
        materialCode: r.materialCode,
        productDescription: r.productDescription,
        deficitBags: r.deficitNow,
        readyAvailable: r.readyAvailable,
        pendingDemandAll: r.pendingDemandAll,
      }));
  }

  return {
    dateIso,
    totalDemands: grouped.size,
    billedObdDemands,
    pendingObdDemands,
    holdPostponedDemands,
    plannedBags,
    plannedMt,
    billedBags,
    billedMt,
    totalFreightSpend,
    avgFreightPerMt,
    benchmarkDiffPct,
    deadFreightLeakRupees: todaysDeadFreight.reduce((s, r) => s + r.estimatedWasteRupees, 0),
    deadFreightTruckCount: todaysDeadFreight.length,
    staleOrderLinesCount: staleReport.totalStaleLines,
    staleBagsCount: staleReport.totalStaleBags,
    criticalDetentionCount: criticalDetentionForDate,
    topShortFgSkus,
    routeBreakdown: Array.from(routeMap.entries())
      .map(([route, v]) => ({ route, ...v }))
      .sort((a, b) => b.mt - a.mt),
    carryForwardTrucks,
  };
}

export function formatBossEveningWhatsAppText(
  card: BossEveningScorecard,
  branding?: WorkspaceBrandingConfig
): string {
  const firm = (branding?.companyLegalName || '').trim() || getDisplayBrandName(branding);
  const lines: string[] = [
    `*${firm.toUpperCase()} — EVENING DISPATCH SCORECARD*`,
    `Date: ${formatDisplayDate(card.dateIso)}`,
    '----------------------------------',
    `Trucks Planned: *${card.totalDemands}* (Billed OBD: ${card.billedObdDemands} | Pending: ${card.pendingObdDemands}${
      card.holdPostponedDemands > 0 ? ` | Hold: ${card.holdPostponedDemands}` : ''
    })`,
    `Total Load: *${card.plannedBags.toLocaleString('en-IN')} Bags (${card.plannedMt.toFixed(2)} MT)*`,
    `Billed (VL06O): *${card.billedBags.toLocaleString('en-IN')} Bags (${card.billedMt.toFixed(2)} MT)*`,
    card.totalFreightSpend > 0
      ? `Freight Spend: *₹${card.totalFreightSpend.toLocaleString('en-IN')}* (Avg ₹${card.avgFreightPerMt}/MT${
          card.benchmarkDiffPct !== null
            ? ` · ${card.benchmarkDiffPct > 0 ? `+${card.benchmarkDiffPct}%` : `${card.benchmarkDiffPct}%`} vs Card`
            : ''
        })`
      : 'Freight Spend: Not Recorded',
  ];

  if (card.deadFreightTruckCount > 0 || card.criticalDetentionCount > 0 || card.staleOrderLinesCount > 0) {
    lines.push('----------------------------------');
    lines.push('*Operational Alerts:*');
    if (card.deadFreightTruckCount > 0) {
      lines.push(
        `• Under-Load Trucks: ${card.deadFreightTruckCount} (Est. Dead-Freight ~₹${card.deadFreightLeakRupees.toLocaleString('en-IN')})`
      );
    }
    if (card.criticalDetentionCount > 0) {
      lines.push(`• Slow / Detention Trucks (>3h): ${card.criticalDetentionCount}`);
    }
    if (card.staleOrderLinesCount > 0) {
      lines.push(
        `• Stale Pending Orders (3+ Days): ${card.staleOrderLinesCount} lines (${card.staleBagsCount.toLocaleString('en-IN')} Bags)`
      );
    }
  }

  if (card.topShortFgSkus.length > 0) {
    lines.push('----------------------------------');
    lines.push('*Tomorrow Mill Packing Priority (Short FG):*');
    card.topShortFgSkus.slice(0, 5).forEach((sk, idx) => {
      lines.push(`${idx + 1}. ${sk.productDescription} — Short *${sk.deficitBags}* Bags (FG ${sk.readyAvailable})`);
    });
  }

  if (card.routeBreakdown.length > 0) {
    lines.push('----------------------------------');
    lines.push('*Route Dispatch Split:*');
    card.routeBreakdown.slice(0, 6).forEach((rt) => {
      lines.push(`• ${rt.route}: ${rt.trucks} Truck | ${rt.bags}b (${rt.mt.toFixed(1)} MT)`);
    });
  }

  return lines.join('\n');
}

function toPdfAscii(input: string): string {
  return String(input || '')
    .replace(/[\u2014\u2013]/g, '-')
    .replace(/\u2192/g, '->')
    .replace(/\u20B9/g, 'Rs.')
    .replace(/\u2022/g, '*')
    .replace(/\u2026/g, '...')
    .replace(/[^\x20-\x7E\n\r]/g, '');
}

export function downloadBossScorecardPdf(
  card: BossEveningScorecard,
  branding?: WorkspaceBrandingConfig
): void {
  const doc = new jsPDF({
    orientation: 'portrait',
    unit: 'mm',
    format: 'a4',
    compress: true,
  });
  const pageW = doc.internal.pageSize.getWidth();
  const margin = 12;
  const contentW = pageW - margin * 2;

  const firm = toPdfAscii(
    (branding?.companyLegalName || '').trim() || getDisplayBrandName(branding)
  );
  const dateLbl = toPdfAscii(formatDisplayDate(card.dateIso));

  // Header Banner
  doc.setFillColor(15, 23, 42);
  doc.rect(margin, 10, contentW, 18, 'F');
  doc.setTextColor(255, 255, 255);
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(13);
  doc.text(`${firm} — EVENING DISPATCH SCORECARD`, margin + 4, 18);
  doc.setFont('helvetica', 'normal');
  doc.setFontSize(8.5);
  doc.text(`Report Date: ${dateLbl} | Executive Summary`, margin + 4, 24);

  // 4-Column KPI Grid
  let y = 33;
  const boxW = (contentW - 9) / 4;
  const kpis = [
    {
      label: 'TRUCKS PLANNED',
      val: `${card.totalDemands}`,
      sub: `${card.billedObdDemands} OBD / ${card.pendingObdDemands} Open`,
    },
    {
      label: 'TOTAL TONNAGE',
      val: `${card.plannedMt.toFixed(2)} MT`,
      sub: `${card.plannedBags.toLocaleString('en-IN')} Bags`,
    },
    {
      label: 'BILLED (VL06O)',
      val: `${card.billedMt.toFixed(2)} MT`,
      sub: `${card.billedBags.toLocaleString('en-IN')} Bags`,
    },
    {
      label: 'FREIGHT SPEND',
      val: `Rs.${card.totalFreightSpend.toLocaleString('en-IN')}`,
      sub: card.avgFreightPerMt > 0 ? `Avg Rs.${card.avgFreightPerMt}/MT` : 'Not Entered',
    },
  ];

  kpis.forEach((k, idx) => {
    const bx = margin + idx * (boxW + 3);
    doc.setFillColor(248, 250, 252);
    doc.setDrawColor(203, 213, 225);
    doc.rect(bx, y, boxW, 19, 'FD');
    doc.setTextColor(71, 85, 105);
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(7);
    doc.text(k.label, bx + 3, y + 5.5);
    doc.setTextColor(15, 23, 42);
    doc.setFontSize(11);
    doc.text(toPdfAscii(k.val), bx + 3, y + 12);
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(7.2);
    doc.setTextColor(100, 116, 139);
    doc.text(toPdfAscii(k.sub), bx + 3, y + 16.5);
  });

  // Alert Strip
  y += 24;
  doc.setFillColor(255, 251, 235);
  doc.setDrawColor(217, 119, 6);
  doc.rect(margin, y, contentW, 12, 'FD');
  doc.setTextColor(120, 53, 15);
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(8.2);
  doc.text(
    toPdfAscii(
      `RISK RADAR: Under-Load Trucks: ${card.deadFreightTruckCount} (~Rs.${card.deadFreightLeakRupees.toLocaleString('en-IN')} waste)  |  Slow/Detention (>3h): ${card.criticalDetentionCount}  |  Stale SOs (3+d): ${card.staleOrderLinesCount} (${card.staleBagsCount}b)`
    ),
    margin + 3,
    y + 7.4
  );

  // Section 1: Route Breakdown
  y += 18;
  doc.setTextColor(15, 23, 42);
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(9.5);
  doc.text('Route-Wise Dispatch Performance', margin, y);
  y += 3;

  doc.setFillColor(241, 245, 249);
  doc.setDrawColor(148, 163, 184);
  doc.rect(margin, y, contentW, 6.5, 'FD');
  doc.setFontSize(7.8);
  doc.text('Route', margin + 3, y + 4.4);
  doc.text('Trucks', margin + 88, y + 4.4, { align: 'right' });
  doc.text('Bags', margin + 118, y + 4.4, { align: 'right' });
  doc.text('Load (MT)', margin + 148, y + 4.4, { align: 'right' });
  doc.text('Freight (Rs.)', margin + contentW - 3, y + 4.4, { align: 'right' });
  y += 6.5;

  doc.setFont('helvetica', 'normal');
  const routeRows = card.routeBreakdown.slice(0, 10);
  if (routeRows.length === 0) {
    doc.rect(margin, y, contentW, 7);
    doc.setTextColor(100, 116, 139);
    doc.text('No demands recorded for selected date.', margin + 3, y + 4.6);
    y += 7;
  } else {
    routeRows.forEach((rt) => {
      doc.setDrawColor(226, 232, 240);
      doc.rect(margin, y, contentW, 6.2);
      doc.setTextColor(15, 23, 42);
      doc.text(toPdfAscii(rt.route), margin + 3, y + 4.2);
      doc.text(String(rt.trucks), margin + 88, y + 4.2, { align: 'right' });
      doc.text(rt.bags.toLocaleString('en-IN'), margin + 118, y + 4.2, { align: 'right' });
      doc.text(rt.mt.toFixed(2), margin + 148, y + 4.2, { align: 'right' });
      doc.text(
        rt.freight > 0 ? rt.freight.toLocaleString('en-IN') : '-',
        margin + contentW - 3,
        y + 4.2,
        { align: 'right' }
      );
      y += 6.2;
    });
  }

  // Section 2: Tomorrow Production Priority (Short FG SKUs)
  y += 8;
  doc.setTextColor(15, 23, 42);
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(9.5);
  doc.text('Tomorrow Mill Packing Priority (Top Short FG SKUs)', margin, y);
  y += 3;

  doc.setFillColor(241, 245, 249);
  doc.setDrawColor(148, 163, 184);
  doc.rect(margin, y, contentW, 6.5, 'FD');
  doc.setFontSize(7.8);
  doc.text('Material / Product Description', margin + 3, y + 4.4);
  doc.text('FG Ready', margin + 125, y + 4.4, { align: 'right' });
  doc.text('Total Pending', margin + 155, y + 4.4, { align: 'right' });
  doc.text('Net Short', margin + contentW - 3, y + 4.4, { align: 'right' });
  y += 6.5;

  doc.setFont('helvetica', 'normal');
  if (card.topShortFgSkus.length === 0) {
    doc.rect(margin, y, contentW, 7);
    doc.setTextColor(100, 116, 139);
    doc.text('All active SKUs covered by available FG stock (or FG Master not loaded).', margin + 3, y + 4.6);
    y += 7;
  } else {
    card.topShortFgSkus.forEach((sk) => {
      doc.setDrawColor(226, 232, 240);
      doc.rect(margin, y, contentW, 6.2);
      doc.setTextColor(15, 23, 42);
      doc.text(
        toPdfAscii(`${sk.productDescription} (${sk.materialCode})`).slice(0, 58),
        margin + 3,
        y + 4.2
      );
      doc.text(String(sk.readyAvailable), margin + 125, y + 4.2, { align: 'right' });
      doc.text(String(sk.pendingDemandAll), margin + 155, y + 4.2, { align: 'right' });
      doc.setTextColor(185, 28, 28);
      doc.setFont('helvetica', 'bold');
      doc.text(`-${sk.deficitBags}b`, margin + contentW - 3, y + 4.2, { align: 'right' });
      doc.setFont('helvetica', 'normal');
      y += 6.2;
    });
  }

  // Carry-Forward Backlog (if any)
  if (card.carryForwardTrucks.length > 0 && y < 255) {
    y += 8;
    doc.setTextColor(15, 23, 42);
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(9.5);
    doc.text('Hold / Carry-Forward Backlog for Tomorrow', margin, y);
    y += 4;
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(7.8);
    card.carryForwardTrucks.slice(0, 6).forEach((cf) => {
      doc.text(
        toPdfAscii(`* ${cf.demandId} | ${cf.vehicleNo} | ${cf.route} | ${cf.bags} Bags — ${cf.reason}`),
        margin + 2,
        y
      );
      y += 5;
    });
  }

  doc.save(`Boss_Evening_Scorecard_${card.dateIso}.pdf`);
}
