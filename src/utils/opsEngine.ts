import {
  AdjacentRoutePair,
  AgencyRule,
  ArchiveRecord,
  CleanedOrderRow,
  CustomDemandFieldDef,
  DailyPlanVsBillingDemandRow,
  DailyPlanVsBillingReport,
  DailyPlanVsBillingSkuRow,
  DailyPlanVsBillingVariantShortItem,
  DealerAnomalyItem,
  DemandLogisticsMeta,
  DemandMatrixData,
  DispatchActivityEntry,
  DispatchChannel,
  DockStageId,
  FgDeductionMode,
  FgDiffChangeItem,
  FgDiffSummary,
  FgProductionReceipt,
  FgStockItem,
  FreightSettlementRow,
  GateQueueEntry,
  LiveFgBalanceRow,
  MillPipelineBatch,
  MonthlyMisPartyRow,
  MonthlyMisReport,
  MonthlyMisRouteRow,
  MonthlyMisTransporterRow,
  MultiTruckPackPlan,
  PartialMaterialRow,
  PendingDiffChangeItem,
  PendingDiffSummary,
  PendingOrderBaselineItem,
  ReverseLoadingStop,
  RoutePlanLine,
  RouteStarvationRow,
  SapBillingDemandMatch,
  SapBillingExcelLine,
  SapBillingQtyMismatch,
  SapBillingReconcileResult,
  SapPunchLine,
  SkuSubstituteRule,
  TruckDowngradePreview,
  TruckSplitCostComparison,
  VariantShortageInfo,
  VehicleDirectoryEntry,
  WorkspaceOpsConfig,
} from '../types/demand';
import {
  buildCommittedFgBySku,
  buildFgStockMaps,
  buildOrderPlanKey,
  buildPlannedQtyMap,
  computeDateDiffDays,
  computeRoutePlanAllocation,
  extractAgency,
  formatDisplayDate,
  formatDisplayDateTime,
  getDemandMetaEntry,
  localDateIso,
  matchesPartyToken,
  normalizeDateIso,
  normalizeSkuKey,
  parseFlexibleDateTimeMs,
  parseUnitWeightKg,
  routeMatches,
} from './demandEngine';
import {
  createEmptyCustomBuilderConfig,
  normalizeCustomBuilderConfig,
} from './customBuilderEngine';

export const DEFAULT_WORKSPACE_OPS_CONFIG: WorkspaceOpsConfig = {
  productionReceipts: [],
  millPipeline: [],
  agencyRules: {},
  vehicleDirectory: [],
  skuSubstitutes: [],
  materialSlocs: {},
  adjacentRoutePairs: [],
  milkRunTemplates: [],
  activityLog: [],
  gateQueue: [],
  partyRouteMaster: [],
  supervisorPin: '',
  fgBaselineAt: '',
  billingSkuRates: {},
  partyBillingDetails: {},
  customBuilder: createEmptyCustomBuilderConfig(),
};

export function createEmptyWorkspaceOpsConfig(): WorkspaceOpsConfig {
  return {
    productionReceipts: [],
    millPipeline: [],
    agencyRules: {},
    vehicleDirectory: [],
    skuSubstitutes: [],
    materialSlocs: {},
    adjacentRoutePairs: [],
    milkRunTemplates: [],
    activityLog: [],
    gateQueue: [],
    partyRouteMaster: [],
    supervisorPin: '',
    fgBaselineAt: '',
    billingSkuRates: {},
    partyBillingDetails: {},
    customBuilder: createEmptyCustomBuilderConfig(),
  };
}

export function todayDateIso(): string {
  return localDateIso();
}

/* =========================================================
   1. LIVE FG OPENING + DAYTIME PRODUCTION + MILL PIPELINE
   ========================================================= */

/**
 * Combines Morning Opening FG Stock (`fgStock`) + Daytime Production Receipts (`productionReceipts`)
 * into an effective live physical stock list so Quick Input, Route Planner, and Demand View
 * always see up-to-the-minute physical stock even across multiple Pending Order uploads.
 */
export function buildEffectiveFgStock(
  openingFgStock: FgStockItem[],
  productionReceipts: FgProductionReceipt[]
): FgStockItem[] {
  const map = new Map<string, FgStockItem>();

  for (const item of openingFgStock) {
    const norm = normalizeSkuKey(item.materialCode);
    if (!norm) continue;
    const prev = map.get(norm);
    if (!prev) {
      map.set(norm, { ...item });
    } else {
      prev.stockQty += Number(item.stockQty) || 0;
      if (item.updatedAt && (!prev.updatedAt || item.updatedAt > prev.updatedAt)) {
        prev.updatedAt = item.updatedAt;
      }
    }
  }

  for (const rec of productionReceipts) {
    const qty = Math.max(0, Number(rec.producedQty) || 0);
    if (qty <= 0) continue;
    const norm = normalizeSkuKey(rec.materialCode);
    if (!norm) continue;
    const existing = map.get(norm);
    if (existing) {
      existing.stockQty += qty;
      // Preserve opening FG snapshot timestamp; only keep earliest receipt time for prod-only SKUs
      if (
        existing.id.startsWith('prod_live_') &&
        rec.createdAt &&
        (!existing.updatedAt || rec.createdAt < existing.updatedAt)
      ) {
        existing.updatedAt = rec.createdAt;
      }
    } else {
      map.set(norm, {
        id: `prod_live_${norm}`,
        materialCode: rec.materialCode.trim().toUpperCase(),
        productDescription: (rec.productDescription || rec.materialCode).trim(),
        stockQty: qty,
        batchOrLocation: rec.millLine || 'MILL-PROD',
        updatedAt: rec.createdAt,
      });
    }
  }

  return Array.from(map.values());
}

export function enrichVariantShortagesWithPipeline(params: {
  variants: VariantShortageInfo[];
  openingFgStock: FgStockItem[];
  productionReceipts: FgProductionReceipt[];
  millPipeline: MillPipelineBatch[];
}): VariantShortageInfo[] {
  const { byNormalizedCode: openingMap, hasFgMaster } = buildFgStockMaps(params.openingFgStock);
  const prodByNorm = new Map<string, number>();
  for (const rec of params.productionReceipts) {
    const norm = normalizeSkuKey(rec.materialCode);
    if (!norm) continue;
    prodByNorm.set(norm, (prodByNorm.get(norm) || 0) + Math.max(0, Number(rec.producedQty) || 0));
  }

  const pipeByNorm = new Map<string, { qty: number; nextEta: string }>();
  for (const b of params.millPipeline) {
    if (b.status === 'CANCELLED' || b.status === 'READY') continue;
    const rem = Math.max(0, (Number(b.expectedQty) || 0) - (Number(b.receivedQty) || 0));
    if (rem <= 0) continue;
    const norm = normalizeSkuKey(b.materialCode);
    if (!norm) continue;
    const prev = pipeByNorm.get(norm);
    if (!prev) {
      pipeByNorm.set(norm, { qty: rem, nextEta: b.etaTime || '' });
    } else {
      prev.qty += rem;
      if (!prev.nextEta && b.etaTime) prev.nextEta = b.etaTime;
    }
  }

  return params.variants.map((v) => {
    const norm = normalizeSkuKey(v.materialCode);
    const openingQty = hasFgMaster ? openingMap.get(norm) ?? 0 : null;
    const prodToday = prodByNorm.get(norm) || 0;
    const pipe = pipeByNorm.get(norm);
    const pipeQty = pipe?.qty || 0;
    const coveredByPipeline = v.isShort ? Math.min(v.shortageQty, pipeQty) : 0;
    const trueNetDeficit = v.isShort ? Math.max(0, v.shortageQty - pipeQty) : 0;

    return {
      ...v,
      fgOpeningStock: openingQty,
      fgProducedToday: prodToday,
      pipelineQty: pipeQty,
      pipelineNextEta: pipe?.nextEta || '',
      coveredByPipelineQty: coveredByPipeline,
      trueNetDeficitQty: trueNetDeficit,
    };
  });
}

export function buildLiveFgBalanceRows(params: {
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  openingFgStock: FgStockItem[];
  productionReceipts: FgProductionReceipt[];
  millPipeline: MillPipelineBatch[];
  fgDeductionMode: FgDeductionMode;
  fgBaselineAt?: string;
  materialSlocs: Record<string, string>;
  currentMatrix?: DemandMatrixData | null;
}): LiveFgBalanceRow[] {
  const { byNormalizedCode: openingMap } = buildFgStockMaps(params.openingFgStock);
  const effectiveFg = buildEffectiveFgStock(params.openingFgStock, params.productionReceipts);
  const committedMap = buildCommittedFgBySku(params.archive, params.fgDeductionMode, undefined, {
    fgStock: effectiveFg,
    fgBaselineAt: params.fgBaselineAt,
  });
  const excludeCurrentIds: string | Set<string> | undefined = params.currentMatrix
    ? params.currentMatrix.isMultiDemand
      ? new Set(
          params.currentMatrix.rows
            .map((r) => (r.demandId || '').trim().toUpperCase())
            .filter(Boolean)
        )
      : params.currentMatrix.demandId
    : undefined;
  const hasExcludedIds =
    typeof excludeCurrentIds === 'string'
      ? Boolean(excludeCurrentIds.trim())
      : Boolean(excludeCurrentIds && excludeCurrentIds.size > 0);
  const otherCommittedMap = hasExcludedIds
    ? buildCommittedFgBySku(params.archive, params.fgDeductionMode, excludeCurrentIds, {
        fgStock: effectiveFg,
        fgBaselineAt: params.fgBaselineAt,
      })
    : committedMap;

  const metaByNorm = new Map<string, { code: string; desc: string }>();
  const pendingByNorm = new Map<string, number>();
  const currentDemandByNorm = new Map<string, number>();

  for (const fg of effectiveFg) {
    const norm = normalizeSkuKey(fg.materialCode);
    if (norm && !metaByNorm.has(norm)) {
      metaByNorm.set(norm, { code: fg.materialCode, desc: fg.productDescription });
    }
  }
  for (const row of params.cleanedData) {
    const q = Number(row.openQuantity) || 0;
    const norm = normalizeSkuKey(row.productCode);
    if (!norm) continue;
    if (!metaByNorm.has(norm)) {
      metaByNorm.set(norm, {
        code: row.productCode,
        desc: row.productDescription || row.productCode,
      });
    }
    if (q > 0) {
      pendingByNorm.set(norm, (pendingByNorm.get(norm) || 0) + q);
    }
  }

  if (params.currentMatrix && params.currentMatrix.rows.length > 0) {
    for (const prod of params.currentMatrix.products) {
      let sum = 0;
      for (const row of params.currentMatrix.rows) {
        sum += Number(row.quantities[prod.key]) || 0;
      }
      if (sum <= 0) continue;
      const norm = normalizeSkuKey(prod.materialCode);
      if (!norm) continue;
      if (!metaByNorm.has(norm)) {
        metaByNorm.set(norm, {
          code: prod.materialCode,
          desc: prod.productDescription || prod.materialCode,
        });
      }
      currentDemandByNorm.set(norm, (currentDemandByNorm.get(norm) || 0) + sum);
    }
  }

  const prodByNorm = new Map<string, number>();
  for (const rec of params.productionReceipts) {
    const norm = normalizeSkuKey(rec.materialCode);
    if (!norm) continue;
    if (!metaByNorm.has(norm)) {
      metaByNorm.set(norm, {
        code: rec.materialCode,
        desc: rec.productDescription || rec.materialCode,
      });
    }
    prodByNorm.set(norm, (prodByNorm.get(norm) || 0) + Math.max(0, Number(rec.producedQty) || 0));
  }

  const pipeByNorm = new Map<string, { qty: number; eta: string }>();
  for (const b of params.millPipeline) {
    if (b.status === 'CANCELLED' || b.status === 'READY') continue;
    const rem = Math.max(0, (Number(b.expectedQty) || 0) - (Number(b.receivedQty) || 0));
    if (rem <= 0) continue;
    const norm = normalizeSkuKey(b.materialCode);
    if (!norm) continue;
    if (!metaByNorm.has(norm)) {
      metaByNorm.set(norm, {
        code: b.materialCode,
        desc: b.productDescription || b.materialCode,
      });
    }
    const prev = pipeByNorm.get(norm);
    if (!prev) {
      pipeByNorm.set(norm, { qty: rem, eta: b.etaTime || '' });
    } else {
      prev.qty += rem;
      if (!prev.eta && b.etaTime) prev.eta = b.etaTime;
    }
  }

  // Determine whether currentMatrix is ALREADY accounted for inside fresh FG snapshot or SAP Punched
  const curMatrixMs = params.currentMatrix
    ? parseFlexibleDateTimeMs(params.currentMatrix.dateTime)
    : null;
  const globalBaselineMs = parseFlexibleDateTimeMs(params.fgBaselineAt);
  const skuCutoffMs = new Map<string, number>();
  for (const item of effectiveFg) {
    const norm = normalizeSkuKey(item.materialCode || '');
    if (!norm) continue;
    const itemMs = parseFlexibleDateTimeMs(item.updatedAt);
    if (itemMs !== null) {
      const prev = skuCutoffMs.get(norm);
      if (prev === undefined || itemMs > prev) {
        skuCutoffMs.set(norm, itemMs);
      }
    }
  }
  let currentMatrixIsPunched = false;
  if (params.currentMatrix && !params.currentMatrix.isMultiDemand) {
    const curIdUp = params.currentMatrix.demandId.trim().toUpperCase();
    currentMatrixIsPunched = params.archive.some(
      (r) =>
        r.demandId.trim().toUpperCase() === curIdUp &&
        (Boolean((r.sapObdNo || '').trim()) ||
          (r.status || '').trim().toUpperCase().includes('PUNCHED'))
    );
  }

  const rows: LiveFgBalanceRow[] = [];
  const slocMap = params.materialSlocs || {};
  metaByNorm.forEach((meta, norm) => {
    const opening = openingMap.get(norm) || 0;
    const producedToday = prodByNorm.get(norm) || 0;
    const livePhysical = opening + producedToday;
    const committed = committedMap.get(norm) || 0;
    const otherCommitted = otherCommittedMap.get(norm) || 0;
    const currentDemandQty = currentDemandByNorm.get(norm) || 0;

    const itemCutoff = skuCutoffMs.get(norm);
    const effectiveCutoffMs =
      globalBaselineMs !== null && itemCutoff !== undefined
        ? Math.max(globalBaselineMs, itemCutoff)
        : itemCutoff !== undefined
        ? itemCutoff
        : globalBaselineMs;
    const isCurrentPreBaseline =
      effectiveCutoffMs !== null && curMatrixMs !== null && curMatrixMs < effectiveCutoffMs;
    const isExcludedByMode =
      params.fgDeductionMode === 'NONE' ||
      (params.fgDeductionMode === 'UNPUNCHED' && currentMatrixIsPunched);
    const activeCurDemandQty =
      isCurrentPreBaseline || isExcludedByMode ? 0 : currentDemandQty;

    const availForCurrentDemand = Math.max(0, livePhysical - otherCommitted);
    const readyAvailable =
      activeCurDemandQty > 0
        ? Math.max(0, availForCurrentDemand - activeCurDemandQty)
        : Math.max(0, livePhysical - committed);
    const balanceAfterCurrentDemand =
      activeCurDemandQty > 0 ? availForCurrentDemand - activeCurDemandQty : readyAvailable;
    const currentDemandShortQty =
      activeCurDemandQty > 0 ? Math.max(0, activeCurDemandQty - availForCurrentDemand) : 0;
    const pendingAll = pendingByNorm.get(norm) || 0;
    const pipe = pipeByNorm.get(norm);
    const pipelineExpected = pipe?.qty || 0;
    const projectedAfterPipeline = readyAvailable + pipelineExpected;
    const deficitNow = Math.max(0, pendingAll - readyAvailable);
    const deficitAfterPipeline = Math.max(0, pendingAll - projectedAfterPipeline);
    const sloc =
      slocMap[meta.code.toUpperCase()] ||
      slocMap[norm] ||
      'FG01';

    rows.push({
      materialCode: meta.code,
      productDescription: meta.desc,
      sloc,
      openingStock: opening,
      producedToday,
      livePhysicalStock: livePhysical,
      committedQty: committed,
      otherCommittedQty: otherCommitted,
      currentDemandQty,
      availForCurrentDemand,
      balanceAfterCurrentDemand,
      currentDemandShortQty,
      readyAvailable,
      pendingDemandAll: pendingAll,
      pipelineExpected,
      pipelineNextEta: pipe?.eta || '',
      projectedAfterPipeline,
      deficitNow,
      deficitAfterPipeline,
    });
  });

  return rows.sort(
    (a, b) =>
      b.currentDemandShortQty - a.currentDemandShortQty ||
      (b.currentDemandQty > 0 ? 1 : 0) - (a.currentDemandQty > 0 ? 1 : 0) ||
      b.currentDemandQty - a.currentDemandQty ||
      b.deficitNow - a.deficitNow ||
      b.pipelineExpected - a.pipelineExpected ||
      b.pendingDemandAll - a.pendingDemandAll
  );
}

export function findStockSubstitutes(params: {
  shortMaterialCode: string;
  shortDescription: string;
  liveBalances: LiveFgBalanceRow[];
  manualRules: SkuSubstituteRule[];
}): Array<{
  materialCode: string;
  productDescription: string;
  readyAvailable: number;
  pipelineExpected: number;
  reason: string;
}> {
  const normShort = normalizeSkuKey(params.shortMaterialCode);
  const out: Array<{
    materialCode: string;
    productDescription: string;
    readyAvailable: number;
    pipelineExpected: number;
    reason: string;
  }> = [];
  const seen = new Set<string>([normShort]);

  const balMap = new Map(params.liveBalances.map((b) => [normalizeSkuKey(b.materialCode), b]));

  // 1. Explicit manual substitute rules
  for (const rule of params.manualRules) {
    if (normalizeSkuKey(rule.materialCode) !== normShort) continue;
    const altNorm = normalizeSkuKey(rule.altMaterialCode);
    if (!altNorm || seen.has(altNorm)) continue;
    seen.add(altNorm);
    const bal = balMap.get(altNorm);
    out.push({
      materialCode: rule.altMaterialCode,
      productDescription: bal?.productDescription || rule.altDescription || rule.altMaterialCode,
      readyAvailable: bal?.readyAvailable || 0,
      pipelineExpected: bal?.pipelineExpected || 0,
      reason: rule.note || 'Configured Substitute Rule',
    });
  }

  // 2. Smart keyword match on remaining ready stock if < 3 suggestions
  const words = params.shortDescription
    .toUpperCase()
    .replace(/[^A-Z0-9\s]/g, ' ')
    .split(/\s+/)
    .filter((w) => w.length >= 3 && !['FEED', 'BAGS', 'BAG', '50KG', '25KG', 'KG'].includes(w));

  if (words.length > 0 && out.length < 3) {
    for (const bal of params.liveBalances) {
      if (out.length >= 3) break;
      const n = normalizeSkuKey(bal.materialCode);
      if (seen.has(n) || bal.readyAvailable <= 0) continue;
      const up = bal.productDescription.toUpperCase();
      if (words.some((w) => up.includes(w))) {
        seen.add(n);
        out.push({
          materialCode: bal.materialCode,
          productDescription: bal.productDescription,
          readyAvailable: bal.readyAvailable,
          pipelineExpected: bal.pipelineExpected,
          reason: 'Similar Variant in Stock',
        });
      }
    }
  }

  return out;
}

/* =========================================================
   2. PENDING ORDER UPLOAD DIFF REPORT
   ========================================================= */

export function buildPendingBaseline(rows: CleanedOrderRow[]): PendingOrderBaselineItem[] {
  const agg = new Map<string, PendingOrderBaselineItem>();
  for (const r of rows) {
    const qty = Number(r.openQuantity) || 0;
    const so = (r.salesOrder || '').trim().toUpperCase();
    const dr = (r.drCode || '').trim().toUpperCase();
    const mat = (r.productCode || '').trim().toUpperCase();
    const key = `${so}||${dr}||${mat}`;
    const prev = agg.get(key);
    if (!prev) {
      agg.set(key, {
        key,
        salesOrder: so,
        drCode: dr,
        partyName: r.partyName,
        route: r.route,
        materialCode: r.productCode,
        productDescription: r.productDescription,
        openQuantity: qty,
      });
    } else {
      prev.openQuantity += qty;
    }
  }
  return Array.from(agg.values());
}

export function computePendingDiff(
  prevBaseline: PendingOrderBaselineItem[],
  nextRows: CleanedOrderRow[],
  fileName: string
): PendingDiffSummary | null {
  if (!prevBaseline || prevBaseline.length === 0) return null;

  const prevMap = new Map<string, PendingOrderBaselineItem>();
  for (const item of prevBaseline) {
    prevMap.set(item.key, item);
  }
  const nextBaseline = buildPendingBaseline(nextRows);
  const nextMap = new Map<string, PendingOrderBaselineItem>();
  for (const item of nextBaseline) {
    nextMap.set(item.key, item);
  }

  const items: PendingDiffChangeItem[] = [];
  let addedCount = 0;
  let removedCount = 0;
  let changedCount = 0;
  let addedQty = 0;
  let removedQty = 0;
  let netDeltaQty = 0;

  nextMap.forEach((nextItem, key) => {
    const prevItem = prevMap.get(key);
    if (!prevItem) {
      addedCount += 1;
      addedQty += nextItem.openQuantity;
      netDeltaQty += nextItem.openQuantity;
      items.push({
        kind: 'ADDED',
        salesOrder: nextItem.salesOrder,
        drCode: nextItem.drCode,
        partyName: nextItem.partyName,
        route: nextItem.route,
        materialCode: nextItem.materialCode,
        productDescription: nextItem.productDescription,
        prevQty: 0,
        newQty: nextItem.openQuantity,
        deltaQty: nextItem.openQuantity,
      });
    } else if (nextItem.openQuantity !== prevItem.openQuantity) {
      changedCount += 1;
      const delta = nextItem.openQuantity - prevItem.openQuantity;
      netDeltaQty += delta;
      items.push({
        kind: delta > 0 ? 'INCREASED' : 'DECREASED',
        salesOrder: nextItem.salesOrder,
        drCode: nextItem.drCode,
        partyName: nextItem.partyName,
        route: nextItem.route,
        materialCode: nextItem.materialCode,
        productDescription: nextItem.productDescription,
        prevQty: prevItem.openQuantity,
        newQty: nextItem.openQuantity,
        deltaQty: delta,
      });
    }
  });

  prevMap.forEach((prevItem, key) => {
    if (!nextMap.has(key)) {
      removedCount += 1;
      removedQty += prevItem.openQuantity;
      netDeltaQty -= prevItem.openQuantity;
      items.push({
        kind: 'REMOVED',
        salesOrder: prevItem.salesOrder,
        drCode: prevItem.drCode,
        partyName: prevItem.partyName,
        route: prevItem.route,
        materialCode: prevItem.materialCode,
        productDescription: prevItem.productDescription,
        prevQty: prevItem.openQuantity,
        newQty: 0,
        deltaQty: -prevItem.openQuantity,
      });
    }
  });

  items.sort((a, b) => Math.abs(b.deltaQty) - Math.abs(a.deltaQty));

  return {
    comparedAtIso: new Date().toISOString(),
    fileName,
    addedCount,
    removedCount,
    changedCount,
    addedQty,
    removedQty,
    netDeltaQty,
    items,
  };
}

export function buildFgDiffSummary(params: {
  prevItems: FgStockItem[];
  nextItems: FgStockItem[];
  fileName: string;
  fileTimestampIso: string;
  skippedOtherPlantCount?: number;
  skippedOtherSlocCount?: number;
}): FgDiffSummary | null {
  const { prevItems, nextItems, fileName, fileTimestampIso } = params;
  if (!prevItems || prevItems.length === 0) return null;

  const prevMap = new Map<string, FgStockItem>();
  let prevTotalBags = 0;
  for (const item of prevItems) {
    const k = normalizeSkuKey(item.materialCode) || item.materialCode.trim().toUpperCase();
    const qty = Math.max(0, Number(item.stockQty) || 0);
    prevTotalBags += qty;
    const prev = prevMap.get(k);
    if (!prev) prevMap.set(k, { ...item, stockQty: qty });
    else prev.stockQty += qty;
  }

  const nextMap = new Map<string, FgStockItem>();
  let newTotalBags = 0;
  for (const item of nextItems) {
    const k = normalizeSkuKey(item.materialCode) || item.materialCode.trim().toUpperCase();
    const qty = Math.max(0, Number(item.stockQty) || 0);
    newTotalBags += qty;
    const prev = nextMap.get(k);
    if (!prev) nextMap.set(k, { ...item, stockQty: qty });
    else prev.stockQty += qty;
  }

  const items: FgDiffChangeItem[] = [];
  let addedSkuCount = 0;
  let removedSkuCount = 0;
  let increasedCount = 0;
  let decreasedCount = 0;

  nextMap.forEach((nextItem, key) => {
    const prevItem = prevMap.get(key);
    if (!prevItem) {
      addedSkuCount += 1;
      items.push({
        kind: 'ADDED',
        materialCode: nextItem.materialCode,
        productDescription: nextItem.productDescription,
        prevQty: 0,
        newQty: nextItem.stockQty,
        deltaQty: nextItem.stockQty,
        batchOrLocation: nextItem.batchOrLocation,
      });
    } else if (nextItem.stockQty !== prevItem.stockQty) {
      const delta = nextItem.stockQty - prevItem.stockQty;
      if (delta > 0) increasedCount += 1;
      else decreasedCount += 1;
      items.push({
        kind: delta > 0 ? 'INCREASED' : 'DECREASED',
        materialCode: nextItem.materialCode,
        productDescription: nextItem.productDescription,
        prevQty: prevItem.stockQty,
        newQty: nextItem.stockQty,
        deltaQty: delta,
        batchOrLocation: nextItem.batchOrLocation,
      });
    }
  });

  prevMap.forEach((prevItem, key) => {
    if (!nextMap.has(key)) {
      removedSkuCount += 1;
      items.push({
        kind: 'REMOVED',
        materialCode: prevItem.materialCode,
        productDescription: prevItem.productDescription,
        prevQty: prevItem.stockQty,
        newQty: 0,
        deltaQty: -prevItem.stockQty,
        batchOrLocation: prevItem.batchOrLocation,
      });
    }
  });

  items.sort((a, b) => Math.abs(b.deltaQty) - Math.abs(a.deltaQty));

  return {
    comparedAtIso: new Date().toISOString(),
    fileTimestampIso,
    fileName,
    prevTotalBags,
    newTotalBags,
    netDeltaBags: newTotalBags - prevTotalBags,
    addedSkuCount,
    removedSkuCount,
    increasedCount,
    decreasedCount,
    skippedOtherPlantCount: params.skippedOtherPlantCount || 0,
    skippedOtherSlocCount: params.skippedOtherSlocCount || 0,
    items,
  };
}

/* =========================================================
   3. WHATSAPP ORDER MESSAGE PARSER + SLIP FORMATTERS
   ========================================================= */

export interface WhatsAppParseResult {
  detectedRoute: string;
  detectedVehicleNo: string;
  detectedChannel?: DispatchChannel;
  detectedPosCode: string;
  extractedTokens: string[];
  estimatedBags: number;
  estimatedMt: number;
  matchedParties: Array<{
    token: string;
    drCode: string;
    agNo: string;
    partyName: string;
    route: string;
    availQty: number;
    availMt: number;
    hintQty: number | null;
  }>;
  unmatchedTokens: string[];
}

export function parseWhatsAppOrderMessage(
  rawText: string,
  cleanedData: CleanedOrderRow[],
  archive: ArchiveRecord[],
  options?: {
    vehicleDirectory?: VehicleDirectoryEntry[];
    defaultBagWeightKg?: number;
  }
): WhatsAppParseResult {
  const txt = (rawText || '').trim();
  const bagKg = options?.defaultBagWeightKg && options.defaultBagWeightKg > 0 ? options.defaultBagWeightKg : 50;
  if (!txt) {
    return {
      detectedRoute: '',
      detectedVehicleNo: '',
      detectedPosCode: '',
      extractedTokens: [],
      estimatedBags: 0,
      estimatedMt: 0,
      matchedParties: [],
      unmatchedTokens: [],
    };
  }

  const upperTxt = txt.toUpperCase();

  // Detect optional vehicle number pattern (e.g. PB10AB1234, HR38X2211) or 4-digit match in Vehicle Master
  const vehMatch = upperTxt.match(/\b[A-Z]{2}\s*[- ]?\d{1,2}\s*[- ]?[A-Z]{1,3}\s*[- ]?\d{3,4}\b/);
  let detectedVehicleNo = vehMatch ? vehMatch[0].replace(/[\s-]+/g, '') : '';
  if (!detectedVehicleNo && options?.vehicleDirectory && options.vehicleDirectory.length > 0) {
    const shortVeh = upperTxt.match(/\b(?:GAADI|TRUCK|VEH|TPT)\s*[:#-]?\s*(\d{4})\b/);
    if (shortVeh) {
      const tail = shortVeh[1];
      const hit = options.vehicleDirectory.find((v) => v.vehicleNo.toUpperCase().endsWith(tail));
      if (hit) detectedVehicleNo = hit.vehicleNo.toUpperCase();
    }
  }

  // Detect optional route mention (e.g. "Route R04" or "R-04")
  const routeMatch = upperTxt.match(/\b(?:ROUTE\s*[:#-]?\s*)?(R[- ]?\d{1,3})\b/);
  const detectedRoute = routeMatch ? routeMatch[1].replace(/\s+/g, '') : '';

  // Detect POS & Dispatch Channel hints
  const posMatch = upperTxt.match(/\bPOS[- _]?(\d{2,6})\b/);
  const detectedPosCode = posMatch ? `POS-${posMatch[1]}` : '';
  let detectedChannel: DispatchChannel | undefined;
  if (detectedPosCode || /\bPOS\b/.test(upperTxt)) detectedChannel = 'POS';
  else if (/\bOPEN\s*MARKET\b|\bMARKET\b/.test(upperTxt)) detectedChannel = 'OPEN_MARKET';
  else if (/\bSELF\s*PICKUP\b|\bTEMPO\b|\bEX[- ]?FACTORY\b/.test(upperTxt)) detectedChannel = 'SELF_PICKUP';

  // Index unplanned pending orders by DR, AG, POS, SO
  const plannedMap = buildPlannedQtyMap(archive);
  interface PartyAvail {
    token: string;
    drCode: string;
    agNo: string;
    partyName: string;
    route: string;
    availQty: number;
    availKg: number;
    sos: Set<string>;
  }
  const byToken = new Map<string, PartyAvail>();
  const allParties: PartyAvail[] = [];
  const partyByKey = new Map<string, PartyAvail>();

  for (const row of cleanedData) {
    const open = Number(row.openQuantity) || 0;
    if (open <= 0) continue;
    const dr = (row.drCode || '').trim().toUpperCase();
    const so = (row.salesOrder || '').trim().toUpperCase();
    const mat = (row.productCode || '').trim().toUpperCase();
    const pos = (row.posCode || '').trim().toUpperCase();
    const pk = buildOrderPlanKey(dr, so, mat, row.agency, pos, row.partyName);
    const already = pk ? plannedMap.get(pk) || 0 : 0;
    let avail = 0;
    if (already >= open) {
      if (pk) plannedMap.set(pk, already - open);
    } else {
      avail = open - already;
      if (pk) plannedMap.set(pk, 0);
    }
    if (avail <= 0) continue;

    const ag = extractAgency(row.agency, row.partyName);
    const pKey = dr || pos || ag || row.partyName;
    const { kg } = parseUnitWeightKg(row.productDescription || row.productCode, bagKg);
    let entry = partyByKey.get(pKey);
    if (!entry) {
      entry = {
        token: ag || pos || dr,
        drCode: dr,
        agNo: ag,
        partyName: row.partyName,
        route: row.route,
        availQty: 0,
        availKg: 0,
        sos: new Set<string>(),
      };
      partyByKey.set(pKey, entry);
      allParties.push(entry);
      if (dr) byToken.set(dr, entry);
      if (ag) byToken.set(ag.toUpperCase(), entry);
      if (pos) byToken.set(pos, entry);
    }
    entry.availQty += avail;
    entry.availKg += avail * kg;
    if (so) {
      entry.sos.add(so);
      byToken.set(so, entry);
    }
  }

  // Scan segments split by lines/commas/semicolons
  const segments = txt.split(/[\n,;]+/).map((s) => s.trim()).filter(Boolean);
  const extractedTokens: string[] = [];
  const matchedParties: WhatsAppParseResult['matchedParties'] = [];
  const unmatchedTokens: string[] = [];
  const seenKeys = new Set<string>();
  const NOISE_WORDS = new Set(['GAADI', 'TRUCK', 'ROUTE', 'BAG', 'BAGS', 'UNIT', 'UNITS', 'QTY', 'OPEN', 'MARKET', 'SELF', 'PICKUP', 'URGENT', 'TODAY', 'MORNING', 'LOADING']);

  for (const seg of segments) {
    const nums = seg.toUpperCase().match(/\b(?:DR|AG|SO|POS)?[- ]?[A-Z0-9]{2,14}\b/g) || [];
    const qtyMatch = seg.match(/(?:[-:=]|ko|qty)\s*(\d{1,4})\s*(?:bag|bags|unit|b)?\b/i);
    const hintQty = qtyMatch ? Number(qtyMatch[1]) : null;

    let segMatched = false;
    for (const rawTok of nums) {
      const upRaw = rawTok.trim().toUpperCase();
      if (NOISE_WORDS.has(upRaw)) continue;
      const cleanTok = upRaw.replace(/^(DR|AG|SO)[- ]?/i, '').trim();
      if (detectedVehicleNo && cleanTok.replace(/[\s-]+/g, '') === detectedVehicleNo) continue;
      if (detectedRoute && upRaw.replace(/\s+/g, '') === detectedRoute) continue;
      if (detectedRoute && cleanTok === detectedRoute.replace(/^R-?/, '')) continue;

      const cand = byToken.get(upRaw) || byToken.get(cleanTok);
      if (cand) {
        const uk = cand.drCode || cand.agNo || cand.partyName;
        if (!seenKeys.has(uk)) {
          seenKeys.add(uk);
          extractedTokens.push(cand.token);
          matchedParties.push({
            token: cand.token,
            drCode: cand.drCode,
            agNo: cand.agNo,
            partyName: cand.partyName,
            route: cand.route,
            availQty: cand.availQty,
            availMt: Math.round((cand.availKg / 1000) * 100) / 100,
            hintQty,
          });
        }
        segMatched = true;
      }
    }

    if (!segMatched) {
      const plainCodes = seg.match(/\b\d{2,10}\b/g) || [];
      let anyHit = false;
      for (const code of plainCodes) {
        if (detectedVehicleNo && detectedVehicleNo.endsWith(code)) continue;
        const cand = byToken.get(code.toUpperCase());
        if (cand) {
          const uk = cand.drCode || cand.agNo || cand.partyName;
          if (!seenKeys.has(uk)) {
            seenKeys.add(uk);
            extractedTokens.push(cand.token);
            matchedParties.push({
              token: cand.token,
              drCode: cand.drCode,
              agNo: cand.agNo,
              partyName: cand.partyName,
              route: cand.route,
              availQty: cand.availQty,
              availMt: Math.round((cand.availKg / 1000) * 100) / 100,
              hintQty: null,
            });
          }
          anyHit = true;
        } else if (!hintQty || Number(code) !== hintQty) {
          if (code.length >= 2 && !unmatchedTokens.includes(code)) {
            unmatchedTokens.push(code);
          }
        }
      }
      if (!anyHit && plainCodes.length === 0) {
        const low = seg.toLowerCase();
        if (low.length >= 4 && !NOISE_WORDS.has(seg.toUpperCase())) {
          const byName = allParties.find((p) => p.partyName.toLowerCase().includes(low));
          if (byName) {
            const uk = byName.drCode || byName.agNo || byName.partyName;
            if (!seenKeys.has(uk)) {
              seenKeys.add(uk);
              extractedTokens.push(byName.token);
              matchedParties.push({
                token: byName.token,
                drCode: byName.drCode,
                agNo: byName.agNo,
                partyName: byName.partyName,
                route: byName.route,
                availQty: byName.availQty,
                availMt: Math.round((byName.availKg / 1000) * 100) / 100,
                hintQty,
              });
            }
          }
        }
      }
    }
  }

  const estimatedBags = matchedParties.reduce((s, m) => s + m.availQty, 0);
  const estimatedMt =
    Math.round(matchedParties.reduce((s, m) => s + m.availMt, 0) * 100) / 100;

  return {
    detectedRoute,
    detectedVehicleNo,
    detectedChannel,
    detectedPosCode,
    extractedTokens,
    estimatedBags,
    estimatedMt,
    matchedParties,
    unmatchedTokens,
  };
}

export function buildWhatsAppDispatchSlip(params: {
  matrix: DemandMatrixData;
  meta?: DemandLogisticsMeta;
  defaultBagWeightKg?: number;
  statusLabel?: string;
  customFields?: CustomDemandFieldDef[];
}): string {
  const { matrix, meta, defaultBagWeightKg = 50, statusLabel, customFields = [] } = params;
  const lines: string[] = [];
  lines.push(`*GAADI DISPATCH SLIP — ${matrix.vehicleNo}*`);
  lines.push(
    `Demand: ${matrix.demandId} | Colour: ${matrix.colorCode} | Route: ${matrix.route || 'ALL'}`
  );
  lines.push(`Date: ${formatDisplayDate(matrix.dateTime)}${statusLabel ? ` | Status: ${statusLabel}` : ''}`);
  if (meta?.transporterName || meta?.driverName || meta?.driverMobile) {
    lines.push(
      `Driver: ${meta.driverName || '-'} (${meta.driverMobile || '-'}) | Tpt: ${
        meta.transporterName || '-'
      }`
    );
  }
  if (meta?.holdForMillBatch) {
    lines.push(`*HOLD FOR MILL BATCH*${meta.holdMillEta ? ` (ETA: ${meta.holdMillEta})` : ''}`);
  }
  lines.push('------------------------------');

  let totalQty = 0;
  let totalKg = 0;
  matrix.rows.forEach((row, i) => {
    let rSum = 0;
    const skuParts: string[] = [];
    for (const prod of matrix.products) {
      const q = Number(row.quantities[prod.key]) || 0;
      if (q > 0) {
        rSum += q;
        const { kg } = parseUnitWeightKg(prod.productDescription, defaultBagWeightKg);
        totalKg += q * kg;
        skuParts.push(`${prod.productDescription}: ${q}`);
      }
    }
    totalQty += rSum;
    const tag = row.agNo ? `AG ${row.agNo}` : row.drCode || `Stop ${i + 1}`;
    lines.push(
      `${i + 1}. *${tag}* — ${row.partyName} (${rSum} bags) [SO: ${row.salesOrder || '-'}]`
    );
    if (skuParts.length > 0) {
      lines.push(`   • ${skuParts.join(' | ')}`);
    }
  });

  lines.push('------------------------------');
  lines.push(
    `*TOTAL: ${totalQty} Bags · ${(totalKg / 1000).toFixed(2)} MT* (${matrix.rows.length} stops)`
  );
  if (meta?.lrChallanNo) lines.push(`Gate Pass / LR: ${meta.lrChallanNo}`);
  if (customFields.length > 0 && meta?.customValues) {
    for (const cf of customFields) {
      if (!cf.enabled || !cf.showInWhatsApp) continue;
      const val = (meta.customValues[cf.id] || '').trim();
      if (val) {
        lines.push(`${cf.label}: ${val}`);
      }
    }
  }
  return lines.join('\n');
}

export function buildDealerPartialAlertText(params: {
  partyName: string;
  drCode: string;
  salesOrder: string;
  vehicleNo: string;
  materialDescription: string;
  plannedQty: number;
  originalQty: number;
  reducedQty: number;
  reason?: string;
}): string {
  return (
    `Namaste ${params.partyName} (${params.drCode || '-'}),\n` +
    `Aapka Sales Order *${params.salesOrder || '-'}* aaj Gaadi No. *${params.vehicleNo}* me dispatch ho raha hai.\n` +
    `Material: *${params.materialDescription}*\n` +
    `Order Qty: ${params.originalQty} bags | Bheja ja raha hai: *${params.plannedQty} bags*\n` +
    `Bacha hua Balance: *${params.reducedQty} bags*${
      params.reason ? ` (${params.reason})` : ''
    } — agle batch/gaadi me priority se bhej diya jayega.`
  );
}

/* =========================================================
   4. REVERSE UNLOADING-ORDER LOADING SHEET (LIFO GODOWN SLIP)
   ========================================================= */

export function buildReverseLoadingPlan(params: {
  matrix: DemandMatrixData;
  materialSlocs: Record<string, string>;
  defaultBagWeightKg?: number;
  fgStock?: FgStockItem[];
}): ReverseLoadingStop[] {
  const bagKg = params.defaultBagWeightKg || 50;
  const n = params.matrix.rows.length;
  const stops: ReverseLoadingStop[] = [];

  const fgBatchMap = new Map<string, string>();
  if (params.fgStock) {
    for (const f of params.fgStock) {
      const batch = (f.batchOrLocation || '').trim();
      if (!batch) continue;
      const up = f.materialCode.trim().toUpperCase();
      const norm = normalizeSkuKey(up);
      if (up && !fgBatchMap.has(up)) fgBatchMap.set(up, batch);
      if (norm && !fgBatchMap.has(norm)) fgBatchMap.set(norm, batch);
    }
  }

  for (let i = n - 1; i >= 0; i--) {
    const row = params.matrix.rows[i];
    const slocMap = new Map<
      string,
      Array<{
        materialCode: string;
        productDescription: string;
        qty: number;
        batchOrLocation?: string;
        fifoNote?: string;
      }>
    >();
    let totalBags = 0;
    let totalKg = 0;

    for (const prod of params.matrix.products) {
      const q = Number(row.quantities[prod.key]) || 0;
      if (q <= 0) continue;
      totalBags += q;
      const { kg } = parseUnitWeightKg(prod.productDescription, bagKg);
      totalKg += q * kg;
      const matUp = prod.materialCode.trim().toUpperCase();
      const norm = normalizeSkuKey(matUp);
      const slocMapIn = params.materialSlocs || {};
      const sloc = slocMapIn[matUp] || slocMapIn[norm] || 'FG01';
      const batchLoc = fgBatchMap.get(matUp) || fgBatchMap.get(norm) || '';
      if (!slocMap.has(sloc)) slocMap.set(sloc, []);
      slocMap.get(sloc)!.push({
        materialCode: prod.materialCode,
        productDescription: prod.productDescription,
        qty: q,
        batchOrLocation: batchLoc || undefined,
        fifoNote: batchLoc ? `FIFO: ${batchLoc} (Purana lot pehle)` : 'FIFO: Purana stack pehle uthaayein',
      });
    }

    if (totalBags <= 0) continue;

    stops.push({
      loadStep: stops.length + 1,
      dropStopNo: i + 1,
      agNo: row.agNo,
      drCode: row.drCode,
      partyName: row.partyName,
      route: row.route,
      salesOrder: row.salesOrder,
      totalBags,
      totalMt: Math.round((totalKg / 1000) * 1000) / 1000,
      slocGroups: Array.from(slocMap.entries()).map(([sloc, items]) => ({ sloc, items })),
    });
  }

  return stops;
}

export function buildReverseLoadingSlipText(
  matrix: DemandMatrixData,
  stops: ReverseLoadingStop[]
): string {
  const lines: string[] = [];
  lines.push(`GODOWN REVERSE LOADING SLIP (LIFO) — ${matrix.vehicleNo}`);
  lines.push(`Demand: ${matrix.demandId} | Colour: ${matrix.colorCode} | Route: ${matrix.route}`);
  lines.push(`RULE: Load Step #1 goes INSIDE/FRONT FIRST (Last Unload). Last Step near GATE.`);
  lines.push(`FIFO RULE: Har SKU mein purana Batch / Bay stack pehle load karein.`);
  lines.push('======================================================');
  for (const st of stops) {
    lines.push(
      `LOAD #${st.loadStep} (Drop Stop #${st.dropStopNo}) -> ${
        st.agNo ? `AG ${st.agNo}` : st.drCode
      } | ${st.partyName} | ${st.totalBags} bags (${st.totalMt.toFixed(2)} MT)`
    );
    for (const grp of st.slocGroups) {
      lines.push(
        `   [${grp.sloc}] ` +
          grp.items
            .map(
              (it) =>
                `${it.productDescription} x ${it.qty}${
                  it.batchOrLocation ? ` [Bay/Lot: ${it.batchOrLocation}]` : ''
                }`
            )
            .join(' | ')
      );
    }
  }
  return lines.join('\n');
}

/* =========================================================
   5. MULTI-TRUCK AUTO-PACKER (BALANCED BEST-FIT BY AGENCY)
   ========================================================= */

export function packRouteIntoBalancedTrucks(params: {
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  effectiveFgStock: FgStockItem[];
  routeFilter: string;
  capacitiesMt: number[];
  fgDeductionMode: FgDeductionMode;
  fgBaselineAt?: string;
  defaultBagWeightKg: number;
  agencyRules: Record<string, AgencyRule>;
}): MultiTruckPackPlan[] {
  const caps = params.capacitiesMt.filter((c) => Number(c) > 0);
  if (caps.length === 0) return [];

  const planRes = computeRoutePlanAllocation({
    cleanedData: params.cleanedData,
    archive: params.archive,
    fgStock: params.effectiveFgStock,
    selectedRoute: params.routeFilter || 'ALL',
    fgDeductionMode: params.fgDeductionMode,
    fgBaselineAt: params.fgBaselineAt,
    defaultBagWeightKg: params.defaultBagWeightKg,
  });

  // Filter out HOLD parties and keep PRIORITY parties first
  const activeLines = planRes.lines.filter((l) => {
    if (l.allocatedQty <= 0) return false;
    const rule = params.agencyRules[l.drCode.toUpperCase()];
    if (rule?.status === 'HOLD') return false;
    return true;
  });

  if (activeLines.length === 0) return [];

  // Group into cohesive agency blocks so a dealer isn't split across two trucks unnecessarily
  interface AgencyGroup {
    key: string;
    isPriority: boolean;
    totalMt: number;
    totalBags: number;
    lines: RoutePlanLine[];
  }
  const grpMap = new Map<string, AgencyGroup>();
  const groups: AgencyGroup[] = [];

  for (const line of activeLines) {
    const key = `${line.drCode}||${line.agNo}`;
    const rule = params.agencyRules[line.drCode.toUpperCase()];
    const isPriority = rule?.status === 'PRIORITY';
    let grp = grpMap.get(key);
    if (!grp) {
      grp = { key, isPriority, totalMt: 0, totalBags: 0, lines: [] };
      grpMap.set(key, grp);
      groups.push(grp);
    }
    grp.isPriority = grp.isPriority || isPriority;
    grp.totalMt += line.allocatedMt;
    grp.totalBags += line.allocatedQty;
    grp.lines.push(line);
  }

  // Priority parties first, then larger cohesive loads (Best-Fit Decreasing)
  groups.sort((a, b) => {
    if (a.isPriority !== b.isPriority) return a.isPriority ? -1 : 1;
    return b.totalMt - a.totalMt;
  });

  const bins = caps.map((cap, i) => ({
    truckIndex: i + 1,
    targetCapacityMt: cap,
    plannedMt: 0,
    plannedBags: 0,
    lines: [] as RoutePlanLine[],
  }));

  for (const grp of groups) {
    // Prefer bin where entire agency fits cleanly (<= 103% cap) with smallest slack
    let bestIdx = -1;
    let bestSlack = Number.MAX_SAFE_INTEGER;
    for (let i = 0; i < bins.length; i++) {
      const nextMt = bins[i].plannedMt + grp.totalMt;
      if (nextMt <= bins[i].targetCapacityMt * 1.03) {
        const slack = bins[i].targetCapacityMt - nextMt;
        if (slack < bestSlack) {
          bestSlack = slack;
          bestIdx = i;
        }
      }
    }
    // If single agency exceeds all individual remaining slacks, place in least-loaded bin
    if (bestIdx === -1) {
      let minRatio = Number.MAX_SAFE_INTEGER;
      for (let i = 0; i < bins.length; i++) {
        const ratio = bins[i].plannedMt / bins[i].targetCapacityMt;
        if (ratio < minRatio) {
          minRatio = ratio;
          bestIdx = i;
        }
      }
    }
    if (bestIdx >= 0) {
      bins[bestIdx].plannedMt += grp.totalMt;
      bins[bestIdx].plannedBags += grp.totalBags;
      bins[bestIdx].lines.push(...grp.lines);
    }
  }

  return bins
    .filter((b) => b.lines.length > 0)
    .map((b) => {
      const rts = Array.from(new Set(b.lines.map((l) => l.route).filter(Boolean)));
      const roundedMt = Math.round(b.plannedMt * 1000) / 1000;
      return {
        truckIndex: b.truckIndex,
        suggestedVehicleNo: `TRUCK-${b.truckIndex}`,
        targetCapacityMt: b.targetCapacityMt,
        plannedMt: roundedMt,
        plannedBags: b.plannedBags,
        utilizationPct: Math.round((roundedMt / b.targetCapacityMt) * 100),
        routeLabel: rts.length === 1 ? rts[0] : rts.length > 1 ? 'MULTI' : params.routeFilter,
        rowsCount: b.lines.length,
        lines: b.lines,
      };
    });
}

/* =========================================================
   6. SHORT-STOCK FAIR RATIONING (PROPORTIONAL INTEGER CUT)
   ========================================================= */

export function applyFairRationingToMatrix(params: {
  matrix: DemandMatrixData;
  shortages: VariantShortageInfo[];
}): {
  updatedMatrix: DemandMatrixData;
  adjustedSkus: number;
  totalReducedBags: number;
} | null {
  const shortSkuTargets = new Map<string, number>();
  for (const s of params.shortages) {
    if (s.isShort && s.fgAvailableForDemand !== null) {
      shortSkuTargets.set(normalizeSkuKey(s.materialCode), Math.max(0, s.fgAvailableForDemand));
    }
  }
  if (shortSkuTargets.size === 0) return null;

  const nextRows = params.matrix.rows.map((r) => ({
    ...r,
    quantities: { ...r.quantities },
    originalQuantities: { ...(r.originalQuantities || r.quantities) },
  }));

  let adjustedSkus = 0;
  let totalReducedBags = 0;

  for (const prod of params.matrix.products) {
    const norm = normalizeSkuKey(prod.materialCode);
    if (!shortSkuTargets.has(norm)) continue;
    const availPool = shortSkuTargets.get(norm)!;

    const rowClaims: Array<{ rowIdx: number; want: number; alloc: number; frac: number }> = [];
    let totalWanted = 0;
    nextRows.forEach((row, idx) => {
      const q = Math.max(0, Math.round(Number(row.quantities[prod.key]) || 0));
      if (q > 0) {
        totalWanted += q;
        rowClaims.push({ rowIdx: idx, want: q, alloc: 0, frac: 0 });
      }
    });

    if (totalWanted <= availPool || rowClaims.length === 0) continue;

    // Largest-remainder proportional allocation
    const ratio = availPool / totalWanted;
    let assigned = 0;
    for (const c of rowClaims) {
      const exact = c.want * ratio;
      c.alloc = Math.floor(exact);
      c.frac = exact - c.alloc;
      assigned += c.alloc;
    }

    let rem = availPool - assigned;
    const byFrac = [...rowClaims].sort((a, b) => b.frac - a.frac || b.want - a.want);
    for (const c of byFrac) {
      if (rem <= 0) break;
      if (c.alloc < c.want) {
        c.alloc += 1;
        rem -= 1;
      }
    }

    adjustedSkus += 1;
    for (const c of rowClaims) {
      nextRows[c.rowIdx].quantities[prod.key] = c.alloc;
      totalReducedBags += c.want - c.alloc;
    }
  }

  if (adjustedSkus === 0) return null;

  return {
    updatedMatrix: {
      ...params.matrix,
      rows: nextRows,
    },
    adjustedSkus,
    totalReducedBags,
  };
}

export function fitAvailableFgFifoToMatrix(params: {
  matrix: DemandMatrixData;
  shortages: VariantShortageInfo[];
}): {
  updatedMatrix: DemandMatrixData;
  adjustedSkus: number;
  totalReducedBags: number;
} | null {
  const shortSkuTargets = new Map<string, number>();
  for (const s of params.shortages) {
    if (s.isShort && s.fgAvailableForDemand !== null) {
      shortSkuTargets.set(normalizeSkuKey(s.materialCode), Math.max(0, Math.round(s.fgAvailableForDemand)));
    }
  }
  if (shortSkuTargets.size === 0) return null;

  const nextRows = params.matrix.rows.map((r) => ({
    ...r,
    quantities: { ...r.quantities },
    originalQuantities: { ...(r.originalQuantities || r.quantities) },
  }));

  let adjustedSkus = 0;
  let totalReducedBags = 0;

  for (const prod of params.matrix.products) {
    const norm = normalizeSkuKey(prod.materialCode);
    if (!shortSkuTargets.has(norm)) continue;
    const availPool = shortSkuTargets.get(norm)!;

    let totalWanted = 0;
    for (const row of nextRows) {
      totalWanted += Math.max(0, Math.round(Number(row.quantities[prod.key]) || 0));
    }
    if (totalWanted <= availPool) continue;

    let remainingPool = availPool;
    let changedThisSku = false;
    for (let idx = 0; idx < nextRows.length; idx += 1) {
      const want = Math.max(0, Math.round(Number(nextRows[idx].quantities[prod.key]) || 0));
      if (want <= 0) continue;
      const alloc = Math.min(want, Math.max(0, remainingPool));
      remainingPool = Math.max(0, remainingPool - alloc);
      if (alloc !== want) {
        nextRows[idx].quantities[prod.key] = alloc;
        totalReducedBags += want - alloc;
        changedThisSku = true;
      }
    }
    if (changedThisSku) {
      adjustedSkus += 1;
    }
  }

  if (adjustedSkus === 0) return null;

  return {
    updatedMatrix: {
      ...params.matrix,
      rows: nextRows,
    },
    adjustedSkus,
    totalReducedBags,
  };
}

/* =========================================================
   7. WHAT-IF TRUCK DOWNGRADE / RESIZE SIMULATOR
   ========================================================= */

export function simulateTruckDowngrade(params: {
  matrix: DemandMatrixData;
  targetCapMt: number;
  targetMaxBags?: number;
  defaultBagWeightKg?: number;
}): TruckDowngradePreview {
  const bagKg = params.defaultBagWeightKg || 50;
  const capMt = Math.max(0.5, Number(params.targetCapMt) || 16);
  const maxBags = Math.max(0, Number(params.targetMaxBags) || 0);

  const rowMetrics = params.matrix.rows.map((row, rowIndex) => {
    let qty = 0;
    let kg = 0;
    for (const prod of params.matrix.products) {
      const q = Number(row.quantities[prod.key]) || 0;
      if (q > 0) {
        qty += q;
        const { kg: uKg } = parseUnitWeightKg(prod.productDescription, bagKg);
        kg += q * uKg;
      }
    }
    return {
      rowIndex,
      agNo: row.agNo,
      drCode: row.drCode,
      partyName: row.partyName,
      qty,
      mt: kg / 1000,
    };
  });

  const currentBags = rowMetrics.reduce((s, r) => s + r.qty, 0);
  const currentMt = Math.round(rowMetrics.reduce((s, r) => s + r.mt, 0) * 1000) / 1000;

  let keptMt = 0;
  let keptBags = 0;
  const movedRowIndices: number[] = [];
  const movedParties: TruckDowngradePreview['movedParties'] = [];

  // Keep front drops first; overflow tail stops get scheduled for split
  for (let i = 0; i < rowMetrics.length; i++) {
    const r = rowMetrics[i];
    const wouldExceedMt = keptMt + r.mt > capMt + 0.001;
    const wouldExceedBags = maxBags > 0 && keptBags + r.qty > maxBags;
    if (i > 0 && (wouldExceedMt || wouldExceedBags)) {
      movedRowIndices.push(r.rowIndex);
      movedParties.push({
        ...r,
        mt: Math.round(r.mt * 1000) / 1000,
      });
    } else {
      keptMt += r.mt;
      keptBags += r.qty;
    }
  }

  return {
    targetCapMt: capMt,
    targetMaxBags: maxBags,
    currentMt,
    currentBags,
    keptMt: Math.round(keptMt * 1000) / 1000,
    keptBags,
    movedMt: Math.round((currentMt - keptMt) * 1000) / 1000,
    movedBags: currentBags - keptBags,
    movedRowIndices,
    movedParties,
  };
}

/* =========================================================
   8. CROSS-DEMAND BORROW / SWAP STOCK FINDER
   ========================================================= */

export interface BorrowableDemandSource {
  demandId: string;
  vehicleNo: string;
  colorCode: string;
  route: string;
  status: string;
  availableQtyInDemand: number;
  partiesCount: number;
}

export function findBorrowableDemandsForSku(params: {
  targetDemandId: string;
  materialCode: string;
  archive: ArchiveRecord[];
}): BorrowableDemandSource[] {
  const normTarget = normalizeSkuKey(params.materialCode);
  const byDemand = new Map<
    string,
    {
      demandId: string;
      vehicleNo: string;
      colorCode: string;
      route: string;
      status: string;
      qty: number;
      parties: Set<string>;
      hasObd: boolean;
    }
  >();

  for (const rec of params.archive) {
    if (rec.demandId === params.targetDemandId) continue;
    const isPunched =
      Boolean((rec.sapObdNo || '').trim()) ||
      (rec.status || '').trim().toUpperCase().startsWith('SAP PUNCHED');
    const dId = rec.demandId;
    let entry = byDemand.get(dId);
    if (!entry) {
      entry = {
        demandId: dId,
        vehicleNo: rec.vehicleNo,
        colorCode: rec.colorCode,
        route: rec.route,
        status: rec.status,
        qty: 0,
        parties: new Set<string>(),
        hasObd: isPunched,
      };
      byDemand.set(dId, entry);
    }
    if (isPunched) entry.hasObd = true;
    if (normalizeSkuKey(rec.materialCode) === normTarget && (Number(rec.qty) || 0) > 0) {
      entry.qty += Number(rec.qty) || 0;
      entry.parties.add(rec.drCode || rec.agNo || rec.partyName);
    }
  }

  return Array.from(byDemand.values())
    .filter((d) => !d.hasObd && d.qty > 0)
    .map((d) => ({
      demandId: d.demandId,
      vehicleNo: d.vehicleNo,
      colorCode: d.colorCode,
      route: d.route,
      status: d.status,
      availableQtyInDemand: d.qty,
      partiesCount: d.parties.size,
    }))
    .sort((a, b) => b.availableQtyInDemand - a.availableQtyInDemand);
}

/* =========================================================
   9. ANTI-MISTAKE RADARS (DOUBLE LOAD, CHHOTA BAG, STARVATION, ANOMALY)
   ========================================================= */

export function detectSameDayDoubleLoads(params: {
  drCodesInDraft: string[];
  archive: ArchiveRecord[];
  excludeDemandId?: string;
}): Array<{ drCode: string; demandId: string; vehicleNo: string; colorCode: string; qty: number }> {
  const today = todayDateIso();
  const drSet = new Set(params.drCodesInDraft.map((d) => d.trim().toUpperCase()).filter(Boolean));
  if (drSet.size === 0) return [];

  const hitMap = new Map<
    string,
    { drCode: string; demandId: string; vehicleNo: string; colorCode: string; qty: number }
  >();

  for (const rec of params.archive) {
    if (params.excludeDemandId && rec.demandId === params.excludeDemandId) continue;
    const recDate = normalizeDateIso(rec.dateTime);
    if (recDate !== today) continue;
    const dr = (rec.drCode || '').trim().toUpperCase();
    if (!dr || !drSet.has(dr)) continue;
    const key = `${dr}||${rec.demandId}`;
    const prev = hitMap.get(key);
    if (!prev) {
      hitMap.set(key, {
        drCode: dr,
        demandId: rec.demandId,
        vehicleNo: rec.vehicleNo,
        colorCode: rec.colorCode,
        qty: Number(rec.qty) || 0,
      });
    } else {
      prev.qty += Number(rec.qty) || 0;
    }
  }

  return Array.from(hitMap.values());
}

export function findSmallBagMergers(params: {
  routeFilter: string;
  alreadyTypedTokens: Set<string>;
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  maxBagsThreshold?: number;
}): Array<{ token: string; drCode: string; partyName: string; route: string; availQty: number }> {
  const threshold = params.maxBagsThreshold ?? 20;
  const plannedMap = buildPlannedQtyMap(params.archive);
  const byParty = new Map<
    string,
    { token: string; drCode: string; partyName: string; route: string; availQty: number }
  >();

  for (const row of params.cleanedData) {
    const open = Number(row.openQuantity) || 0;
    if (open <= 0) continue;
    if (params.routeFilter && !routeMatches(row.route, params.routeFilter)) continue;

    const dr = (row.drCode || '').trim().toUpperCase();
    const so = (row.salesOrder || '').trim().toUpperCase();
    const mat = (row.productCode || '').trim().toUpperCase();
    const pos = (row.posCode || '').trim().toUpperCase();
    const pk = buildOrderPlanKey(dr, so, mat, row.agency, pos, row.partyName);
    const already = pk ? plannedMap.get(pk) || 0 : 0;
    let avail = 0;
    if (already >= open) {
      if (pk) plannedMap.set(pk, already - open);
    } else {
      avail = open - already;
      if (pk) plannedMap.set(pk, 0);
    }
    if (avail <= 0) continue;

    const ag = extractAgency(row.agency, row.partyName);
    const tok = (ag || dr).toUpperCase();
    if (params.alreadyTypedTokens.has(tok) || (dr && params.alreadyTypedTokens.has(dr))) {
      continue;
    }

    const pKey = dr || tok;
    const prev = byParty.get(pKey);
    if (!prev) {
      byParty.set(pKey, {
        token: ag || dr,
        drCode: dr,
        partyName: row.partyName,
        route: row.route,
        availQty: avail,
      });
    } else {
      prev.availQty += avail;
    }
  }

  return Array.from(byParty.values())
    .filter((p) => p.availQty > 0 && p.availQty <= threshold)
    .sort((a, b) => a.availQty - b.availQty);
}

export function computeRouteStarvationList(params: {
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  defaultBagWeightKg?: number;
}): RouteStarvationRow[] {
  const bagKg = params.defaultBagWeightKg || 50;
  const today = todayDateIso();
  const plannedMap = buildPlannedQtyMap(params.archive);

  const lastDispatchByRoute = new Map<string, string>();
  for (const rec of params.archive) {
    const rt = (rec.route || '').trim().toUpperCase() || 'UNASSIGNED';
    const dIso = normalizeDateIso(rec.dateTime);
    if (!dIso) continue;
    const prev = lastDispatchByRoute.get(rt);
    if (!prev || dIso > prev) lastDispatchByRoute.set(rt, dIso);
  }

  const pendingByRoute = new Map<
    string,
    { pendingQty: number; pendingKg: number; parties: Set<string> }
  >();

  for (const row of params.cleanedData) {
    const open = Number(row.openQuantity) || 0;
    if (open <= 0) continue;
    const dr = (row.drCode || '').trim().toUpperCase();
    const so = (row.salesOrder || '').trim().toUpperCase();
    const mat = (row.productCode || '').trim().toUpperCase();
    const pos = (row.posCode || '').trim().toUpperCase();
    const pk = buildOrderPlanKey(dr, so, mat, row.agency, pos, row.partyName);
    const already = pk ? plannedMap.get(pk) || 0 : 0;
    let avail = 0;
    if (already >= open) {
      if (pk) plannedMap.set(pk, already - open);
    } else {
      avail = open - already;
      if (pk) plannedMap.set(pk, 0);
    }
    if (avail <= 0) continue;

    const rt = (row.route || '').trim().toUpperCase() || 'UNASSIGNED';
    let entry = pendingByRoute.get(rt);
    if (!entry) {
      entry = { pendingQty: 0, pendingKg: 0, parties: new Set<string>() };
      pendingByRoute.set(rt, entry);
    }
    const { kg } = parseUnitWeightKg(row.productDescription, bagKg);
    entry.pendingQty += avail;
    entry.pendingKg += avail * kg;
    entry.parties.add(dr || row.partyName);
  }

  const list: RouteStarvationRow[] = [];
  pendingByRoute.forEach((p, route) => {
    const lastIso = lastDispatchByRoute.get(route) || null;
    const days = lastIso ? computeDateDiffDays(lastIso, today) : null;
    list.push({
      route,
      pendingQty: p.pendingQty,
      pendingMt: Math.round((p.pendingKg / 1000) * 100) / 100,
      partyCount: p.parties.size,
      lastDispatchIso: lastIso,
      daysSinceDispatch: days,
    });
  });

  return list.sort((a, b) => {
    const da = a.daysSinceDispatch ?? 999;
    const db = b.daysSinceDispatch ?? 999;
    if (db !== da) return db - da;
    return b.pendingMt - a.pendingMt;
  });
}

export function computeAdjacentRouteSuggestions(params: {
  starvationRows: RouteStarvationRow[];
  pairs: AdjacentRoutePair[];
  minCombinedMt?: number;
  maxCombinedMt?: number;
}): Array<{
  routeA: string;
  routeB: string;
  mtA: number;
  mtB: number;
  combinedMt: number;
  source: 'CONFIGURED' | 'AUTO_UNDERLOAD';
}> {
  const minMt = params.minCombinedMt ?? 11;
  const maxMt = params.maxCombinedMt ?? 22;
  const byRoute = new Map(params.starvationRows.map((r) => [r.route.toUpperCase(), r]));
  const out: Array<{
    routeA: string;
    routeB: string;
    mtA: number;
    mtB: number;
    combinedMt: number;
    source: 'CONFIGURED' | 'AUTO_UNDERLOAD';
  }> = [];
  const seen = new Set<string>();

  for (const p of params.pairs) {
    const a = p.routeA.trim().toUpperCase();
    const b = p.routeB.trim().toUpperCase();
    const ra = byRoute.get(a);
    const rb = byRoute.get(b);
    if (!ra || !rb || ra.pendingMt <= 0 || rb.pendingMt <= 0) continue;
    const key = [a, b].sort().join('||');
    seen.add(key);
    out.push({
      routeA: ra.route,
      routeB: rb.route,
      mtA: ra.pendingMt,
      mtB: rb.pendingMt,
      combinedMt: Math.round((ra.pendingMt + rb.pendingMt) * 100) / 100,
      source: 'CONFIGURED',
    });
  }

  // Auto-suggest adjacent low-load routes (< 11 MT) that sum into a nice single truck
  const underloads = params.starvationRows.filter((r) => r.pendingMt > 0.5 && r.pendingMt < 11);
  for (let i = 0; i < underloads.length; i++) {
    for (let j = i + 1; j < underloads.length; j++) {
      const sum = Math.round((underloads[i].pendingMt + underloads[j].pendingMt) * 100) / 100;
      if (sum >= minMt && sum <= maxMt) {
        const key = [underloads[i].route, underloads[j].route].sort().join('||');
        if (seen.has(key)) continue;
        seen.add(key);
        out.push({
          routeA: underloads[i].route,
          routeB: underloads[j].route,
          mtA: underloads[i].pendingMt,
          mtB: underloads[j].pendingMt,
          combinedMt: sum,
          source: 'AUTO_UNDERLOAD',
        });
      }
    }
  }

  return out.slice(0, 10);
}

export function computeDealerAnomalyAndSilentRadar(params: {
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
}): DealerAnomalyItem[] {
  const today = todayDateIso();
  const histByDr = new Map<
    string,
    {
      partyName: string;
      route: string;
      demandQtys: Map<string, number>;
      lastIso: string;
    }
  >();

  for (const rec of params.archive) {
    const dr = (rec.drCode || '').trim().toUpperCase();
    if (!dr) continue;
    let h = histByDr.get(dr);
    if (!h) {
      h = {
        partyName: rec.partyName,
        route: rec.route,
        demandQtys: new Map<string, number>(),
        lastIso: '',
      };
      histByDr.set(dr, h);
    }
    h.demandQtys.set(rec.demandId, (h.demandQtys.get(rec.demandId) || 0) + (Number(rec.qty) || 0));
    const dIso = normalizeDateIso(rec.dateTime);
    if (dIso && dIso > h.lastIso) h.lastIso = dIso;
  }

  const pendByDr = new Map<string, { partyName: string; route: string; qty: number }>();
  for (const row of params.cleanedData) {
    const dr = (row.drCode || '').trim().toUpperCase();
    if (!dr) continue;
    const prev = pendByDr.get(dr);
    if (!prev) {
      pendByDr.set(dr, {
        partyName: row.partyName,
        route: row.route,
        qty: Number(row.openQuantity) || 0,
      });
    } else {
      prev.qty += Number(row.openQuantity) || 0;
    }
  }

  const out: DealerAnomalyItem[] = [];
  histByDr.forEach((h, drCode) => {
    const trips = Array.from(h.demandQtys.values()).filter((q) => q > 0);
    if (trips.length === 0) return;
    const avg = Math.round(trips.reduce((s, q) => s + q, 0) / trips.length);
    const curPend = pendByDr.get(drCode)?.qty || 0;
    const days = h.lastIso ? computeDateDiffDays(h.lastIso, today) : null;

    if (curPend > 0 && avg >= 10 && curPend >= avg * 2.2) {
      out.push({
        drCode,
        partyName: h.partyName,
        route: h.route,
        kind: 'SPIKE',
        avgOrderQty: avg,
        currentPendingQty: curPend,
        daysSinceLastDispatch: days,
        note: `Current pending (${curPend}) is ${(curPend / avg).toFixed(1)}x historical avg (${avg}) — verify duplicate SO.`,
      });
    } else if (curPend === 0 && days !== null && days >= 10) {
      out.push({
        drCode,
        partyName: h.partyName,
        route: h.route,
        kind: 'SILENT',
        avgOrderQty: avg,
        currentPendingQty: 0,
        daysSinceLastDispatch: days,
        note: `No open order & no dispatch for ${days} days (usual avg ${avg} bags/trip).`,
      });
    }
  });

  return out.sort((a, b) => (a.kind === 'SPIKE' && b.kind !== 'SPIKE' ? -1 : 1));
}

/* =========================================================
   10. SAP COLLECTIVE CLUSTERS + BULK OBD PASTE-BACK
   ========================================================= */

export interface SapCollectiveCluster {
  drCode: string;
  partyName: string;
  salesOrders: string[];
  totalQty: number;
  linesCount: number;
}

export function computeSapCollectiveClusters(lines: SapPunchLine[]): SapCollectiveCluster[] {
  const map = new Map<
    string,
    { drCode: string; partyName: string; sos: Set<string>; totalQty: number; linesCount: number }
  >();
  for (const l of lines) {
    const dr = (l.drCode || '').trim().toUpperCase();
    const so = (l.salesOrder || '').trim().toUpperCase();
    if (!dr || !so) continue;
    let entry = map.get(dr);
    if (!entry) {
      entry = { drCode: dr, partyName: l.agNo || dr, sos: new Set(), totalQty: 0, linesCount: 0 };
      map.set(dr, entry);
    }
    entry.sos.add(so);
    entry.totalQty += Number(l.dispatchQty) || 0;
    entry.linesCount += 1;
  }

  return Array.from(map.values())
    .filter((e) => e.sos.size >= 2)
    .map((e) => ({
      drCode: e.drCode,
      partyName: e.partyName,
      salesOrders: Array.from(e.sos),
      totalQty: e.totalQty,
      linesCount: e.linesCount,
    }))
    .sort((a, b) => b.salesOrders.length - a.salesOrders.length);
}

export interface BulkObdMatchPreview {
  token: string;
  obdNo: string;
  matchedDemandIds: string[];
  matchedVehicles: string[];
  matchedSoCount: number;
}

export function parseBulkSapObdPaste(
  rawText: string,
  archive: ArchiveRecord[]
): { matches: BulkObdMatchPreview[]; unmatchedLines: string[] } {
  const soToDemands = new Map<string, Set<string>>();
  const demandIdSet = new Set<string>();
  const demandVehicles = new Map<string, string>();

  for (const rec of archive) {
    demandIdSet.add(rec.demandId.trim().toUpperCase());
    demandVehicles.set(rec.demandId.trim().toUpperCase(), rec.vehicleNo);
    const so = (rec.salesOrder || '').trim().toUpperCase();
    if (so) {
      if (!soToDemands.has(so)) soToDemands.set(so, new Set());
      soToDemands.get(so)!.add(rec.demandId);
    }
  }

  const lines = (rawText || '')
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter(Boolean);

  const obdMap = new Map<
    string,
    { obdNo: string; tokens: Set<string>; demandIds: Set<string>; vehicles: Set<string>; soCount: number }
  >();
  const unmatchedLines: string[] = [];

  for (const line of lines) {
    const parts = line
      .split(/[\t,;|]+|\s+/)
      .map((p) => p.trim().toUpperCase())
      .filter(Boolean);
    if (parts.length < 2) {
      unmatchedLines.push(line);
      continue;
    }

    const tokA = parts[0];
    const tokB = parts[1];
    let matchedIds: string[] = [];
    let obdNo = tokB;
    let keyToken = tokA;

    if (demandIdSet.has(tokA)) {
      matchedIds = [tokA];
    } else if (soToDemands.has(tokA)) {
      matchedIds = Array.from(soToDemands.get(tokA)!);
    } else if (demandIdSet.has(tokB)) {
      matchedIds = [tokB];
      obdNo = tokA;
      keyToken = tokB;
    } else if (soToDemands.has(tokB)) {
      matchedIds = Array.from(soToDemands.get(tokB)!);
      obdNo = tokA;
      keyToken = tokB;
    }

    if (matchedIds.length === 0) {
      unmatchedLines.push(line);
      continue;
    }

    let entry = obdMap.get(obdNo);
    if (!entry) {
      entry = { obdNo, tokens: new Set(), demandIds: new Set(), vehicles: new Set(), soCount: 0 };
      obdMap.set(obdNo, entry);
    }
    entry.tokens.add(keyToken);
    entry.soCount += 1;
    for (const id of matchedIds) {
      entry.demandIds.add(id);
      const veh = demandVehicles.get(id.toUpperCase());
      if (veh) entry.vehicles.add(veh);
    }
  }

  return {
    matches: Array.from(obdMap.values()).map((e) => ({
      token: Array.from(e.tokens).join(', '),
      obdNo: e.obdNo,
      matchedDemandIds: Array.from(e.demandIds),
      matchedVehicles: Array.from(e.vehicles),
      matchedSoCount: e.soCount,
    })),
    unmatchedLines,
  };
}

/* =========================================================
   11. SHIFT HANDOVER TEXT + PURE SVG BARCODE / QR HELPER
   ========================================================= */

export function buildShiftHandoverText(params: {
  archive: ArchiveRecord[];
  cleanedData: CleanedOrderRow[];
  demandMeta: Record<string, DemandLogisticsMeta>;
  productionReceipts: FgProductionReceipt[];
  millPipeline: MillPipelineBatch[];
  activityLog: DispatchActivityEntry[];
  defaultBagWeightKg?: number;
}): string {
  const bagKg = params.defaultBagWeightKg || 50;
  const demandsMap = new Map<
    string,
    { vehicleNo: string; route: string; qty: number; kg: number; punched: boolean; stage: string }
  >();
  for (const r of params.archive) {
    let d = demandsMap.get(r.demandId);
    const meta = getDemandMetaEntry(params.demandMeta, r.demandId);
    const linePunched =
      Boolean(r.sapObdNo?.trim()) ||
      (r.status || '').trim().toUpperCase().startsWith('SAP PUNCHED');
    if (!d) {
      d = {
        vehicleNo: r.vehicleNo,
        route: r.route,
        qty: 0,
        kg: 0,
        punched: linePunched,
        stage: meta?.dockStage || 'PLANNED',
      };
      demandsMap.set(r.demandId, d);
    } else if (linePunched) {
      d.punched = true;
    }
    const { kg } = parseUnitWeightKg(r.productDescription, bagKg);
    d.qty += Number(r.qty) || 0;
    d.kg += (Number(r.qty) || 0) * kg;
  }

  const allDemands = Array.from(demandsMap.entries());
  const punchedCount = allDemands.filter(([, d]) => d.punched).length;
  const pendingObdDemands = allDemands.filter(([, d]) => !d.punched);
  const totalMt = allDemands.reduce((s, [, d]) => s + d.kg, 0) / 1000;
  const totalProduced = params.productionReceipts.reduce((s, p) => s + (Number(p.producedQty) || 0), 0);
  const activePipeline = params.millPipeline.filter(
    (b) => b.status === 'SCHEDULED' || b.status === 'MILLING'
  );
  const openPendingBags = params.cleanedData.reduce((s, c) => s + (Number(c.openQuantity) || 0), 0);

  const lines: string[] = [];
  lines.push(`*GAADIDISPATCH — SHIFT HANDOVER SUMMARY*`);
  lines.push(`Generated: ${formatDisplayDateTime(new Date().toISOString())}`);
  lines.push(`---------------------------------------`);
  lines.push(`• Demands Created: ${allDemands.length} Trucks (${totalMt.toFixed(2)} MT)`);
  lines.push(`• SAP OBD Punched: ${punchedCount} | SAP OBD Pending: ${pendingObdDemands.length}`);
  lines.push(`• Open SAP Pending Left: ${openPendingBags.toLocaleString()} bags`);
  lines.push(`• Daytime Production Logged: +${totalProduced.toLocaleString()} bags`);
  lines.push(`• Active Mill Pipeline Batches: ${activePipeline.length}`);

  if (pendingObdDemands.length > 0) {
    lines.push(`\n*SAP OBD PENDING TRUCKS:*`);
    pendingObdDemands.slice(0, 12).forEach(([id, d]) => {
      lines.push(` - ${d.vehicleNo} (${id}) | Route ${d.route || 'ALL'} | ${d.qty} bags | Stage: ${d.stage}`);
    });
  }

  if (activePipeline.length > 0) {
    lines.push(`\n*MILL PIPELINE INCOMING:*`);
    activePipeline.slice(0, 8).forEach((b) => {
      const rem = Math.max(0, b.expectedQty - b.receivedQty);
      lines.push(` - ${b.productDescription} (${b.materialCode}): +${rem} bags | ETA: ${b.etaTime || 'Today'} (${b.millLine || 'Mill'})`);
    });
  }

  if (params.activityLog.length > 0) {
    lines.push(`\n*RECENT ACTIONS:*`);
    params.activityLog.slice(0, 6).forEach((a) => {
      lines.push(` - [${formatDisplayDateTime(a.timestampIso)}] ${a.title}: ${a.detail}`);
    });
  }

  return lines.join('\n');
}

/**
 * Generates deterministic Code-39-like vertical bar widths for compact printable gate/challan barcodes.
 */
const CODE39_PATTERNS: Record<string, string> = {
  '0': '101001101101',
  '1': '110100101011',
  '2': '101100101011',
  '3': '110110010101',
  '4': '101001101011',
  '5': '110100110101',
  '6': '101100110101',
  '7': '101001011011',
  '8': '110100101101',
  '9': '101100101101',
  A: '110101001011',
  B: '101101001011',
  C: '110110100101',
  D: '101011001011',
  E: '110101100101',
  F: '101101100101',
  G: '101010011011',
  H: '110101001101',
  I: '101101001101',
  J: '101011001101',
  K: '110101010011',
  L: '101101010011',
  M: '110110101001',
  N: '101011010011',
  O: '110101101001',
  P: '101101101001',
  Q: '101010110011',
  R: '110101011001',
  S: '101101011001',
  T: '101011011001',
  U: '110010101011',
  V: '100110101011',
  W: '110011010101',
  X: '100101101011',
  Y: '110010110101',
  Z: '100110110101',
  '-': '100101011011',
  '.': '110010101101',
  ' ': '100110101101',
  '*': '100101101101',
};

export function encodeCode39Bars(rawText: string): Array<{ x: number; w: number }> {
  const safe = `*${(rawText || 'GD')
    .toUpperCase()
    .replace(/[^0-9A-Z.\- ]/g, '-')
    .slice(0, 20)}*`;
  const bars: Array<{ x: number; w: number }> = [];
  let x = 0;
  for (const ch of safe) {
    const pat = CODE39_PATTERNS[ch] || CODE39_PATTERNS['-'];
    for (let i = 0; i < pat.length; i++) {
      if (pat[i] === '1') {
        bars.push({ x, w: 1 });
      }
      x += 1;
    }
    x += 1; // inter-character gap
  }
  return bars;
}

export function buildDeterministicMatrix2D(seedText: string, size = 21): boolean[][] {
  const grid: boolean[][] = Array.from({ length: size }, () => Array(size).fill(false));
  const placeFinder = (r0: number, c0: number) => {
    for (let r = 0; r < 7; r++) {
      for (let c = 0; c < 7; c++) {
        const border = r === 0 || r === 6 || c === 0 || c === 6;
        const inner = r >= 2 && r <= 4 && c >= 2 && c <= 4;
        grid[r0 + r][c0 + c] = border || inner;
      }
    }
  };
  placeFinder(0, 0);
  placeFinder(0, size - 7);
  placeFinder(size - 7, 0);

  let h = 2166136261;
  for (let i = 0; i < seedText.length; i++) {
    h ^= seedText.charCodeAt(i);
    h = Math.imul(h, 16777619);
  }
  for (let r = 0; r < size; r++) {
    for (let c = 0; c < size; c++) {
      const inFinder =
        (r < 8 && c < 8) || (r < 8 && c >= size - 8) || (r >= size - 8 && c < 8);
      if (inFinder) continue;
      h ^= r * 31 + c * 17;
      h = Math.imul(h, 16777619);
      grid[r][c] = (h >>> 31) === 1;
    }
  }
  return grid;
}

export function computeElapsedLabel(iso?: string): string {
  if (!iso) return '';
  const ts = new Date(iso).getTime();
  if (Number.isNaN(ts)) return '';
  const diffMin = Math.max(0, Math.floor((Date.now() - ts) / 60000));
  if (diffMin < 60) return `${diffMin}m`;
  const hrs = Math.floor(diffMin / 60);
  const mins = diffMin % 60;
  return `${hrs}h ${mins}m`;
}

/* =========================================================
   12. 1-CLICK WHATSAPP SHARE, UNDER-LOAD TOPUP & BACKORDER SLIP
   ========================================================= */

export function normalizeIndianPhoneForWhatsApp(rawPhone: string): string {
  const digits = (rawPhone || '').replace(/\D/g, '');
  if (!digits) return '';
  if (digits.length === 10) return `91${digits}`;
  if (digits.length === 11 && digits.startsWith('0')) return `91${digits.slice(1)}`;
  if (digits.length >= 11 && digits.length <= 15) return digits;
  return '';
}

export function buildWhatsAppShareUrl(rawPhone: string, message: string): string {
  const normalized = normalizeIndianPhoneForWhatsApp(rawPhone);
  const encoded = encodeURIComponent(message);
  return normalized ? `https://wa.me/${normalized}?text=${encoded}` : `https://wa.me/?text=${encoded}`;
}

export interface UnderLoadTopupCandidate {
  token: string;
  agNo: string;
  drCode: string;
  partyName: string;
  route: string;
  isSameRoute: boolean;
  isAdjacentRoute: boolean;
  availBags: number;
  availMt: number;
  fitScore: number;
}

export function suggestUnderLoadTopupParties(params: {
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  excludedDrTokens: string[];
  capacityMt: number;
  currentMt: number;
  routeFilter?: string;
  adjacentRoutePairs?: AdjacentRoutePair[];
  defaultBagWeightKg?: number;
  agencyRules?: Record<string, AgencyRule>;
  maxResults?: number;
}): UnderLoadTopupCandidate[] {
  const {
    cleanedData,
    archive,
    excludedDrTokens,
    capacityMt,
    currentMt,
    routeFilter = '',
    adjacentRoutePairs = [],
    defaultBagWeightKg = 50,
    agencyRules = {},
    maxResults = 6,
  } = params;

  const freeMt = capacityMt - currentMt;
  if (capacityMt <= 0 || freeMt < 0.35 || currentMt / capacityMt >= 0.9) return [];

  const excludedSet = new Set(excludedDrTokens.map((t) => t.trim().toUpperCase()).filter(Boolean));
  const plannedMap = buildPlannedQtyMap(archive);

  const routeUpper = routeFilter.trim().toUpperCase();
  const adjacentRoutesSet = new Set<string>();
  if (routeUpper && routeUpper !== 'ALL') {
    for (const pair of adjacentRoutePairs) {
      const a = pair.routeA.trim().toUpperCase();
      const b = pair.routeB.trim().toUpperCase();
      if (a === routeUpper && b) adjacentRoutesSet.add(b);
      if (b === routeUpper && a) adjacentRoutesSet.add(a);
    }
  }

  const byParty = new Map<
    string,
    {
      token: string;
      agNo: string;
      drCode: string;
      partyName: string;
      route: string;
      availBags: number;
      availKg: number;
    }
  >();

  for (const row of cleanedData) {
    const open = Number(row.openQuantity) || 0;
    if (open <= 0) continue;
    const drUpper = (row.drCode || '').trim().toUpperCase();
    const soUpper = (row.salesOrder || '').trim().toUpperCase();
    const matUpper = (row.productCode || '').trim().toUpperCase();
    const posUpper = (row.posCode || '').trim().toUpperCase();
    const agNo = extractAgency(row.agency, row.partyName);
    if (
      (drUpper && excludedSet.has(drUpper)) ||
      (posUpper && excludedSet.has(posUpper)) ||
      (agNo && excludedSet.has(agNo.toUpperCase()))
    ) {
      continue;
    }
    if (drUpper && agencyRules[drUpper]?.status === 'HOLD') continue;

    const key = buildOrderPlanKey(
      drUpper,
      soUpper,
      matUpper,
      row.agency,
      posUpper,
      row.partyName
    );
    const already = key ? plannedMap.get(key) || 0 : 0;
    let avail = 0;
    if (already >= open) {
      if (key) plannedMap.set(key, already - open);
    } else {
      avail = open - already;
      if (key) plannedMap.set(key, 0);
    }
    if (avail <= 0) continue;

    const pKey = drUpper || posUpper || agNo.toUpperCase() || row.partyName.trim().toUpperCase();
    if (!pKey) continue;
    const { kg } = parseUnitWeightKg(row.productDescription, defaultBagWeightKg);
    const existing = byParty.get(pKey);
    if (existing) {
      existing.availBags += avail;
      existing.availKg += avail * kg;
      if (!existing.agNo && agNo) existing.agNo = agNo;
    } else {
      byParty.set(pKey, {
        token: agNo || posUpper || row.drCode.trim() || row.salesOrder.trim(),
        agNo,
        drCode: row.drCode.trim(),
        partyName: row.partyName.trim(),
        route: row.route.trim(),
        availBags: avail,
        availKg: avail * kg,
      });
    }
  }

  const candidates: UnderLoadTopupCandidate[] = [];
  for (const item of byParty.values()) {
    const availMt = item.availKg / 1000;
    if (availMt <= 0.1 || availMt > freeMt * 1.12) continue;

    const itemRouteUpper = item.route.trim().toUpperCase();
    const isSameRoute =
      !routeUpper ||
      routeUpper === 'ALL' ||
      routeMatches(item.route, routeFilter);
    const isAdjacentRoute = !isSameRoute && adjacentRoutesSet.has(itemRouteUpper);
    if (routeUpper && routeUpper !== 'ALL' && !isSameRoute && !isAdjacentRoute) {
      continue;
    }

    const isPriority = agencyRules[item.drCode.toUpperCase()]?.status === 'PRIORITY';
    // Prefer same-route parties that fill close to freeMt without exceeding it
    const overshootPenalty = availMt > freeMt ? (availMt - freeMt) * 3 : 0;
    const fitDiff = Math.abs(freeMt - availMt);
    const fitScore =
      (isSameRoute ? 100 : 45) +
      (isPriority ? 25 : 0) +
      Math.max(0, 30 - fitDiff * 6) -
      overshootPenalty * 10;

    candidates.push({
      token: item.token,
      agNo: item.agNo,
      drCode: item.drCode,
      partyName: item.partyName,
      route: item.route,
      isSameRoute,
      isAdjacentRoute,
      availBags: item.availBags,
      availMt,
      fitScore,
    });
  }

  return candidates.sort((a, b) => b.fitScore - a.fitScore).slice(0, maxResults);
}

export function buildBatchBackorderSummaryText(rows: PartialMaterialRow[]): string {
  if (rows.length === 0) return '';
  const byParty = new Map<string, { partyName: string; drCode: string; lines: PartialMaterialRow[] }>();
  for (const r of rows) {
    const k = `${r.drCode}||${r.partyName}`;
    const existing = byParty.get(k);
    if (existing) {
      existing.lines.push(r);
    } else {
      byParty.set(k, { partyName: r.partyName, drCode: r.drCode, lines: [r] });
    }
  }

  const blocks: string[] = [
    `*GAADIDISPATCH BACKORDER / SHORT MATERIAL NOTICE (${byParty.size} Parties)*`,
    '----------------------------------------',
  ];
  for (const grp of byParty.values()) {
    blocks.push(`*${grp.partyName}* (${grp.drCode || '-'})`);
    for (const ln of grp.lines) {
      blocks.push(
        `  • SO ${ln.salesOrder || '-'} [${ln.vehicleNo}]: ${ln.productDescription} — Planned ${ln.plannedQty}/${ln.originalPendingQty} bags | *Balance: ${ln.reducedQty} bags*${ln.reason ? ` (${ln.reason})` : ''}`
      );
    }
  }
  return blocks.join('\n');
}

/* =========================================================
   13. SAP VL06O / BILLING EXCEL AUTO-RECONCILER
   ========================================================= */

function normalizeSapDocKey(val: string | number | null | undefined): string {
  const up = String(val ?? '').trim().toUpperCase();
  if (!up) return '';
  if (/^\d+$/.test(up)) {
    return up.replace(/^0+/, '') || '0';
  }
  return up;
}

function parseObdTokenSet(raw: string | undefined): Set<string> {
  const out = new Set<string>();
  const parts = String(raw || '')
    .split(/[,;\s/]+/)
    .map((p) => normalizeSapDocKey(p))
    .filter(Boolean);
  for (const p of parts) out.add(p);
  return out;
}

export function reconcileSapBillingAgainstArchive(
  sapLines: SapBillingExcelLine[],
  archive: ArchiveRecord[],
  fileName: string,
  meta?: {
    detectedQtyHeader?: string;
    detectedSoHeader?: string;
    detectedObdHeader?: string;
    detectedMatHeader?: string;
  }
): SapBillingReconcileResult {
  interface SapDeliveryBucket {
    id: number;
    obdNo: string;
    normObd: string;
    normSo: string;
    normDr: string;
    normMat: string;
    normVeh: string;
    totalQty: number;
    remainingQty: number;
    rowIndices: number[];
    consumed: boolean;
  }

  // Group SAP lines into per-delivery (OBD + SO + Material) buckets so two partial deliveries
  // on the same Sales Order (e.g. 180 on Truck A + 20 on Truck B) are NOT blindly summed into 200!
  const deliveryBucketMap = new Map<string, SapDeliveryBucket>();
  const sapHasMaterialCodes = sapLines.some((s) => Boolean(normalizeSkuKey(s.materialCode)));

  sapLines.forEach((s, idx) => {
    const obd = (s.obdNo || '').trim().toUpperCase();
    const normObd = normalizeSapDocKey(obd);
    const normSo = normalizeSapDocKey(s.salesOrder);
    const normDr = normalizeSapDocKey(s.drCode);
    const normMat = normalizeSkuKey(s.materialCode);
    const normVeh = (s.vehicleNo || '').trim().toUpperCase().replace(/\s+/g, '');
    const qty = Math.max(0, Number(s.billedQty) || 0);

    // Group rows belonging to the exact same OBD + SO + Material (e.g. batch split lines inside 1 delivery)
    const bucketKey = `${normObd || `ROW_${idx}`}||${normSo}||${normDr}||${normMat}`;
    let bucket = deliveryBucketMap.get(bucketKey);
    if (!bucket) {
      bucket = {
        id: deliveryBucketMap.size,
        obdNo: obd,
        normObd,
        normSo,
        normDr,
        normMat,
        normVeh,
        totalQty: qty,
        remainingQty: qty,
        rowIndices: [idx],
        consumed: false,
      };
      deliveryBucketMap.set(bucketKey, bucket);
    } else {
      bucket.totalQty += qty;
      bucket.remainingQty += qty;
      bucket.rowIndices.push(idx);
      if (!bucket.normVeh && normVeh) bucket.normVeh = normVeh;
    }
  });

  const allBuckets = Array.from(deliveryBucketMap.values());
  const matchedRowIndices = new Set<number>();

  // Group archive by demandId and aggregate per SO+Material inside each demand
  const demandBuckets = new Map<
    string,
    {
      demandId: string;
      vehicleNo: string;
      normVeh: string;
      colorCode: string;
      route: string;
      status: string;
      existingObd: string;
      existingObdSet: Set<string>;
      records: ArchiveRecord[];
    }
  >();

  for (const rec of archive) {
    const did = (rec.demandId || '').trim();
    if (!did) continue;
    let b = demandBuckets.get(did);
    if (!b) {
      const existingObd = rec.sapObdNo || '';
      b = {
        demandId: did,
        vehicleNo: rec.vehicleNo,
        normVeh: (rec.vehicleNo || '').trim().toUpperCase().replace(/\s+/g, ''),
        colorCode: rec.colorCode,
        route: rec.route,
        status: rec.status || 'Planned',
        existingObd,
        existingObdSet: parseObdTokenSet(existingObd),
        records: [],
      };
      demandBuckets.set(did, b);
    }
    if (rec.sapObdNo) {
      if (!b.existingObd) b.existingObd = rec.sapObdNo;
      parseObdTokenSet(rec.sapObdNo).forEach((tok) => b!.existingObdSet.add(tok));
    }
    b.records.push(rec);
  }

  // Prioritize demands that already have an existing OBD punched so they claim their exact OBD first
  const orderedDemands = Array.from(demandBuckets.values()).sort((a, b) => {
    const aHas = a.existingObdSet.size > 0 ? 1 : 0;
    const bHas = b.existingObdSet.size > 0 ? 1 : 0;
    return bHas - aHas;
  });

  const demandMatches: SapBillingDemandMatch[] = [];
  const mismatches: SapBillingQtyMismatch[] = [];

  orderedDemands.forEach((b) => {
    const lineGroups = new Map<
      string,
      {
        salesOrder: string;
        normSo: string;
        drCode: string;
        normDr: string;
        partyName: string;
        materialCode: string;
        productDescription: string;
        normMat: string;
        plannedQty: number;
      }
    >();

    for (const r of b.records) {
      const so = (r.salesOrder || '').trim().toUpperCase();
      const normSo = normalizeSapDocKey(so);
      const dr = (r.drCode || '').trim().toUpperCase();
      const normDr = normalizeSapDocKey(dr);
      const normMat = normalizeSkuKey(r.materialCode);
      const gk = `${normSo}||${normDr}||${normMat}`;
      const existing = lineGroups.get(gk);
      if (!existing) {
        lineGroups.set(gk, {
          salesOrder: so,
          normSo,
          drCode: dr,
          normDr,
          partyName: r.partyName,
          materialCode: r.materialCode,
          productDescription: r.productDescription,
          normMat,
          plannedQty: Number(r.qty) || 0,
        });
      } else {
        existing.plannedQty += Number(r.qty) || 0;
      }
    }

    const obdsForDemand = new Set<string>();
    let matchedLines = 0;
    let totalPlanned = 0;
    let totalBilled = 0;
    let anyMismatch = false;

    lineGroups.forEach((lg) => {
      totalPlanned += lg.plannedQty;

      // 1. Find candidate unconsumed SAP delivery buckets for this exact line
      let candidates: SapDeliveryBucket[] = [];

      if (lg.normSo && lg.normMat) {
        candidates = allBuckets.filter(
          (sb) => !sb.consumed && sb.normSo === lg.normSo && sb.normMat === lg.normMat
        );
      }

      // 2. Only fall back to SO-only match when the SAP file has NO Material codes (header-level VL06O)
      if (candidates.length === 0 && lg.normSo && !sapHasMaterialCodes) {
        candidates = allBuckets.filter(
          (sb) => !sb.consumed && sb.normSo === lg.normSo && !sb.normMat
        );
      }

      // 3. Fallback to DR + Material when SO is missing on either side
      if (candidates.length === 0 && lg.normDr && lg.normMat) {
        candidates = allBuckets.filter(
          (sb) =>
            !sb.consumed &&
            sb.normDr === lg.normDr &&
            sb.normMat === lg.normMat &&
            (!lg.normSo || !sb.normSo || sb.normSo === lg.normSo)
        );
      }

      if (candidates.length === 0) return;

      // Narrow candidates cleanly when multiple deliveries exist for the same SO+Material:
      // Priority A: matches demand's existing punched OBD No
      let picked: SapDeliveryBucket[] = [];
      if (b.existingObdSet.size > 0) {
        const byObd = candidates.filter((sb) => sb.normObd && b.existingObdSet.has(sb.normObd));
        if (byObd.length > 0) picked = byObd;
      }

      // Priority B: matches demand's Vehicle No (if SAP file has Vehicle column)
      if (picked.length === 0 && b.normVeh) {
        const byVeh = candidates.filter(
          (sb) =>
            sb.normVeh &&
            (sb.normVeh === b.normVeh ||
              sb.normVeh.endsWith(b.normVeh.slice(-4)) && b.normVeh.length >= 4)
        );
        if (byVeh.length > 0) picked = byVeh;
      }

      // Priority C: If we still have multiple distinct OBDs/buckets AND one single bucket matches plannedQty
      // (e.g. Truck A planned 80 & OBD1 billed 80 while OBD2 has residual 20 on another truck), pick the matching bucket instead of summing 80+20=100!
      const poolToRefine = picked.length > 0 ? picked : candidates;
      if (poolToRefine.length > 1) {
        const distinctObds = new Set(poolToRefine.map((sb) => sb.normObd).filter(Boolean));
        if (picked.length === 0 || distinctObds.size > 1 || b.existingObdSet.size <= 1) {
          const exactMatch = poolToRefine.find(
            (sb) => Math.abs(sb.totalQty - lg.plannedQty) < 0.001
          );
          if (exactMatch) {
            picked = [exactMatch];
          } else if (picked.length === 0) {
            const sortedByDiff = [...poolToRefine].sort(
              (a, c) =>
                Math.abs(a.totalQty - lg.plannedQty) - Math.abs(c.totalQty - lg.plannedQty)
            );
            picked = [sortedByDiff[0]];
          }
        }
      }

      if (picked.length === 0) {
        picked = candidates;
      }

      let lineBilledQty = 0;
      const lineObds = new Set<string>();
      const rowTraceParts: string[] = [];
      for (const sb of picked) {
        sb.consumed = true;
        lineBilledQty += sb.totalQty;
        if (sb.obdNo) {
          lineObds.add(sb.obdNo);
          obdsForDemand.add(sb.obdNo);
        }
        sb.rowIndices.forEach((ri) => {
          matchedRowIndices.add(ri);
          const srcLine = sapLines[ri];
          if (srcLine) {
            rowTraceParts.push(
              `Row ${srcLine.rowNum}${srcLine.obdNo ? ` (${srcLine.obdNo})` : ''}: ${srcLine.billedQty}`
            );
          }
        });
      }

      matchedLines += 1;
      totalBilled += lineBilledQty;
      if (lineBilledQty > 0 && Math.abs(lineBilledQty - lg.plannedQty) >= 0.001) {
        anyMismatch = true;
        mismatches.push({
          demandId: b.demandId,
          vehicleNo: b.vehicleNo,
          colorCode: b.colorCode,
          salesOrder: lg.salesOrder,
          drCode: lg.drCode,
          partyName: lg.partyName,
          materialCode: lg.materialCode,
          productDescription: lg.productDescription,
          plannedQty: lg.plannedQty,
          sapBilledQty: Math.round(lineBilledQty * 100) / 100,
          diffQty: Math.round((lineBilledQty - lg.plannedQty) * 100) / 100,
          obdNo: Array.from(lineObds).join(', '),
          matchedRowDetails: rowTraceParts.join(' + '),
        });
      }
    });

    if (matchedLines > 0) {
      demandMatches.push({
        demandId: b.demandId,
        vehicleNo: b.vehicleNo,
        colorCode: b.colorCode,
        route: b.route,
        currentStatus: b.status,
        existingObdNo: b.existingObd,
        suggestedObdNos: Array.from(obdsForDemand),
        matchedLines,
        totalLines: lineGroups.size,
        plannedQty: totalPlanned,
        sapBilledQty: Math.round(totalBilled * 100) / 100,
        hasMismatch: anyMismatch,
      });
    }
  });

  const unmatchedSapRows = sapLines.filter((_, i) => !matchedRowIndices.has(i));
  const readyToPunchCount = demandMatches.filter(
    (d) => d.suggestedObdNos.length > 0 && !d.existingObdNo
  ).length;

  return {
    fileName,
    totalSapRows: sapLines.length,
    demandMatches,
    readyToPunchCount,
    mismatches,
    unmatchedSapRows,
    detectedQtyHeader: meta?.detectedQtyHeader,
    detectedSoHeader: meta?.detectedSoHeader,
    detectedObdHeader: meta?.detectedObdHeader,
    detectedMatHeader: meta?.detectedMatHeader,
  };
}

/* =========================================================
   14. TRANSPORTER FREIGHT & KANTA SETTLEMENT LEDGER
   ========================================================= */

export function buildTransporterFreightLedger(params: {
  archive: ArchiveRecord[];
  demandMeta: Record<string, DemandLogisticsMeta>;
  vehicleDirectory: VehicleDirectoryEntry[];
  defaultBagWeightKg?: number;
}): FreightSettlementRow[] {
  const bagKg = params.defaultBagWeightKg && params.defaultBagWeightKg > 0 ? params.defaultBagWeightKg : 50;
  const dirByVeh = new Map<string, VehicleDirectoryEntry>();
  for (const v of params.vehicleDirectory) {
    const k = v.vehicleNo.trim().toUpperCase().replace(/\s+/g, '');
    if (k && !dirByVeh.has(k)) dirByVeh.set(k, v);
  }

  const byDemand = new Map<
    string,
    {
      demandId: string;
      dateTime: string;
      vehicleNo: string;
      colorCode: string;
      route: string;
      sapObdNo: string;
      totalBags: number;
      totalKg: number;
    }
  >();

  for (const rec of params.archive) {
    const did = (rec.demandId || '').trim();
    if (!did) continue;
    const q = Number(rec.qty) || 0;
    const { kg } = parseUnitWeightKg(rec.productDescription || rec.materialCode, bagKg);
    let b = byDemand.get(did);
    if (!b) {
      b = {
        demandId: did,
        dateTime: rec.dateTime,
        vehicleNo: (rec.vehicleNo || '').trim().toUpperCase(),
        colorCode: (rec.colorCode || '').trim().toUpperCase(),
        route: (rec.route || '').trim(),
        sapObdNo: rec.sapObdNo || '',
        totalBags: 0,
        totalKg: 0,
      };
      byDemand.set(did, b);
    }
    b.totalBags += q;
    b.totalKg += q * kg;
    if (rec.sapObdNo && !b.sapObdNo) b.sapObdNo = rec.sapObdNo;
    if (rec.route && b.route && rec.route !== b.route && b.route !== 'MULTI') {
      b.route = 'MULTI';
    } else if (rec.route && !b.route) {
      b.route = rec.route;
    }
  }

  const rows: FreightSettlementRow[] = [];
  byDemand.forEach((b) => {
    const meta = getDemandMetaEntry(params.demandMeta, b.demandId);
    const dir = dirByVeh.get(b.vehicleNo.replace(/\s+/g, ''));
    const plannedMt = Math.round((b.totalKg / 1000) * 100) / 100;
    const kantaNetMt = Math.max(0, Number(meta?.kantaNetMt) || 0);
    const varianceKg = kantaNetMt > 0 ? Math.round((kantaNetMt - plannedMt) * 1000) : 0;

    const effectiveMt = kantaNetMt > 0 ? kantaNetMt : plannedMt;
    const resolvedFreightMode =
      meta?.freightMode || dir?.freightMode || 'FIXED';
    const resolvedFreightRate =
      meta?.freightRate !== undefined && Number(meta.freightRate) > 0
        ? Number(meta.freightRate)
        : dir?.freightRate && Number(dir.freightRate) > 0
        ? Number(dir.freightRate)
        : 0;
    const masterSuggestedFreight = dir
      ? dir.freightMode === 'PER_MT'
        ? Math.round((Number(dir.freightRate) || 0) * effectiveMt)
        : dir.freightMode === 'PER_BAG'
        ? Math.round((Number(dir.freightRate) || 0) * 20 * effectiveMt)
        : Math.round(Number(dir.freightRate) || 0)
      : 0;

    const baseFreight =
      meta?.freightAmount !== undefined && Number(meta.freightAmount) > 0
        ? Math.round(Number(meta.freightAmount))
        : resolvedFreightRate > 0 && resolvedFreightMode !== 'FIXED'
        ? resolvedFreightMode === 'PER_MT'
          ? Math.round(resolvedFreightRate * effectiveMt)
          : Math.round(resolvedFreightRate * 20 * effectiveMt)
        : resolvedFreightRate > 0 && resolvedFreightMode === 'FIXED'
        ? Math.round(resolvedFreightRate)
        : masterSuggestedFreight;
    const detentionHours = Math.max(0, Number(meta?.detentionHours) || 0);
    const detentionCharge = Math.max(0, Math.round(Number(meta?.detentionCharge) || 0));
    const freightAdjustment = Math.round(Number(meta?.freightAdjustment) || 0);
    const netPayable = Math.max(0, baseFreight + detentionCharge + freightAdjustment);

    rows.push({
      demandId: b.demandId,
      dateTime: b.dateTime,
      vehicleNo: b.vehicleNo,
      colorCode: b.colorCode,
      route: b.route || 'ALL',
      transporterName: meta?.transporterName || dir?.transporterName || '',
      driverName: meta?.driverName || dir?.driverName || '',
      driverMobile: meta?.driverMobile || dir?.driverMobile || '',
      lrChallanNo: meta?.lrChallanNo || '',
      kantaSlipNo: meta?.kantaSlipNo || '',
      dockStage: meta?.dockStage || 'PLANNED',
      sapObdNo: b.sapObdNo,
      totalBags: b.totalBags,
      plannedMt,
      kantaNetMt,
      varianceKg,
      baseFreight,
      freightMode: resolvedFreightMode,
      freightRate: resolvedFreightRate,
      masterSuggestedFreight,
      detentionHours,
      detentionCharge,
      freightAdjustment,
      netPayable,
      settlementStatus: meta?.freightSettlementStatus || 'PENDING',
      freightBillNo: meta?.freightBillNo || '',
      remarks: meta?.remarks || '',
    });
  });

  return rows.reverse();
}

/* =========================================================
   15. 1 HEAVY TRUCK vs 2 MINI TRUCKS COST & SPLIT OPTIMIZER
   ========================================================= */

export function compareHeavyVsSplitTruckOptions(params: {
  totalMt: number;
  totalBags: number;
  heavyCapMt?: number;
  smallCapMt?: number;
  heavyFreightInr?: number;
  smallFreightEachInr?: number;
}): TruckSplitCostComparison {
  const totalMt = Math.max(0, Number(params.totalMt) || 0);
  const totalBags = Math.max(0, Number(params.totalBags) || 0);
  const heavyCapMt = Math.max(1, Number(params.heavyCapMt) || 16);
  const smallCapMt = Math.max(1, Number(params.smallCapMt) || 9);
  const heavyFreight = Math.max(0, Math.round(Number(params.heavyFreightInr) || 14500));
  const smallFreightEach = Math.max(0, Math.round(Number(params.smallFreightEachInr) || 9200));

  const heavyUtil = Math.round((totalMt / heavyCapMt) * 100);
  const heavyOverload = Math.max(0, Math.round((totalMt - heavyCapMt) * 100) / 100);
  const heavyCostPerMt = totalMt > 0 ? Math.round(heavyFreight / totalMt) : 0;
  const heavyCostPerBag = totalBags > 0 ? Math.round((heavyFreight / totalBags) * 10) / 10 : 0;

  const smallTrucksNeeded = Math.max(2, Math.ceil((totalMt || 0.01) / smallCapMt));
  const totalSplitCap = smallTrucksNeeded * smallCapMt;
  const splitUtil = totalSplitCap > 0 ? Math.round((totalMt / totalSplitCap) * 100) : 0;
  const splitFreightTotal = smallTrucksNeeded * smallFreightEach;
  const splitCostPerMt = totalMt > 0 ? Math.round(splitFreightTotal / totalMt) : 0;
  const splitCostPerBag = totalBags > 0 ? Math.round((splitFreightTotal / totalBags) * 10) / 10 : 0;

  const heavyIsOverloaded = heavyOverload > 0.05;
  let recommended: TruckSplitCostComparison['recommended'] = 'HEAVY';
  let savingsInr = Math.abs(splitFreightTotal - heavyFreight);
  let reason = '';

  if (heavyIsOverloaded) {
    recommended = 'SPLIT';
    reason = `1 Heavy (${heavyCapMt}T) +${heavyOverload.toFixed(2)} MT overload hai; ${smallTrucksNeeded} × ${smallCapMt}T trucks legal fit (${splitUtil}% util) denge.`;
  } else if (splitFreightTotal < heavyFreight) {
    recommended = 'SPLIT';
    reason = `${smallTrucksNeeded} × ${smallCapMt}T trucks ₹${savingsInr.toLocaleString()} sasta pad raha hai (₹${splitCostPerBag}/bag vs ₹${heavyCostPerBag}/bag).`;
  } else if (heavyFreight < splitFreightTotal) {
    recommended = 'HEAVY';
    reason = `1 Heavy (${heavyCapMt}T) ₹${savingsInr.toLocaleString()} bachat karta hai (₹${heavyCostPerBag}/bag vs ₹${splitCostPerBag}/bag, ${heavyUtil}% load).`;
  } else {
    recommended = 'TIE';
    savingsInr = 0;
    reason = `Dono options lagbhag barabar freight (₹${heavyFreight.toLocaleString()}) par hain.`;
  }

  return {
    totalMt: Math.round(totalMt * 100) / 100,
    totalBags,
    heavyOption: {
      label: `1 × ${heavyCapMt}T Truck`,
      trucksCount: 1,
      capacityMtEach: heavyCapMt,
      utilizationPct: heavyUtil,
      isOverloaded: heavyIsOverloaded,
      overloadMt: heavyOverload,
      estimatedFreightInr: heavyFreight,
      costPerMtInr: heavyCostPerMt,
      costPerBagInr: heavyCostPerBag,
    },
    splitOption: {
      label: `${smallTrucksNeeded} × ${smallCapMt}T Chhoti Gaadi`,
      trucksCount: smallTrucksNeeded,
      capacityMtEach: smallCapMt,
      utilizationPct: splitUtil,
      isOverloaded: false,
      overloadMt: 0,
      estimatedFreightInr: splitFreightTotal,
      costPerMtInr: splitCostPerMt,
      costPerBagInr: splitCostPerBag,
    },
    recommended,
    savingsInr,
    reason,
  };
}

export function buildLoadingChecklistItems(params: {
  matrix: DemandMatrixData;
  materialSlocs: Record<string, string>;
}): Array<{
  checkKey: string;
  loadStep: number;
  dropStopNo: number;
  sloc: string;
  partyName: string;
  drCode: string;
  agNo: string;
  materialCode: string;
  productDescription: string;
  qty: number;
}> {
  const stops = buildReverseLoadingPlan({
    matrix: params.matrix,
    materialSlocs: params.materialSlocs,
  });
  const flat: Array<{
    checkKey: string;
    loadStep: number;
    dropStopNo: number;
    sloc: string;
    partyName: string;
    drCode: string;
    agNo: string;
    materialCode: string;
    productDescription: string;
    qty: number;
  }> = [];

  for (const st of stops) {
    const stopTag = st.drCode || st.agNo || String(st.dropStopNo);
    for (const grp of st.slocGroups) {
      for (const item of grp.items) {
        flat.push({
          checkKey: `${stopTag}::${item.materialCode.trim().toUpperCase()}`,
          loadStep: st.loadStep,
          dropStopNo: st.dropStopNo,
          sloc: grp.sloc,
          partyName: st.partyName,
          drCode: st.drCode,
          agNo: st.agNo,
          materialCode: item.materialCode,
          productDescription: item.productDescription,
          qty: item.qty,
        });
      }
    }
  }
  return flat;
}

/* =========================================================
   16. EOD FG STOCK VARIANCE CHECK & FULL JSON WORKSPACE BACKUP
   ========================================================= */

export interface EodFgVarianceSummary {
  openingBags: number;
  producedTodayBags: number;
  currentClosingFgBags: number;
  dispatchedPlannedBags: number;
  sapPunchedBags: number;
  expectedClosingBags: number;
  physicalVsExpectedDiffBags: number;
  hasOpeningBaseline: boolean;
}

export function computeEodFgVarianceSummary(params: {
  openingBaselineBags?: number;
  fgStock: FgStockItem[];
  productionReceipts: FgProductionReceipt[];
  archive: ArchiveRecord[];
}): EodFgVarianceSummary {
  const todayIso = localDateIso();
  const currentClosingFgBags = params.fgStock.reduce(
    (s, f) => s + Math.max(0, Number(f.stockQty) || 0),
    0
  );
  const producedTodayBags = params.productionReceipts
    .filter((r) => r.dateIso === todayIso)
    .reduce((s, r) => s + Math.max(0, Number(r.producedQty) || 0), 0);

  let dispatchedPlannedBags = 0;
  let sapPunchedBags = 0;
  for (const rec of params.archive) {
    const q = Math.max(0, Number(rec.qty) || 0);
    if (q <= 0) continue;
    dispatchedPlannedBags += q;
    const st = (rec.status || '').toUpperCase();
    if (st.includes('PUNCHED') || (rec.sapObdNo || '').trim()) {
      sapPunchedBags += q;
    }
  }

  const hasOpeningBaseline =
    typeof params.openingBaselineBags === 'number' && params.openingBaselineBags > 0;
  const openingBags = hasOpeningBaseline
    ? Math.max(0, Number(params.openingBaselineBags) || 0)
    : currentClosingFgBags;

  const expectedClosingBags = Math.max(
    0,
    openingBags + producedTodayBags - dispatchedPlannedBags
  );
  const physicalVsExpectedDiffBags = currentClosingFgBags - expectedClosingBags;

  return {
    openingBags,
    producedTodayBags,
    currentClosingFgBags,
    dispatchedPlannedBags,
    sapPunchedBags,
    expectedClosingBags,
    physicalVsExpectedDiffBags,
    hasOpeningBaseline,
  };
}

export interface WorkspaceFullBackupJson {
  app: 'GaadiDispatch';
  schemaVersion: 1;
  exportedAtIso: string;
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  fgStock: FgStockItem[];
  demandMeta: Record<string, DemandLogisticsMeta>;
  opsConfig: WorkspaceOpsConfig;
  colorCounter: number;
  defaultBagWeightKg: number;
  fgDeductionMode: FgDeductionMode;
}

export function buildFullWorkspaceJsonPayload(params: {
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  fgStock: FgStockItem[];
  demandMeta: Record<string, DemandLogisticsMeta>;
  opsConfig: WorkspaceOpsConfig;
  colorCounter: number;
  defaultBagWeightKg: number;
  fgDeductionMode: FgDeductionMode;
}): string {
  const payload: WorkspaceFullBackupJson = {
    app: 'GaadiDispatch',
    schemaVersion: 1,
    exportedAtIso: new Date().toISOString(),
    cleanedData: params.cleanedData,
    archive: params.archive,
    fgStock: params.fgStock,
    demandMeta: params.demandMeta,
    opsConfig: params.opsConfig,
    colorCounter: params.colorCounter,
    defaultBagWeightKg: params.defaultBagWeightKg,
    fgDeductionMode: params.fgDeductionMode,
  };
  return JSON.stringify(payload, null, 2);
}

export function parseFullWorkspaceJsonPayload(rawJson: string): WorkspaceFullBackupJson | null {
  try {
    const parsed = JSON.parse(rawJson) as Partial<WorkspaceFullBackupJson>;
    if (!parsed || parsed.app !== 'GaadiDispatch' || !Array.isArray(parsed.archive)) {
      return null;
    }
    return {
      app: 'GaadiDispatch',
      schemaVersion: 1,
      exportedAtIso: typeof parsed.exportedAtIso === 'string' ? parsed.exportedAtIso : new Date().toISOString(),
      cleanedData: Array.isArray(parsed.cleanedData) ? parsed.cleanedData : [],
      archive: Array.isArray(parsed.archive) ? parsed.archive : [],
      fgStock: Array.isArray(parsed.fgStock) ? parsed.fgStock : [],
      demandMeta:
        parsed.demandMeta && typeof parsed.demandMeta === 'object' ? parsed.demandMeta : {},
      opsConfig:
        parsed.opsConfig && typeof parsed.opsConfig === 'object'
          ? {
              ...createEmptyWorkspaceOpsConfig(),
              ...parsed.opsConfig,
              customBuilder: normalizeCustomBuilderConfig(parsed.opsConfig.customBuilder),
            }
          : createEmptyWorkspaceOpsConfig(),
      colorCounter: Number(parsed.colorCounter) || 0,
      defaultBagWeightKg: Number(parsed.defaultBagWeightKg) || 50,
      fgDeductionMode:
        parsed.fgDeductionMode === 'ALL_ARCHIVE' || parsed.fgDeductionMode === 'NONE'
          ? parsed.fgDeductionMode
          : 'UNPUNCHED',
    };
  } catch {
    return null;
  }
}

/* =========================================================
   17. CREDIT-BLOCK ALERT LOOKUP, GATE QUEUE & MONTHLY MIS
   ========================================================= */

export interface CreditAlertInfo {
  creditBlock: string;
  overdueDays: number;
  overdueAmount: number;
  drCode: string;
  partyName: string;
}

export function buildCreditAlertLookup(
  cleanedData: CleanedOrderRow[]
): Map<string, CreditAlertInfo> {
  const map = new Map<string, CreditAlertInfo>();
  for (const row of cleanedData) {
    const cb = (row.creditBlock || '').trim();
    const od = Math.max(0, Number(row.overdueDays) || 0);
    const oa = Math.max(0, Number(row.overdueAmount) || 0);
    if (!cb && od <= 0 && oa <= 0) continue;

    const info: CreditAlertInfo = {
      creditBlock: cb || (od > 0 ? `Overdue ${od}d` : 'Overdue Amt'),
      overdueDays: od,
      overdueAmount: oa,
      drCode: row.drCode,
      partyName: row.partyName,
    };

    const keys: string[] = [];
    if (row.drCode?.trim()) keys.push(row.drCode.trim().toUpperCase());
    if (row.agency?.trim()) keys.push(row.agency.trim().toUpperCase());
    if (row.posCode?.trim()) keys.push(row.posCode.trim().toUpperCase());
    if (row.salesOrder?.trim()) keys.push(row.salesOrder.trim().toUpperCase());

    for (const k of keys) {
      const prev = map.get(k);
      if (!prev || od > prev.overdueDays || oa > prev.overdueAmount || (cb && !prev.creditBlock)) {
        map.set(k, {
          ...info,
          overdueDays: Math.max(prev?.overdueDays || 0, od),
          overdueAmount: Math.max(prev?.overdueAmount || 0, oa),
          creditBlock: prev?.creditBlock && !cb ? prev.creditBlock : info.creditBlock,
        });
      }
    }
  }
  return map;
}

export function getNextGateTokenNo(queue: GateQueueEntry[] = []): number {
  const todayIso = localDateIso();
  let maxToday = 0;
  for (const q of queue) {
    const qIso = normalizeDateIso(q.reportedAtIso);
    if (!qIso || qIso === todayIso) {
      maxToday = Math.max(maxToday, Number(q.tokenNo) || 0);
    }
  }
  return maxToday + 1;
}

function extractArchiveMonthKey(dateTime: string): string {
  const norm = normalizeDateIso(dateTime);
  if (norm && norm.length >= 7) return norm.slice(0, 7);
  const d = new Date(dateTime);
  if (!Number.isNaN(d.getTime())) {
    const pad = (n: number) => String(n).padStart(2, '0');
    return `${d.getFullYear()}-${pad(d.getMonth() + 1)}`;
  }
  return '';
}

function formatMonthLabel(monthKey: string): string {
  if (!monthKey || monthKey === 'ALL') return 'All Months (Consolidated)';
  const [yr, mo] = monthKey.split('-').map((x) => Number(x));
  if (!yr || !mo) return monthKey;
  const d = new Date(yr, mo - 1, 1);
  return d.toLocaleDateString('en-IN', { month: 'long', year: 'numeric' });
}

export function listAvailableArchiveMonths(archive: ArchiveRecord[]): string[] {
  const set = new Set<string>();
  for (const rec of archive) {
    const mk = extractArchiveMonthKey(rec.dateTime);
    if (mk) set.add(mk);
  }
  return Array.from(set).sort((a, b) => b.localeCompare(a));
}

export function buildMonthlyMisSummary(params: {
  archive: ArchiveRecord[];
  cleanedData: CleanedOrderRow[];
  demandMeta: Record<string, DemandLogisticsMeta>;
  vehicleDirectory: VehicleDirectoryEntry[];
  monthKey: string;
  defaultBagWeightKg: number;
}): MonthlyMisReport {
  const availableMonths = listAvailableArchiveMonths(params.archive);
  const targetMonth = params.monthKey || 'ALL';
  const filteredArchive =
    targetMonth === 'ALL'
      ? params.archive
      : params.archive.filter((r) => extractArchiveMonthKey(r.dateTime) === targetMonth);

  const creditMap = buildCreditAlertLookup(params.cleanedData);

  const settlementRows = buildTransporterFreightLedger({
    archive: filteredArchive,
    demandMeta: params.demandMeta,
    vehicleDirectory: params.vehicleDirectory,
    defaultBagWeightKg: params.defaultBagWeightKg,
  });

  const settlementByDemand = new Map<string, FreightSettlementRow>();
  for (const s of settlementRows) {
    settlementByDemand.set(s.demandId.trim().toUpperCase(), s);
  }

  const demandBuckets = new Map<
    string,
    {
      demandId: string;
      vehicleNo: string;
      route: string;
      totalBags: number;
      plannedMt: number;
      isPunched: boolean;
      isGateOut: boolean;
    }
  >();

  const partyBuckets = new Map<
    string,
    {
      drCode: string;
      agNo: string;
      partyName: string;
      route: string;
      demands: Set<string>;
      totalBags: number;
      totalKg: number;
    }
  >();

  for (const rec of filteredArchive) {
    const q = Math.max(0, Number(rec.qty) || 0);
    if (q <= 0) continue;
    const { kg: uKg } = parseUnitWeightKg(
      rec.productDescription,
      params.defaultBagWeightKg
    );
    const kg = q * uKg;
    const did = rec.demandId.trim();
    const didUp = did.toUpperCase();
    const meta = getDemandMetaEntry(params.demandMeta, did);
    const isPunched =
      Boolean((rec.sapObdNo || '').trim()) ||
      (rec.status || '').trim().toUpperCase().includes('PUNCHED');
    const isGateOut = meta?.dockStage === 'OUT';

    let db = demandBuckets.get(didUp);
    if (!db) {
      db = {
        demandId: did,
        vehicleNo: (rec.vehicleNo || '').trim().toUpperCase(),
        route: (rec.route || '').trim() || 'UNASSIGNED',
        totalBags: 0,
        plannedMt: 0,
        isPunched,
        isGateOut,
      };
      demandBuckets.set(didUp, db);
    } else {
      db.isPunched = db.isPunched || isPunched;
      db.isGateOut = db.isGateOut || isGateOut;
    }
    db.totalBags += q;
    db.plannedMt += kg / 1000;

    const drKey = (rec.drCode || rec.posCode || rec.partyName || 'UNKNOWN').trim().toUpperCase();
    let pb = partyBuckets.get(drKey);
    if (!pb) {
      pb = {
        drCode: (rec.drCode || '').trim().toUpperCase(),
        agNo: (rec.agNo || '').trim().toUpperCase(),
        partyName: rec.partyName || drKey,
        route: (rec.route || '').trim() || 'ALL',
        demands: new Set([didUp]),
        totalBags: 0,
        totalKg: 0,
      };
      partyBuckets.set(drKey, pb);
    } else {
      pb.demands.add(didUp);
      if (!pb.agNo && rec.agNo) pb.agNo = rec.agNo.trim().toUpperCase();
    }
    pb.totalBags += q;
    pb.totalKg += kg;
  }

  const routeMap = new Map<
    string,
    {
      route: string;
      demandsCount: number;
      vehicles: Set<string>;
      totalBags: number;
      plannedMt: number;
      kantaMt: number;
    }
  >();

  const transporterMap = new Map<
    string,
    {
      transporterName: string;
      tripsCount: number;
      vehicles: Set<string>;
      totalBags: number;
      plannedMt: number;
      kantaMt: number;
      baseFreight: number;
      detentionCharge: number;
      freightAdjustment: number;
      netPayable: number;
      settledAmount: number;
      pendingAmount: number;
    }
  >();

  const distinctVehicles = new Set<string>();
  let totalBags = 0;
  let totalPlannedMt = 0;
  let totalKantaMt = 0;
  let sapPunchedCount = 0;
  let gateOutCount = 0;
  let totalBaseFreight = 0;
  let totalDetention = 0;
  let totalAdjustment = 0;
  let totalNetPayable = 0;
  let settledAmount = 0;
  let pendingAmount = 0;

  for (const [didUp, db] of demandBuckets.entries()) {
    const s = settlementByDemand.get(didUp);
    const kantaMt = s ? s.kantaNetMt : 0;
    const planMt = Math.round(db.plannedMt * 100) / 100;
    if (db.vehicleNo) distinctVehicles.add(db.vehicleNo);
    if (db.isPunched) sapPunchedCount += 1;
    if (db.isGateOut) gateOutCount += 1;

    totalBags += db.totalBags;
    totalPlannedMt += planMt;
    totalKantaMt += kantaMt;

    const rtKey = (s?.route || db.route || 'UNASSIGNED').toUpperCase();
    let rm = routeMap.get(rtKey);
    if (!rm) {
      rm = {
        route: s?.route || db.route || 'UNASSIGNED',
        demandsCount: 0,
        vehicles: new Set(),
        totalBags: 0,
        plannedMt: 0,
        kantaMt: 0,
      };
      routeMap.set(rtKey, rm);
    }
    rm.demandsCount += 1;
    if (db.vehicleNo) rm.vehicles.add(db.vehicleNo);
    rm.totalBags += db.totalBags;
    rm.plannedMt += planMt;
    rm.kantaMt += kantaMt;

    const transName = (s?.transporterName || '').trim() || 'Unassigned / Self';
    const transKey = transName.toUpperCase();
    let tm = transporterMap.get(transKey);
    if (!tm) {
      tm = {
        transporterName: transName,
        tripsCount: 0,
        vehicles: new Set(),
        totalBags: 0,
        plannedMt: 0,
        kantaMt: 0,
        baseFreight: 0,
        detentionCharge: 0,
        freightAdjustment: 0,
        netPayable: 0,
        settledAmount: 0,
        pendingAmount: 0,
      };
      transporterMap.set(transKey, tm);
    }
    tm.tripsCount += 1;
    if (db.vehicleNo) tm.vehicles.add(db.vehicleNo);
    tm.totalBags += db.totalBags;
    tm.plannedMt += planMt;
    tm.kantaMt += kantaMt;

    if (s) {
      tm.baseFreight += s.baseFreight;
      tm.detentionCharge += s.detentionCharge;
      tm.freightAdjustment += s.freightAdjustment;
      tm.netPayable += s.netPayable;
      totalBaseFreight += s.baseFreight;
      totalDetention += s.detentionCharge;
      totalAdjustment += s.freightAdjustment;
      totalNetPayable += s.netPayable;
      if (s.settlementStatus === 'SETTLED') {
        tm.settledAmount += s.netPayable;
        settledAmount += s.netPayable;
      } else {
        tm.pendingAmount += s.netPayable;
        pendingAmount += s.netPayable;
      }
    }
  }

  const routes: MonthlyMisRouteRow[] = Array.from(routeMap.values())
    .map((r) => ({
      route: r.route,
      demandsCount: r.demandsCount,
      vehiclesCount: r.vehicles.size,
      totalBags: r.totalBags,
      plannedMt: Math.round(r.plannedMt * 100) / 100,
      kantaMt: Math.round(r.kantaMt * 100) / 100,
      sharePct:
        totalBags > 0 ? Math.round((r.totalBags / totalBags) * 1000) / 10 : 0,
    }))
    .sort((a, b) => b.totalBags - a.totalBags);

  const transporters: MonthlyMisTransporterRow[] = Array.from(transporterMap.values())
    .map((t) => ({
      transporterName: t.transporterName,
      tripsCount: t.tripsCount,
      vehiclesCount: t.vehicles.size,
      totalBags: t.totalBags,
      plannedMt: Math.round(t.plannedMt * 100) / 100,
      kantaMt: Math.round(t.kantaMt * 100) / 100,
      baseFreight: t.baseFreight,
      detentionCharge: t.detentionCharge,
      freightAdjustment: t.freightAdjustment,
      netPayable: t.netPayable,
      settledAmount: t.settledAmount,
      pendingAmount: t.pendingAmount,
    }))
    .sort((a, b) => b.netPayable - a.netPayable || b.totalBags - a.totalBags);

  const parties: MonthlyMisPartyRow[] = Array.from(partyBuckets.values())
    .map((p) => {
      const totalMt = Math.round((p.totalKg / 1000) * 100) / 100;
      const alert =
        creditMap.get(p.drCode) || (p.agNo ? creditMap.get(p.agNo) : undefined);
      return {
        drCode: p.drCode,
        agNo: p.agNo,
        partyName: p.partyName,
        route: p.route,
        demandsCount: p.demands.size,
        totalBags: p.totalBags,
        totalMt,
        sharePct:
          totalBags > 0 ? Math.round((p.totalBags / totalBags) * 1000) / 10 : 0,
        creditBlock: alert?.creditBlock,
        overdueDays: alert?.overdueDays,
      };
    })
    .sort((a, b) => b.totalBags - a.totalBags);

  return {
    monthKey: targetMonth,
    monthLabel: formatMonthLabel(targetMonth),
    availableMonths,
    totalDemands: demandBuckets.size,
    totalVehicles: distinctVehicles.size,
    totalParties: parties.length,
    totalBags,
    totalPlannedMt: Math.round(totalPlannedMt * 100) / 100,
    totalKantaMt: Math.round(totalKantaMt * 100) / 100,
    sapPunchedCount,
    gateOutCount,
    totalBaseFreight,
    totalDetention,
    totalAdjustment,
    totalNetPayable,
    settledAmount,
    pendingAmount,
    routes,
    transporters,
    parties,
  };
}

/* =========================================================
   REPEAT LAST TRIP MATCHER (1-CLICK VEHICLE HISTORY RECALL)
   ========================================================= */

export interface LastTripSuggestion {
  vehicleNo: string;
  lastDemandId: string;
  lastColorCode: string;
  lastDateTime: string;
  lastRoute: string;
  totalPrevParties: number;
  matchingTokens: string[];
  missingTokens: string[];
  totalMatchQty: number;
  totalMatchMt: number;
}

export function findLastTripForVehicle(params: {
  vehicleNo: string;
  archive: ArchiveRecord[];
  cleanedData: CleanedOrderRow[];
  defaultBagWeightKg?: number;
}): LastTripSuggestion | null {
  const normVeh = (params.vehicleNo || '').trim().toUpperCase().replace(/\s+/g, '');
  if (normVeh.length < 4 || params.archive.length === 0) return null;

  const tripBuckets = new Map<
    string,
    {
      demandId: string;
      colorCode: string;
      dateTime: string;
      tsMs: number;
      orderIdx: number;
      records: ArchiveRecord[];
    }
  >();

  params.archive.forEach((rec, idx) => {
    const recVeh = (rec.vehicleNo || '').trim().toUpperCase().replace(/\s+/g, '');
    if (!recVeh || recVeh !== normVeh) return;
    const dId = (rec.demandId || '').trim();
    if (!dId) return;
    const key = dId.toUpperCase();
    const existing = tripBuckets.get(key);
    const tsMs = parseFlexibleDateTimeMs(rec.dateTime) ?? 0;
    if (existing) {
      existing.records.push(rec);
      existing.orderIdx = idx;
      if (tsMs > existing.tsMs) {
        existing.tsMs = tsMs;
        existing.dateTime = rec.dateTime;
      }
    } else {
      tripBuckets.set(key, {
        demandId: dId,
        colorCode: (rec.colorCode || '').trim() || 'C-?',
        dateTime: rec.dateTime,
        tsMs,
        orderIdx: idx,
        records: [rec],
      });
    }
  });

  if (tripBuckets.size === 0) return null;

  const latestTrip = Array.from(tripBuckets.values()).sort((a, b) => {
    if (b.tsMs !== a.tsMs) return b.tsMs - a.tsMs;
    return b.orderIdx - a.orderIdx;
  })[0];

  const orderedTokens: string[] = [];
  const seenTokenKeys = new Set<string>();
  const routeCounts = new Map<string, number>();

  for (const r of latestTrip.records) {
    const rt = (r.route || '').trim().toUpperCase();
    if (rt && rt !== 'ALL' && rt !== 'MULTI') {
      routeCounts.set(rt, (routeCounts.get(rt) || 0) + 1);
    }
    const ag = extractAgency(r.agNo, r.partyName);
    const pos = (r.posCode || '').trim().toUpperCase();
    const dr = (r.drCode || '').trim().toUpperCase();
    const tok = ag || pos || dr;
    if (!tok) continue;
    const tokKey = tok.toUpperCase();
    if (!seenTokenKeys.has(tokKey)) {
      seenTokenKeys.add(tokKey);
      orderedTokens.push(tok);
    }
  }

  if (orderedTokens.length === 0) return null;

  const lastRoute =
    Array.from(routeCounts.entries()).sort((a, b) => b[1] - a[1])[0]?.[0] || '';

  const plannedMap = buildPlannedQtyMap(params.archive);
  const bagKg = params.defaultBagWeightKg || 50;
  const openRows: Array<{
    row: CleanedOrderRow;
    availQty: number;
    unitKg: number;
  }> = [];

  for (const row of params.cleanedData) {
    const rawOpen = Number(row.openQuantity) || 0;
    if (rawOpen <= 0) continue;
    const pk = buildOrderPlanKey(
      row.drCode,
      row.salesOrder,
      row.productCode,
      row.agency,
      row.posCode || '',
      row.partyName
    );
    const already = pk ? plannedMap.get(pk) || 0 : 0;
    let avail = 0;
    if (already >= rawOpen) {
      if (pk) plannedMap.set(pk, already - rawOpen);
    } else {
      avail = rawOpen - already;
      if (pk) plannedMap.set(pk, 0);
    }
    if (avail > 0) {
      openRows.push({
        row,
        availQty: avail,
        unitKg: parseUnitWeightKg(row.productDescription || row.productCode, bagKg).kg,
      });
    }
  }

  const matchingTokens: string[] = [];
  const missingTokens: string[] = [];
  const consumedIds = new Set<string>();
  let totalMatchQty = 0;
  let totalMatchKg = 0;

  for (const tok of orderedTokens) {
    const kRaw = tok.trim().toUpperCase();
    const kClean = kRaw.replace(/[\s-]+/g, '');
    const kDigits = kRaw.replace(/\D+/g, '');
    let matchedQty = 0;
    let matchedKg = 0;

    for (const item of openRows) {
      if (consumedIds.has(item.row.id)) continue;
      const hit = matchesPartyToken(
        item.row.drCode,
        item.row.agency,
        item.row.salesOrder,
        item.row.partyName,
        kRaw,
        kClean,
        kDigits,
        item.row.posCode || '',
        item.row.altDrCode || '',
        true
      );
      if (hit) {
        consumedIds.add(item.row.id);
        matchedQty += item.availQty;
        matchedKg += item.availQty * item.unitKg;
      }
    }

    if (matchedQty > 0) {
      matchingTokens.push(tok);
      totalMatchQty += matchedQty;
      totalMatchKg += matchedKg;
    } else {
      missingTokens.push(tok);
    }
  }

  return {
    vehicleNo: normVeh,
    lastDemandId: latestTrip.demandId,
    lastColorCode: latestTrip.colorCode,
    lastDateTime: latestTrip.dateTime,
    lastRoute,
    totalPrevParties: orderedTokens.length,
    matchingTokens,
    missingTokens,
    totalMatchQty,
    totalMatchMt: Math.round((totalMatchKg / 1000) * 100) / 100,
  };
}

/* =========================================================
   23. DAILY DEMAND PLANNING VS ACTUAL BILLING + VARIANT SHORT
   ========================================================= */

export const DAILY_VARIANCE_REASON_PRESETS = [
  'Matched (Full Billed)',
  'FG Stock Variant Short',
  'SAP OBD Pending (Not Punched)',
  'Truck Capacity Cut / Overload',
  'Party Cancelled / Order Changed',
  'Hold for Mill Batch / Production',
  'Kanta Net Weight Difference',
  'Credit Block / Payment Hold',
  'Manual Dispatch Split',
] as const;

export function buildDailyPlanVsBillingReport(params: {
  archive: ArchiveRecord[];
  demandMeta: Record<string, DemandLogisticsMeta>;
  fgStock?: FgStockItem[];
  fgDeductionMode?: FgDeductionMode;
  fgBaselineAt?: string;
  dateFilter?: string; // 'ALL' or 'YYYY-MM-DD'
  defaultBagWeightKg?: number;
}): DailyPlanVsBillingReport {
  const bagKg = params.defaultBagWeightKg && params.defaultBagWeightKg > 0 ? params.defaultBagWeightKg : 50;
  const fgStockList = params.fgStock || [];
  const hasFgStock = fgStockList.length > 0;
  const liveFgRows = hasFgStock
    ? buildLiveFgBalanceRows({
        cleanedData: [],
        archive: params.archive,
        openingFgStock: fgStockList,
        productionReceipts: [],
        millPipeline: [],
        fgDeductionMode: params.fgDeductionMode || 'UNPUNCHED',
        fgBaselineAt: params.fgBaselineAt || '',
        materialSlocs: {},
      })
    : [];
  const fgReadyBySku = new Map<string, number>();
  for (const r of liveFgRows) {
    const k = normalizeSkuKey(r.materialCode);
    if (k) fgReadyBySku.set(k, r.readyAvailable);
  }

  const availableDatesSet = new Set<string>();
  for (const rec of params.archive) {
    const iso = normalizeDateIso(rec.dateTime) || localDateIso();
    if (iso) availableDatesSet.add(iso);
  }
  const availableDates = Array.from(availableDatesSet).sort((a, b) => b.localeCompare(a));
  const rawFilter = (params.dateFilter || '').trim();
  const effectiveFilter =
    rawFilter === 'ALL'
      ? 'ALL'
      : rawFilter && availableDatesSet.has(rawFilter)
      ? rawFilter
      : availableDates[0] || 'ALL';

  type DemandBucket = {
    demandId: string;
    dateIso: string;
    dateTime: string;
    vehicleNo: string;
    colorCode: string;
    route: string;
    sapObdNo: string;
    statusSet: Set<string>;
    originalOrderBags: number;
    originalOrderKg: number;
    plannedBags: number;
    plannedKg: number;
    actualBilledBags: number;
    actualBilledKg: number;
    shortageReasons: Set<string>;
    skuMap: Map<
      string,
      {
        materialCode: string;
        productDescription: string;
        originalOrderBags: number;
        plannedBags: number;
        actualBilledBags: number;
      }
    >;
  };

  const demandMap = new Map<string, DemandBucket>();

  for (const rec of params.archive) {
    const did = (rec.demandId || '').trim();
    if (!did) continue;
    const dateIso = normalizeDateIso(rec.dateTime) || localDateIso();
    if (effectiveFilter !== 'ALL' && dateIso !== effectiveFilter) continue;

    const plannedQ = Math.max(0, Number(rec.qty) || 0);
    const origRaw = Number(rec.originalPendingQty) || 0;
    const origQ = origRaw > plannedQ ? origRaw : plannedQ;
    const { kg } = parseUnitWeightKg(rec.productDescription || rec.materialCode, bagKg);
    const lineStatus = (rec.status || '').trim();
    const lineHasObd = Boolean((rec.sapObdNo || '').trim());
    const linePunched =
      lineHasObd || /SAP\s*PUNCHED|BILLED/i.test(lineStatus);
    const billedQ = linePunched ? plannedQ : 0;

    let bucket = demandMap.get(did);
    if (!bucket) {
      bucket = {
        demandId: did,
        dateIso,
        dateTime: rec.dateTime,
        vehicleNo: (rec.vehicleNo || '').trim().toUpperCase(),
        colorCode: (rec.colorCode || '').trim().toUpperCase(),
        route: (rec.route || '').trim() || 'ALL',
        sapObdNo: (rec.sapObdNo || '').trim(),
        statusSet: new Set<string>(),
        originalOrderBags: 0,
        originalOrderKg: 0,
        plannedBags: 0,
        plannedKg: 0,
        actualBilledBags: 0,
        actualBilledKg: 0,
        shortageReasons: new Set<string>(),
        skuMap: new Map(),
      };
      demandMap.set(did, bucket);
    }

    if (lineStatus) bucket.statusSet.add(lineStatus);
    if (rec.sapObdNo && !bucket.sapObdNo) bucket.sapObdNo = rec.sapObdNo.trim();
    if (rec.route && bucket.route !== 'MULTI' && bucket.route !== rec.route.trim()) {
      if (bucket.route !== 'ALL') bucket.route = 'MULTI';
      else bucket.route = rec.route.trim();
    }
    if (rec.shortageReason && rec.shortageReason.trim()) {
      bucket.shortageReasons.add(rec.shortageReason.trim());
    }

    bucket.originalOrderBags += origQ;
    bucket.originalOrderKg += origQ * kg;
    bucket.plannedBags += plannedQ;
    bucket.plannedKg += plannedQ * kg;
    bucket.actualBilledBags += billedQ;
    bucket.actualBilledKg += billedQ * kg;

    const skuKey = normalizeSkuKey(rec.materialCode) || rec.materialCode.trim().toUpperCase();
    const prevSku = bucket.skuMap.get(skuKey);
    if (!prevSku) {
      bucket.skuMap.set(skuKey, {
        materialCode: rec.materialCode.trim(),
        productDescription: (rec.productDescription || rec.materialCode).trim(),
        originalOrderBags: origQ,
        plannedBags: plannedQ,
        actualBilledBags: billedQ,
      });
    } else {
      prevSku.originalOrderBags += origQ;
      prevSku.plannedBags += plannedQ;
      prevSku.actualBilledBags += billedQ;
    }
  }

  const dailySkuAgg = new Map<
    string,
    {
      materialCode: string;
      productDescription: string;
      demands: Set<string>;
      originalOrderBags: number;
      plannedBags: number;
      actualBilledBags: number;
      cutBags: number;
      fgAvailable: number;
    }
  >();

  const rows: DailyPlanVsBillingDemandRow[] = [];

  Array.from(demandMap.values()).forEach((b) => {
    const meta = getDemandMetaEntry(params.demandMeta, b.demandId);
    const originalOrderMt = Math.round((b.originalOrderKg / 1000) * 100) / 100;
    const plannedMt = Math.round((b.plannedKg / 1000) * 100) / 100;
    const actualBilledMt = Math.round((b.actualBilledKg / 1000) * 100) / 100;
    const kantaNetMt = Math.max(0, Number(meta?.kantaNetMt) || 0);
    const isPunched = b.actualBilledBags > 0 || Boolean(b.sapObdNo);

    const variantShortItems: DailyPlanVsBillingVariantShortItem[] = [];
    b.skuMap.forEach((sku, normKey) => {
      const fgAvail = hasFgStock ? fgReadyBySku.get(normKey) ?? 0 : 0;
      const cutShort = Math.max(0, sku.originalOrderBags - sku.plannedBags);
      const fgDeficit = hasFgStock && fgAvail < 0 ? Math.abs(fgAvail) : 0;
      const isShort = cutShort > 0 || fgDeficit > 0;

      if (isShort) {
        const shortBags = cutShort > 0 ? cutShort : Math.min(sku.plannedBags, fgDeficit);
        variantShortItems.push({
          materialCode: sku.materialCode,
          productDescription: sku.productDescription,
          originalOrderBags: sku.originalOrderBags,
          plannedBags: sku.plannedBags,
          shortBags,
          fgAvailable: fgAvail,
          source:
            cutShort > 0 && fgDeficit > 0
              ? 'BOTH'
              : cutShort > 0
              ? 'CUT_IN_DEMAND'
              : 'FG_SHORTAGE',
        });
      }

      let dSku = dailySkuAgg.get(normKey);
      if (!dSku) {
        dSku = {
          materialCode: sku.materialCode,
          productDescription: sku.productDescription,
          demands: new Set<string>(),
          originalOrderBags: 0,
          plannedBags: 0,
          actualBilledBags: 0,
          cutBags: 0,
          fgAvailable: fgAvail,
        };
        dailySkuAgg.set(normKey, dSku);
      }
      dSku.demands.add(b.demandId);
      dSku.originalOrderBags += sku.originalOrderBags;
      dSku.plannedBags += sku.plannedBags;
      dSku.actualBilledBags += sku.actualBilledBags;
      dSku.cutBags += cutShort;
    });

    const totalVariantShortBags = variantShortItems.reduce((s, it) => s + it.shortBags, 0);
    const varianceBags = b.actualBilledBags - b.originalOrderBags;
    const varianceMt = Math.round((actualBilledMt - originalOrderMt) * 100) / 100;

    let inferredReason = 'Matched (Full Billed)';
    if (b.actualBilledBags === 0 && b.plannedBags > 0) {
      inferredReason = meta?.holdForMillBatch
        ? 'Hold for Mill Batch / Production'
        : 'SAP OBD Pending (Not Punched)';
    } else if (totalVariantShortBags > 0 && b.plannedBags < b.originalOrderBags) {
      inferredReason = 'FG Stock Variant Short';
    } else if (b.plannedBags < b.originalOrderBags) {
      inferredReason =
        Array.from(b.shortageReasons)[0] || 'Truck Capacity Cut / Overload';
    } else if (totalVariantShortBags > 0) {
      inferredReason = 'FG Stock Variant Short';
    } else if (b.actualBilledBags < b.plannedBags) {
      inferredReason = 'Manual Dispatch Split';
    } else if (kantaNetMt > 0 && Math.abs(kantaNetMt - actualBilledMt) >= 0.15) {
      inferredReason = 'Kanta Net Weight Difference';
    }

    const statusLabel =
      b.actualBilledBags > 0 && b.actualBilledBags >= b.plannedBags
        ? 'SAP Punched'
        : b.actualBilledBags > 0
        ? 'Partial OBD'
        : b.statusSet.has('DEDUCTED')
        ? 'DEDUCTED (OBD Pending)'
        : 'Planned';

    rows.push({
      demandId: b.demandId,
      dateIso: b.dateIso,
      dateTime: b.dateTime,
      vehicleNo: b.vehicleNo,
      colorCode: b.colorCode,
      route: b.route,
      transporterName: meta?.transporterName || '',
      freightMode: meta?.freightMode,
      freightRate: meta?.freightRate,
      freightAmount: Number(meta?.freightAmount) || 0,
      sapObdNo: b.sapObdNo,
      status: statusLabel,
      isPunched,
      originalOrderBags: b.originalOrderBags,
      originalOrderMt,
      plannedBags: b.plannedBags,
      plannedMt,
      actualBilledBags: b.actualBilledBags,
      actualBilledMt,
      kantaNetMt,
      varianceBags,
      varianceMt,
      inferredReason,
      varianceReason: (meta?.varianceReason || '').trim() || inferredReason,
      varianceNote: (meta?.varianceNote || '').trim(),
      variantShortItems,
      totalVariantShortBags,
    });
  });

  rows.reverse();

  const skuShorts: DailyPlanVsBillingSkuRow[] = Array.from(dailySkuAgg.values())
    .map((s) => {
      const shortVsOrderBags = Math.max(0, s.originalOrderBags - s.plannedBags);
      const isFgNeg = hasFgStock && s.fgAvailable < 0;
      const statusLabel =
        shortVsOrderBags > 0 && isFgNeg
          ? `Cut -${shortVsOrderBags}b & FG ${s.fgAvailable}b`
          : shortVsOrderBags > 0
          ? `Demand Cut -${shortVsOrderBags}b`
          : isFgNeg
          ? `FG Short ${s.fgAvailable}b`
          : 'OK';
      return {
        materialCode: s.materialCode,
        productDescription: s.productDescription,
        demandsCount: s.demands.size,
        originalOrderBags: s.originalOrderBags,
        plannedBags: s.plannedBags,
        actualBilledBags: s.actualBilledBags,
        shortVsOrderBags,
        fgAvailable: s.fgAvailable,
        statusLabel,
      };
    })
    .sort((a, b) => {
      const aScore = a.shortVsOrderBags * 1000 + (a.fgAvailable < 0 ? Math.abs(a.fgAvailable) : 0);
      const bScore = b.shortVsOrderBags * 1000 + (b.fgAvailable < 0 ? Math.abs(b.fgAvailable) : 0);
      if (bScore !== aScore) return bScore - aScore;
      return b.plannedBags - a.plannedBags;
    });

  const totalOriginalOrderBags = rows.reduce((s, r) => s + r.originalOrderBags, 0);
  const totalOriginalOrderMt = Math.round(rows.reduce((s, r) => s + r.originalOrderMt, 0) * 100) / 100;
  const totalPlannedBags = rows.reduce((s, r) => s + r.plannedBags, 0);
  const totalPlannedMt = Math.round(rows.reduce((s, r) => s + r.plannedMt, 0) * 100) / 100;
  const totalActualBilledBags = rows.reduce((s, r) => s + r.actualBilledBags, 0);
  const totalActualBilledMt = Math.round(rows.reduce((s, r) => s + r.actualBilledMt, 0) * 100) / 100;
  const totalKantaNetMt = Math.round(rows.reduce((s, r) => s + r.kantaNetMt, 0) * 100) / 100;
  const totalVarianceBags = totalActualBilledBags - totalOriginalOrderBags;
  const totalVarianceMt = Math.round((totalActualBilledMt - totalOriginalOrderMt) * 100) / 100;
  const totalVariantShortBags = rows.reduce((s, r) => s + r.totalVariantShortBags, 0);
  const punchedDemands = rows.filter((r) => r.actualBilledBags > 0).length;
  const billingEfficiencyPct =
    totalPlannedBags > 0 ? Math.round((totalActualBilledBags / totalPlannedBags) * 100) : 0;

  return {
    dateFilter: effectiveFilter,
    availableDates,
    totalDemands: rows.length,
    punchedDemands,
    pendingPunchDemands: Math.max(0, rows.length - punchedDemands),
    totalOriginalOrderBags,
    totalOriginalOrderMt,
    totalPlannedBags,
    totalPlannedMt,
    totalActualBilledBags,
    totalActualBilledMt,
    totalKantaNetMt,
    totalVarianceBags,
    totalVarianceMt,
    totalVariantShortBags,
    billingEfficiencyPct,
    rows,
    skuShorts,
  };
}




