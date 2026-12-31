import {
  AdjacentRoutePair,
  AgencyRule,
  ArchiveBackupSnapshot,
  ArchiveRecord,
  CleanedOrderRow,
  CustomDemandFieldDef,
  DailyAuditIssue,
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
  MillProductionPriorityRow,
  MonthlyMisPartyRow,
  MonthlyMisReport,
  MonthlyMisRouteRow,
  MonthlyMisTransporterRow,
  MultiTruckPackPlan,
  PartialMaterialRow,
  PartyRouteMasterEntry,
  PendingDiffChangeItem,
  PendingDiffSummary,
  PendingOrderBaselineItem,
  PodStatus,
  ProductColumn,
  ReverseLoadingStop,
  RouteFreightRateCard,
  RoutePlanLine,
  RouteStarvationRow,
  SapBillingAuditSummary,
  SapBillingDateBucket,
  SapBillingDateDemandRow,
  SapBillingDateSummarySheet,
  SapBillingDemandMatch,
  SapBillingExcelLine,
  SapBillingLineAuditRow,
  SapBillingLineAuditStatus,
  SapBillingMatchedLineObd,
  SapBillingQtyMismatch,
  SapBillingRecoCategory,
  SapBillingReconcileResult,
  SapPunchLine,
  SapUnmatchedDemandGroup,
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
  buildUniqueDemandId,
  computeDateDiffDays,
  computeRoutePlanAllocation,
  enrichMatrixOrderMetadata,
  extractAgency,
  formatDisplayDate,
  formatDisplayDateTime,
  getDemandMetaEntry,
  localDateIso,
  lookupPartyMeta,
  lookupProductDescription,
  matchesPartyToken,
  normalizeDateIso,
  normalizeDemandMetaKey,
  normalizeLineItemNo,
  normalizePlantCode,
  normalizeSkuKey,
  parseFlexibleDateTimeMs,
  parseUnitWeightKg,
  resolveEffectiveDemandDateTime,
  routeMatches,
  summarizeRowPlants,
} from './demandEngine';
import { nextUnusedColorCode } from './colorEngine';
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
  routeRateCards: [],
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
    routeRateCards: [],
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
    if (item.id && item.id.startsWith('prod_live_')) continue;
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
  let currentMatrixPunchedMs: number | null = curMatrixMs;
  if (params.currentMatrix && !params.currentMatrix.isMultiDemand) {
    const curIdUp = params.currentMatrix.demandId.trim().toUpperCase();
    const punchedRows = params.archive.filter(
      (r) =>
        r.demandId.trim().toUpperCase() === curIdUp &&
        (Boolean((r.sapObdNo || '').trim()) ||
          (r.status || '').trim().toUpperCase().includes('PUNCHED'))
    );
    currentMatrixIsPunched = punchedRows.length > 0;
    if (currentMatrixIsPunched) {
      let latestMs: number | null = null;
      for (const r of punchedRows) {
        const ms =
          parseFlexibleDateTimeMs(r.obdPunchedAt) ??
          parseFlexibleDateTimeMs(r.dateTime);
        if (ms !== null && (latestMs === null || ms > latestMs)) {
          latestMs = ms;
        }
      }
      currentMatrixPunchedMs = latestMs ?? curMatrixMs;
    }
  }

  const todayIso = localDateIso();
  const curMatrixDateIso = params.currentMatrix
    ? normalizeDateIso(params.currentMatrix.dateTime)
    : '';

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
    const cutoffDateIso =
      effectiveCutoffMs !== null ? localDateIso(new Date(effectiveCutoffMs)) : '';
    const isCurrentPunchedBeforeBaseline =
      currentMatrixIsPunched &&
      ((params.fgDeductionMode === 'UNPUNCHED' && effectiveCutoffMs === null) ||
        (effectiveCutoffMs !== null &&
          currentMatrixPunchedMs !== null &&
          currentMatrixPunchedMs <= effectiveCutoffMs));
    const isCurrentUnpunchedPreBaseline =
      !currentMatrixIsPunched &&
      params.fgDeductionMode !== 'NONE' &&
      ((effectiveCutoffMs !== null &&
        ((curMatrixMs !== null && curMatrixMs <= effectiveCutoffMs) ||
          (Boolean(curMatrixDateIso) &&
            Boolean(cutoffDateIso) &&
            curMatrixDateIso < cutoffDateIso))) ||
        (effectiveCutoffMs === null &&
          params.fgDeductionMode === 'UNPUNCHED' &&
          Boolean(curMatrixDateIso) &&
          curMatrixDateIso < todayIso));
    const isCurrentPreBaseline =
      isCurrentPunchedBeforeBaseline || isCurrentUnpunchedPreBaseline;
    const activeCurDemandQty = isCurrentPreBaseline ? 0 : currentDemandQty;

    const availForCurrentDemand = Math.max(0, livePhysical - otherCommitted);
    const readyAvailable =
      params.fgDeductionMode === 'NONE'
        ? Math.max(0, livePhysical - activeCurDemandQty)
        : currentMatrixIsPunched
        ? Math.max(0, livePhysical - committed)
        : activeCurDemandQty > 0
        ? Math.max(0, availForCurrentDemand - activeCurDemandQty)
        : Math.max(0, livePhysical - committed);
    // Once a demand has OBD punched in SAP, its active minus/shortage is cleared (never negative).
    const balanceAfterCurrentDemand = currentMatrixIsPunched
      ? readyAvailable
      : activeCurDemandQty > 0
      ? availForCurrentDemand - activeCurDemandQty
      : readyAvailable;
    const currentDemandShortQty =
      currentMatrixIsPunched || activeCurDemandQty <= 0
        ? 0
        : Math.max(0, activeCurDemandQty - availForCurrentDemand);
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

function normalizeSapDrKey(val: string | number | null | undefined): string {
  let up = String(val ?? '')
    .trim()
    .toUpperCase()
    .replace(/^(DR|AG|POS)[-\s:_]*/i, '')
    .replace(/[\s-]+/g, '');
  if (!up || up === 'MANUAL' || up === 'NODR' || up === 'NA' || up === '-') return '';
  if (/^\d+$/.test(up)) {
    up = up.replace(/^0+/, '') || '0';
  }
  return up;
}

function isPlaceholderSoKey(normSo: string): boolean {
  if (!normSo) return true;
  return (
    normSo === 'MANUAL-ORD' ||
    normSo === 'MANUAL' ||
    normSo === 'NO-SO' ||
    normSo === 'NA' ||
    normSo === '-'
  );
}

export function isCustomFeedFg500014Family(code: string | null | undefined): boolean {
  const clean = String(code ?? '')
    .trim()
    .toUpperCase()
    .replace(/[\s_-]+/g, '');
  return clean === 'FG500014' || /^FG500014N[A-Z0-9]*$/.test(clean);
}

function materialsMatchForSapReco(demandNormMat: string, sapNormMat: string): boolean {
  if (!demandNormMat || !sapNormMat) return false;
  if (demandNormMat === sapNormMat) return true;
  if (isCustomFeedFg500014Family(demandNormMat) && isCustomFeedFg500014Family(sapNormMat)) {
    return true;
  }
  return false;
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

export function mergeObdStrings(a: string | undefined, b: string | undefined): string {
  const seen = new Set<string>();
  const ordered: string[] = [];
  for (const src of [a, b]) {
    const parts = String(src || '')
      .split(/[,;\s/]+/)
      .map((p) => p.trim().toUpperCase())
      .filter(Boolean);
    for (const p of parts) {
      const k = normalizeSapDocKey(p) || p;
      if (!seen.has(k)) {
        seen.add(k);
        ordered.push(p);
      }
    }
  }
  return ordered.join(', ');
}

export function normalizeSapVehKey(raw: string | null | undefined): string {
  return String(raw ?? '')
    .trim()
    .toUpperCase()
    .replace(/[^A-Z0-9]/g, '');
}

function normalizeSapPartyKey(raw: string | null | undefined): string {
  return String(raw ?? '')
    .trim()
    .toUpperCase()
    .replace(/[^A-Z0-9]+/g, ' ')
    .replace(/\b(?:M\/S|MS|PVT|LTD|LIMITED|TRADERS|TRADING|AGRO|FARMS|FEED|ENTERPRISES)\b/g, '')
    .replace(/\s+/g, '')
    .trim();
}

function vehMatchesForSapReco(aNormVeh: string, bNormVeh: string): boolean {
  if (!aNormVeh || !bNormVeh) return false;
  if (aNormVeh === bNormVeh) return true;
  if (aNormVeh.length >= 6 && bNormVeh.length >= 4 && aNormVeh.endsWith(bNormVeh)) return true;
  if (bNormVeh.length >= 6 && aNormVeh.length >= 4 && bNormVeh.endsWith(aNormVeh)) return true;
  if (aNormVeh.length >= 4 && bNormVeh.length >= 4 && aNormVeh.slice(-4) === bNormVeh.slice(-4)) {
    if (aNormVeh.length >= 8 && bNormVeh.length >= 8) {
      return aNormVeh.slice(0, 2) === bNormVeh.slice(0, 2);
    }
    return true;
  }
  return false;
}

function vehNearMatchesForSapReco(aNormVeh: string, bNormVeh: string): boolean {
  if (!aNormVeh || !bNormVeh) return false;
  if (vehMatchesForSapReco(aNormVeh, bNormVeh)) return true;
  // Tolerate a single-character typo on full Indian registration plates (e.g. PB29G9986 vs PB29G9886)
  // only as a secondary preference when no exact-vehicle demand claims the SAP row.
  if (
    aNormVeh.length >= 8 &&
    aNormVeh.length === bNormVeh.length &&
    aNormVeh.slice(0, 2) === bNormVeh.slice(0, 2)
  ) {
    let diff = 0;
    for (let i = 2; i < aNormVeh.length; i += 1) {
      if (aNormVeh[i] !== bNormVeh[i]) {
        diff += 1;
        if (diff > 1) return false;
      }
    }
    return diff === 1;
  }
  return false;
}

export function buildCombinedRecoArchiveWithBackups(
  activeArchive: ArchiveRecord[],
  backups: ArchiveBackupSnapshot[]
): {
  combinedArchive: ArchiveRecord[];
  backupDemandIds: Set<string>;
} {
  const seenDemandIds = new Set<string>();
  const combinedArchive: ArchiveRecord[] = [...activeArchive];
  for (const rec of activeArchive) {
    const didUp = (rec.demandId || '').trim().toUpperCase();
    if (didUp) seenDemandIds.add(didUp);
  }
  const backupDemandIds = new Set<string>();
  for (const bkp of backups) {
    if (!bkp || !Array.isArray(bkp.records) || bkp.records.length === 0) continue;
    const perDemand = new Map<string, ArchiveRecord[]>();
    for (const rec of bkp.records) {
      const didUp = (rec.demandId || '').trim().toUpperCase();
      if (!didUp || seenDemandIds.has(didUp)) continue;
      const arr = perDemand.get(didUp);
      if (arr) arr.push(rec);
      else perDemand.set(didUp, [rec]);
    }
    perDemand.forEach((recs, didUp) => {
      seenDemandIds.add(didUp);
      backupDemandIds.add(didUp);
      combinedArchive.push(...recs);
    });
  }
  return { combinedArchive, backupDemandIds };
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
    recoDateIso?: string;
    vl06oPlantOverride?: string;
    backupDemandIds?: Set<string>;
  }
): SapBillingReconcileResult {
  const normalizedPlantOverride = normalizePlantCode(meta?.vl06oPlantOverride);

  interface SapDeliveryBucket {
    id: number;
    obdNo: string;
    normObd: string;
    normSo: string;
    normDr: string;
    normDrKey: string;
    normAgKey: string;
    normPosKey: string;
    partyName: string;
    normParty: string;
    materialCode: string;
    normMat: string;
    normVeh: string;
    plantCode: string;
    docDateIso: string;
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
    const normDrKey = normalizeSapDrKey(s.drCode);
    const normAgKey = normalizeSapDrKey(s.agNo);
    const normPosKey = String(s.posCode || '')
      .trim()
      .toUpperCase()
      .replace(/[\s-]+/g, '');
    const partyName = (s.partyName || '').trim();
    const normParty = normalizeSapPartyKey(partyName);
    const normMat = normalizeSkuKey(s.materialCode);
    const normVeh = normalizeSapVehKey(s.vehicleNo);
    const bucketPlant = normalizePlantCode(s.plantCode) || normalizedPlantOverride;
    const docDateIso = normalizeDateIso(s.docDateIso);
    const qty = Math.max(0, Number(s.billedQty) || 0);

    // Group rows belonging to the exact same OBD + SO + Material (e.g. batch split lines inside 1 delivery)
    const bucketKey = `${normObd || `ROW_${idx}`}||${normSo}||${normDr || normAgKey || normParty}||${normMat}`;
    let bucket = deliveryBucketMap.get(bucketKey);
    if (!bucket) {
      bucket = {
        id: deliveryBucketMap.size,
        obdNo: obd,
        normObd,
        normSo,
        normDr,
        normDrKey,
        normAgKey,
        normPosKey,
        partyName,
        normParty,
        materialCode: (s.materialCode || '').trim().toUpperCase(),
        normMat,
        normVeh,
        plantCode: bucketPlant,
        docDateIso,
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
      if (!bucket.plantCode && bucketPlant) bucket.plantCode = bucketPlant;
      if (!bucket.normAgKey && normAgKey) bucket.normAgKey = normAgKey;
      if (!bucket.normPosKey && normPosKey) bucket.normPosKey = normPosKey;
      if (!bucket.normParty && normParty) {
        bucket.partyName = partyName;
        bucket.normParty = normParty;
      }
      if (!bucket.docDateIso && docDateIso) bucket.docDateIso = docDateIso;
    }
  });

  const allBuckets = Array.from(deliveryBucketMap.values());
  const matchedRowIndices = new Set<number>();

  // Pre-build exact lookup indexes (preserving bucket insertion order) so multi-pass matching
  // and stale-claim checks avoid repeated full scans over allBuckets.
  const getVehIndexKey = (normVeh: string): string =>
    normVeh.length >= 4 ? normVeh.slice(-4) : normVeh;

  const bucketsByObd = new Map<string, SapDeliveryBucket[]>();
  const bucketsBySo = new Map<string, SapDeliveryBucket[]>();
  const bucketsByVehKey = new Map<string, SapDeliveryBucket[]>();
  const bucketsByPartyKey = new Map<string, SapDeliveryBucket[]>();
  const pushToBucketMap = (map: Map<string, SapDeliveryBucket[]>, key: string, sb: SapDeliveryBucket) => {
    if (!key) return;
    let arr = map.get(key);
    if (!arr) {
      arr = [];
      map.set(key, arr);
    }
    arr.push(sb);
  };
  for (const sb of allBuckets) {
    if (sb.normObd) pushToBucketMap(bucketsByObd, sb.normObd, sb);
    if (sb.normSo) pushToBucketMap(bucketsBySo, sb.normSo, sb);
    if (sb.normVeh) pushToBucketMap(bucketsByVehKey, getVehIndexKey(sb.normVeh), sb);
    const seenPartyKeys = new Set<string>();
    for (const pk of [sb.normDrKey, sb.normAgKey, sb.normPosKey]) {
      if (pk && !seenPartyKeys.has(pk)) {
        seenPartyKeys.add(pk);
        pushToBucketMap(bucketsByPartyKey, pk, sb);
      }
    }
  }

  const getBucketsForObdSet = (obdSet: Set<string>): SapDeliveryBucket[] => {
    if (obdSet.size === 0) return [];
    const out: SapDeliveryBucket[] = [];
    const seenIds = new Set<number>();
    obdSet.forEach((tok) => {
      const list = bucketsByObd.get(tok);
      if (!list) return;
      for (const sb of list) {
        if (!seenIds.has(sb.id)) {
          seenIds.add(sb.id);
          out.push(sb);
        }
      }
    });
    if (out.length > 1) out.sort((a, b) => a.id - b.id);
    return out;
  };

  const getBucketsForPartyKeys = (lg: LineGroupItem): SapDeliveryBucket[] => {
    const keys = [lg.normDrKey, lg.normAgKey, lg.normPosKey].filter(Boolean);
    if (keys.length === 0) return [];
    if (keys.length === 1) return bucketsByPartyKey.get(keys[0]) || [];
    const out: SapDeliveryBucket[] = [];
    const seenIds = new Set<number>();
    for (const k of keys) {
      const list = bucketsByPartyKey.get(k);
      if (!list) continue;
      for (const sb of list) {
        if (!seenIds.has(sb.id)) {
          seenIds.add(sb.id);
          out.push(sb);
        }
      }
    }
    if (out.length > 1) out.sort((a, b) => a.id - b.id);
    return out;
  };

  // Group archive by demandId and aggregate per SO+Material inside each demand
  const recoDateIso = normalizeDateIso(meta?.recoDateIso) || localDateIso();
  const todayIso = recoDateIso;
  const demandBuckets = new Map<
    string,
    {
      demandId: string;
      demandDateIso: string;
      obdDateIso: string;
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

  const extractDemandDateIso = (did: string, dateTimeVal: string): string => {
    const norm = normalizeDateIso(dateTimeVal);
    if (norm) return norm;
    const demMatch = (did || '').match(/(\d{4})(\d{2})(\d{2})/);
    if (demMatch) {
      return `${demMatch[1]}-${demMatch[2]}-${demMatch[3]}`;
    }
    return '';
  };

  for (const rec of archive) {
    const did = (rec.demandId || '').trim();
    if (!did) continue;
    let b = demandBuckets.get(did);
    if (!b) {
      const existingObd = rec.sapObdNo || '';
      b = {
        demandId: did,
        demandDateIso: extractDemandDateIso(did, rec.dateTime),
        obdDateIso: normalizeDateIso(rec.obdDateIso),
        vehicleNo: rec.vehicleNo,
        normVeh: normalizeSapVehKey(rec.vehicleNo),
        colorCode: rec.colorCode,
        route: rec.route,
        status: rec.status || 'Planned',
        existingObd,
        existingObdSet: parseObdTokenSet(existingObd),
        records: [],
      };
      demandBuckets.set(did, b);
    } else if (!b.demandDateIso) {
      b.demandDateIso = extractDemandDateIso(did, rec.dateTime);
    }
    const recObdDt = normalizeDateIso(rec.obdDateIso);
    if (recObdDt && (!b.obdDateIso || recObdDt > b.obdDateIso)) {
      b.obdDateIso = recObdDt;
    }
    if (rec.sapObdNo) {
      b.existingObd = mergeObdStrings(b.existingObd, rec.sapObdNo);
      parseObdTokenSet(rec.sapObdNo).forEach((tok) => b!.existingObdSet.add(tok));
    }
    b.records.push(rec);
  }

  // Prioritize demands that already have an existing OBD punched (then real SOs) so they claim their exact lines first
  const orderedDemands = Array.from(demandBuckets.values()).sort((a, b) => {
    const aHas = a.existingObdSet.size > 0 ? 1 : 0;
    const bHas = b.existingObdSet.size > 0 ? 1 : 0;
    if (bHas !== aHas) return bHas - aHas;
    const aRealSo = a.records.some((r) => !isPlaceholderSoKey(normalizeSapDocKey(r.salesOrder))) ? 1 : 0;
    const bRealSo = b.records.some((r) => !isPlaceholderSoKey(normalizeSapDocKey(r.salesOrder))) ? 1 : 0;
    return bRealSo - aRealSo;
  });

  const obdOwnerDemandMap = new Map<string, Set<string>>();
  for (const d of orderedDemands) {
    d.existingObdSet.forEach((tok) => {
      let set = obdOwnerDemandMap.get(tok);
      if (!set) {
        set = new Set<string>();
        obdOwnerDemandMap.set(tok, set);
      }
      set.add(d.demandId);
    });
  }

  interface LineGroupItem {
    groupKey: string;
    salesOrder: string;
    normSo: string;
    drCode: string;
    agNo: string;
    normDr: string;
    normDrKey: string;
    normAgKey: string;
    normPosKey: string;
    partyName: string;
    normParty: string;
    materialCode: string;
    productDescription: string;
    normMat: string;
    plannedPlantCode: string;
    plannedQty: number;
    lineObdSet: Set<string>;
    matched: boolean;
    sapBilledQty: number;
    matchedObds: string[];
    matchedObdDateIso: string;
    matchedSapVehicles: string[];
    matchedSapMaterials: string[];
    matchedSapPlants: string[];
    matchedRowDetails: string;
  }

  interface DemandRecoState {
    b: (typeof orderedDemands)[number];
    lineGroups: Map<string, LineGroupItem>;
    lineGroupList: LineGroupItem[];
    distinctPartyOrderCount: number;
    obdsForDemand: Set<string>;
    matchedNormObdSet: Set<string>;
    matchedSapNormVehSet: Set<string>;
    obdDatesForDemand: Set<string>;
    matchedExistingObdSet: Set<string>;
    matchedLineObds: SapBillingMatchedLineObd[];
    matchedLines: number;
    totalPlanned: number;
    totalBilled: number;
    extraUnplannedBilled: number;
    extraSapBuckets: SapDeliveryBucket[];
    anyMismatch: boolean;
  }

  const demandStates: DemandRecoState[] = orderedDemands.map((b) => {
    const lineGroups = new Map<string, LineGroupItem>();
    const distinctAgencyKeys = new Set<string>();

    for (const r of b.records) {
      const so = (r.salesOrder || '').trim().toUpperCase();
      const normSo = normalizeSapDocKey(so);
      const dr = (r.drCode || '').trim().toUpperCase();
      const normDr = normalizeSapDocKey(dr);
      const normDrKey = normalizeSapDrKey(dr);
      const normAgKey = normalizeSapDrKey(r.agNo);
      const normPosKey = String(r.posCode || '')
        .trim()
        .toUpperCase()
        .replace(/[\s-]+/g, '');
      const normParty = normalizeSapPartyKey(r.partyName);
      const normMat = normalizeSkuKey(r.materialCode);
      const gk = `${normSo}||${normDr}||${normMat}`;
      const agencyKey =
        (!isPlaceholderSoKey(normSo) ? `SO:${normSo}` : '') ||
        (normDrKey ? `DR:${normDrKey}` : '') ||
        (normAgKey ? `AG:${normAgKey}` : '') ||
        (normParty ? `PT:${normParty}` : '');
      if (agencyKey) distinctAgencyKeys.add(agencyKey);

      const recObds = parseObdTokenSet(r.sapObdNo);
      const recPlant = normalizePlantCode(r.plantCode);
      const existing = lineGroups.get(gk);
      if (!existing) {
        lineGroups.set(gk, {
          groupKey: gk,
          salesOrder: so,
          normSo,
          drCode: dr,
          agNo: (r.agNo || '').trim().toUpperCase(),
          normDr,
          normDrKey,
          normAgKey,
          normPosKey,
          partyName: r.partyName,
          normParty,
          materialCode: r.materialCode,
          productDescription: r.productDescription,
          normMat,
          plannedPlantCode: recPlant,
          plannedQty: Number(r.qty) || 0,
          lineObdSet: new Set(recObds),
          matched: false,
          sapBilledQty: 0,
          matchedObds: [],
          matchedObdDateIso: '',
          matchedSapVehicles: [],
          matchedSapMaterials: [],
          matchedSapPlants: [],
          matchedRowDetails: '',
        });
      } else {
        existing.plannedQty += Number(r.qty) || 0;
        recObds.forEach((tok) => existing.lineObdSet.add(tok));
        if (!existing.plannedPlantCode && recPlant) existing.plannedPlantCode = recPlant;
        if (!existing.agNo && r.agNo) existing.agNo = r.agNo.trim().toUpperCase();
        if (!existing.normAgKey && normAgKey) existing.normAgKey = normAgKey;
        if (!existing.normPosKey && normPosKey) existing.normPosKey = normPosKey;
      }
    }

    const lineGroupList = Array.from(lineGroups.values());
    const totalPlanned = lineGroupList.reduce((sum, lg) => sum + lg.plannedQty, 0);

    return {
      b,
      lineGroups,
      lineGroupList,
      distinctPartyOrderCount: Math.max(1, distinctAgencyKeys.size),
      obdsForDemand: new Set<string>(),
      matchedNormObdSet: new Set<string>(),
      matchedSapNormVehSet: new Set<string>(),
      obdDatesForDemand: new Set<string>(),
      matchedExistingObdSet: new Set<string>(),
      matchedLineObds: [],
      matchedLines: 0,
      totalPlanned,
      totalBilled: 0,
      extraUnplannedBilled: 0,
      extraSapBuckets: [],
      anyMismatch: false,
    };
  });

  const demandsByVehKey = new Map<string, DemandRecoState[]>();
  for (const ds of demandStates) {
    if (!ds.b.normVeh) continue;
    const vk = getVehIndexKey(ds.b.normVeh);
    let arr = demandsByVehKey.get(vk);
    if (!arr) {
      arr = [];
      demandsByVehKey.set(vk, arr);
    }
    arr.push(ds);
  }

  const demandMatches: SapBillingDemandMatch[] = [];
  const mismatches: SapBillingQtyMismatch[] = [];
  const summaryDemandRows: SapBillingDateDemandRow[] = [];
  const lineAuditRows: SapBillingLineAuditRow[] = [];

  const drOrAgMatches = (lg: LineGroupItem, sb: SapDeliveryBucket): boolean => {
    if (lg.normDrKey && sb.normDrKey && lg.normDrKey === sb.normDrKey) return true;
    if (lg.normAgKey && sb.normAgKey && lg.normAgKey === sb.normAgKey) return true;
    if (lg.normDrKey && sb.normAgKey && lg.normDrKey === sb.normAgKey) return true;
    if (lg.normAgKey && sb.normDrKey && lg.normAgKey === sb.normDrKey) return true;
    if (lg.normPosKey && sb.normPosKey && lg.normPosKey === sb.normPosKey) return true;
    return false;
  };

  const partyNameMatches = (lg: LineGroupItem, sb: SapDeliveryBucket): boolean =>
    Boolean(
      lg.normParty &&
        sb.normParty &&
        (sb.normParty === lg.normParty ||
          (lg.normParty.length >= 4 && sb.normParty.includes(lg.normParty)) ||
          (sb.normParty.length >= 4 && lg.normParty.includes(sb.normParty)))
    );

  const isDateCompatibleForDemand = (
    ds: DemandRecoState,
    sb: SapDeliveryBucket,
    requireExactDate = false
  ): boolean => {
    if (ds.b.existingObdSet.size > 0 && sb.normObd && ds.b.existingObdSet.has(sb.normObd)) {
      return true;
    }
    if (sb.docDateIso && ds.b.demandDateIso) {
      if (sb.docDateIso < ds.b.demandDateIso) return false;
      if (requireExactDate && sb.docDateIso !== ds.b.demandDateIso) return false;
    }
    return true;
  };

  // Detect if another unmatched demand has an EXACT vehicle + party/SO + material claim on this SAP bucket.
  // Prevents Demand A (e.g. different truck or 1-digit vehicle typo) from stealing Demand B's exact truck OBD!
  const otherDemandHasExactVehicleClaim = (
    sb: SapDeliveryBucket,
    excludeDemandId: string
  ): boolean => {
    if (!sb.normVeh) return false;
    const candidates = demandsByVehKey.get(getVehIndexKey(sb.normVeh));
    if (!candidates || candidates.length === 0) return false;
    return candidates.some((other) => {
      if (other.b.demandId === excludeDemandId) return false;
      if (!other.b.normVeh || !vehMatchesForSapReco(sb.normVeh, other.b.normVeh)) return false;
      if (!isDateCompatibleForDemand(other, sb, false)) return false;
      return other.lineGroupList.some((olg) => {
        if (olg.matched) return false;
        if (olg.normMat && sb.normMat && !materialsMatchForSapReco(olg.normMat, sb.normMat)) {
          return false;
        }
        const otherEffSo = isPlaceholderSoKey(olg.normSo) ? '' : olg.normSo;
        return (
          (Boolean(otherEffSo) && Boolean(sb.normSo) && sb.normSo === otherEffSo) ||
          drOrAgMatches(olg, sb) ||
          partyNameMatches(olg, sb)
        );
      });
    });
  };

  // Detect if another demand has an exact-qty + party/SO + material claim (used only to release
  // previously mis-punched cross-truck OBDs that contradict both Vehicle No AND Planned Qty).
  const otherDemandHasExactQtyPartyClaim = (
    sb: SapDeliveryBucket,
    excludeDemandId: string,
    includeAlreadyMatched = false
  ): boolean => {
    return demandStates.some((other) => {
      if (other.b.demandId === excludeDemandId) return false;
      if (!isDateCompatibleForDemand(other, sb, false)) return false;
      return other.lineGroupList.some((olg) => {
        if (!includeAlreadyMatched && olg.matched) return false;
        if (Math.abs(sb.totalQty - olg.plannedQty) >= 0.001) return false;
        if (olg.normMat && sb.normMat && !materialsMatchForSapReco(olg.normMat, sb.normMat)) {
          return false;
        }
        const otherEffSo = isPlaceholderSoKey(olg.normSo) ? '' : olg.normSo;
        return (
          (Boolean(otherEffSo) && Boolean(sb.normSo) && sb.normSo === otherEffSo) ||
          drOrAgMatches(olg, sb) ||
          partyNameMatches(olg, sb)
        );
      });
    });
  };

  // True if this line's previously stamped OBD(s) are present in the current VL06O file on a DIFFERENT truck
  // with a different quantity (cross-truck mis-punch from an earlier run), so we release it for exact re-matching.
  const isStaleCrossTruckExistingObd = (
    ds: DemandRecoState,
    lg: LineGroupItem,
    sb: SapDeliveryBucket
  ): boolean => {
    if (sb.consumed) return true;
    if (!ds.b.normVeh || !sb.normVeh) return false;
    if (vehMatchesForSapReco(sb.normVeh, ds.b.normVeh)) return false;
    if (Math.abs(sb.totalQty - lg.plannedQty) < 0.001) return false;
    return (
      otherDemandHasExactVehicleClaim(sb, ds.b.demandId) ||
      otherDemandHasExactQtyPartyClaim(sb, ds.b.demandId, true)
    );
  };

  const hasStaleMisPunchedLineObdInFile = (ds: DemandRecoState, lg: LineGroupItem): boolean => {
    if (lg.lineObdSet.size === 0 || !ds.b.normVeh) return false;
    const presentBuckets = getBucketsForObdSet(lg.lineObdSet).filter(
      (x) => !lg.normMat || !x.normMat || materialsMatchForSapReco(lg.normMat, x.normMat)
    );
    if (presentBuckets.length === 0) return false;
    return presentBuckets.every((x) => x.consumed || isStaleCrossTruckExistingObd(ds, lg, x));
  };

  // Staggered-OBD aware Trip guard:
  // Allows a demand that already had partial OBDs (e.g. 3 of 5 agencies billed 1 hr ago)
  // to match the remaining 2 agencies' new OBDs without breaking Double-Trip protection
  // (where a single-agency Trip 1 already has its OBD and a delta file carries Trip 2).
  const isObdTripCompatibleForLine = (
    ds: DemandRecoState,
    sb: SapDeliveryBucket,
    lg: LineGroupItem
  ): boolean => {
    if (ds.b.existingObdSet.size === 0) return true;
    if (!sb.normObd) return true;
    if (ds.b.existingObdSet.has(sb.normObd)) return true;
    // 1) This specific agency line has NO OBD stamped yet -> open for its new OBD!
    if (lg.lineObdSet.size === 0) return true;
    // 2) This demand has MORE distinct agencies/orders than existing OBDs -> remaining agencies need OBDs!
    if (ds.b.existingObdSet.size < ds.distinctPartyOrderCount) return true;
    // 3) One or more of this demand's earlier OBDs already matched OTHER lines in this VL06O sync
    if (ds.matchedExistingObdSet.size > 0) return true;
    // 4) Previously stamped OBD on this line is visibly a cross-truck mis-punch in this VL06O file -> allow recovery!
    if (hasStaleMisPunchedLineObdInFile(ds, lg)) return true;
    // 5) Cross-day partial OBD completion: a prior-day demand had earlier partial OBD(s)
    // not present in today's incremental VL06O extract and its remaining qty is billed today
    if (
      ds.b.demandDateIso &&
      sb.docDateIso &&
      ds.b.demandDateIso < sb.docDateIso &&
      !Array.from(lg.lineObdSet).some((obd) => bucketsByObd.has(obd))
    ) {
      return true;
    }
    return false;
  };

  const obdGroupSumMatchesQty = (
    candidates: SapDeliveryBucket[],
    targetQty: number
  ): SapDeliveryBucket[] => {
    if (candidates.length === 0) return [];
    const byObd = new Map<string, SapDeliveryBucket[]>();
    for (const sb of candidates) {
      const ok = sb.normObd || `NOOBD_${sb.id}`;
      const arr = byObd.get(ok) || [];
      arr.push(sb);
      byObd.set(ok, arr);
    }
    const exactBuckets: SapDeliveryBucket[] = [];
    byObd.forEach((grp) => {
      const sum = grp.reduce((s, x) => s + x.totalQty, 0);
      if (Math.abs(sum - targetQty) < 0.001) {
        exactBuckets.push(...grp);
      }
    });
    if (exactBuckets.length > 0) return exactBuckets;
    return candidates.filter((sb) => Math.abs(sb.totalQty - targetQty) < 0.001);
  };

  const commitLineMatch = (
    ds: DemandRecoState,
    lg: LineGroupItem,
    candidates: SapDeliveryBucket[]
  ) => {
    if (candidates.length === 0 || lg.matched) return;
    const { b } = ds;

    // Narrow candidates cleanly when multiple deliveries exist for the same SO/Party+Material:
    // Priority A: matches demand's existing punched OBD No (unless it's a stale cross-truck mis-punch)
    let picked: SapDeliveryBucket[] = [];
    if (lg.lineObdSet.size > 0) {
      const byLineObd = candidates.filter(
        (sb) =>
          sb.normObd &&
          lg.lineObdSet.has(sb.normObd) &&
          !isStaleCrossTruckExistingObd(ds, lg, sb)
      );
      if (byLineObd.length > 0) picked = byLineObd;
    }
    if (picked.length === 0 && b.existingObdSet.size > 0) {
      const byObd = candidates.filter(
        (sb) =>
          sb.normObd &&
          b.existingObdSet.has(sb.normObd) &&
          !isStaleCrossTruckExistingObd(ds, lg, sb)
      );
      if (byObd.length > 0) picked = byObd;
    }

    // Priority A2: Already-anchored OBD on this demand (e.g. multi-SKU delivery where 1st SKU already matched this OBD)
    if (picked.length === 0 && ds.matchedNormObdSet.size > 0) {
      const byAnchoredObd = candidates.filter(
        (sb) => sb.normObd && ds.matchedNormObdSet.has(sb.normObd)
      );
      if (byAnchoredObd.length > 0) picked = byAnchoredObd;
    }

    // Priority B: Exact demand date + Vehicle No (Exact > Anchored SAP Vehicle > 1-char typo match)
    if (picked.length === 0 && b.demandDateIso) {
      const sameDateCandidates = candidates.filter((sb) => sb.docDateIso === b.demandDateIso);
      if (sameDateCandidates.length > 0) {
        const sameDateExactVeh = b.normVeh
          ? sameDateCandidates.filter(
              (sb) => sb.normVeh && vehMatchesForSapReco(sb.normVeh, b.normVeh)
            )
          : [];
        if (sameDateExactVeh.length > 0) {
          picked = sameDateExactVeh;
        } else {
          const sameDateAnchoredVeh =
            ds.matchedSapNormVehSet.size > 0
              ? sameDateCandidates.filter(
                  (sb) => sb.normVeh && ds.matchedSapNormVehSet.has(sb.normVeh)
                )
              : [];
          if (sameDateAnchoredVeh.length > 0) {
            picked = sameDateAnchoredVeh;
          } else {
            const sameDateNearVeh = b.normVeh
              ? sameDateCandidates.filter(
                  (sb) =>
                    sb.normVeh &&
                    vehNearMatchesForSapReco(sb.normVeh, b.normVeh) &&
                    !otherDemandHasExactVehicleClaim(sb, b.demandId)
                )
              : [];
            picked = sameDateNearVeh.length > 0 ? sameDateNearVeh : sameDateCandidates;
          }
        }
      }
    }
    if (picked.length === 0 && b.normVeh) {
      const byVeh = candidates.filter(
        (sb) => sb.normVeh && vehMatchesForSapReco(sb.normVeh, b.normVeh)
      );
      if (byVeh.length > 0) {
        picked = byVeh;
      } else if (ds.matchedSapNormVehSet.size > 0) {
        const byAnchoredVeh = candidates.filter(
          (sb) => sb.normVeh && ds.matchedSapNormVehSet.has(sb.normVeh)
        );
        if (byAnchoredVeh.length > 0) picked = byAnchoredVeh;
      }
      if (picked.length === 0) {
        const byNearVeh = candidates.filter(
          (sb) =>
            sb.normVeh &&
            vehNearMatchesForSapReco(sb.normVeh, b.normVeh) &&
            !otherDemandHasExactVehicleClaim(sb, b.demandId)
        );
        if (byNearVeh.length > 0) picked = byNearVeh;
      }
    }

    // Priority C: Group by OBD so custom-split rows under the SAME OBD (e.g. FG500014N1 + FG500014N2 on 1 delivery)
    // stay together as a single delivery, while multi-truck split OBDs or Double Trips pick ONLY the single matching OBD!
    const poolToRefine = picked.length > 0 ? picked : candidates;
    if (poolToRefine.length > 1) {
      const byObdGroup = new Map<string, SapDeliveryBucket[]>();
      for (const sb of poolToRefine) {
        const ok = sb.normObd || `NOOBD_${sb.id}`;
        const arr = byObdGroup.get(ok) || [];
        arr.push(sb);
        byObdGroup.set(ok, arr);
      }

      if (byObdGroup.size <= 1) {
        picked = poolToRefine;
      } else {
        const obdEntries = Array.from(byObdGroup.values()).map((grp) => ({
          grp,
          sumQty: grp.reduce((s, x) => s + x.totalQty, 0),
        }));
        const exactObdGrp = obdEntries.find(
          (e) => Math.abs(e.sumQty - lg.plannedQty) < 0.001
        );
        if (exactObdGrp) {
          picked = exactObdGrp.grp;
        } else {
          const exactSingle = poolToRefine.find(
            (sb) => Math.abs(sb.totalQty - lg.plannedQty) < 0.001
          );
          if (exactSingle) {
            picked = [exactSingle];
          } else {
            obdEntries.sort(
              (a, c) =>
                Math.abs(a.sumQty - lg.plannedQty) - Math.abs(c.sumQty - lg.plannedQty)
            );
            picked = obdEntries[0].grp;
          }
        }
      }
    }

    if (picked.length === 0) {
      picked = candidates;
    }

    // Priority D (ATP Split Delivery Combiner):
    // When SAP splits a single planned SKU on the SAME truck into 2+ deliveries due to ATP/stock shortage
    // (e.g. Planned 30 -> OBD #1 = 22 + OBD #2 = 8 on the same truck, party & SKU), combine eligible
    // same-truck unconsumed OBDs up to lg.plannedQty so 22 + 8 = 30 matches cleanly with 0 mismatch & 0 unmatched!
    const initialPickedSum = picked.reduce((s, x) => s + x.totalQty, 0);
    const shortfallQty = lg.plannedQty - initialPickedSum;
    if (shortfallQty > 0.001) {
      const pickedIdSet = new Set(picked.map((x) => x.id));
      const effectiveSoForSplit = isPlaceholderSoKey(lg.normSo) ? '' : lg.normSo;
      const primaryDates = new Set(picked.map((x) => x.docDateIso).filter(Boolean));
      const primarySapVehs = new Set(picked.map((x) => x.normVeh).filter(Boolean));

      const otherPendingDemandNeedsExactQty = (sb: SapDeliveryBucket, groupSumQty: number): boolean => {
        return demandStates.some((other) => {
          if (other.b.demandId === b.demandId) return false;
          if (sb.normVeh && other.b.normVeh && !vehMatchesForSapReco(sb.normVeh, other.b.normVeh)) {
            return false;
          }
          if (sb.docDateIso && other.b.demandDateIso && sb.docDateIso < other.b.demandDateIso) {
            return false;
          }
          let matchedOtherQty = 0;
          let hasOtherLine = false;
          for (const olg of other.lineGroupList) {
            if (olg.matched) continue;
            if (lg.normMat && olg.normMat && !materialsMatchForSapReco(lg.normMat, olg.normMat)) {
              continue;
            }
            const oEffSo = isPlaceholderSoKey(olg.normSo) ? '' : olg.normSo;
            const samePartyOrSo =
              (Boolean(sb.normSo) && Boolean(oEffSo) && sb.normSo === oEffSo) ||
              drOrAgMatches(olg, sb) ||
              partyNameMatches(olg, sb);
            if (!samePartyOrSo) continue;
            hasOtherLine = true;
            matchedOtherQty += olg.plannedQty;
          }
          return hasOtherLine && Math.abs(matchedOtherQty - groupSumQty) < 0.001;
        });
      };

      const splitPool = effectiveSoForSplit
        ? bucketsBySo.get(effectiveSoForSplit) || []
        : allBuckets;
      const extraSplitBuckets = splitPool.filter((sb) => {
        if (sb.consumed || pickedIdSet.has(sb.id)) return false;
        if (sb.totalQty <= 0) return false;
        if (otherDemandHasExactVehicleClaim(sb, b.demandId)) return false;
        if (lg.normMat) {
          if (!sb.normMat || !materialsMatchForSapReco(lg.normMat, sb.normMat)) return false;
        }
        if (effectiveSoForSplit && sb.normSo && sb.normSo !== effectiveSoForSplit) return false;
        const partyOrSoOk =
          (Boolean(effectiveSoForSplit) && sb.normSo === effectiveSoForSplit) ||
          drOrAgMatches(lg, sb) ||
          partyNameMatches(lg, sb);
        if (!partyOrSoOk) return false;
        if (b.normVeh && sb.normVeh) {
          const sameAsDemandVeh = vehMatchesForSapReco(sb.normVeh, b.normVeh);
          const sameAsPrimarySapVeh = primarySapVehs.has(sb.normVeh);
          if (!sameAsDemandVeh && !sameAsPrimarySapVeh) return false;
        } else if (!effectiveSoForSplit || !sb.normSo) {
          if (b.demandDateIso && sb.docDateIso && sb.docDateIso !== b.demandDateIso) return false;
        }
        return isDateCompatibleForDemand(ds, sb, false);
      });

      if (extraSplitBuckets.length > 0) {
        const extraByObd = new Map<string, SapDeliveryBucket[]>();
        for (const sb of extraSplitBuckets) {
          const ok = sb.normObd || `NOOBD_${sb.id}`;
          const arr = extraByObd.get(ok) || [];
          arr.push(sb);
          extraByObd.set(ok, arr);
        }

        const extraGroups = Array.from(extraByObd.values())
          .map((grp) => {
            const sumQty = grp.reduce((s, x) => s + x.totalQty, 0);
            const sameVeh = Boolean(
              grp.some(
                (x) =>
                  x.normVeh &&
                  ((b.normVeh && vehMatchesForSapReco(x.normVeh, b.normVeh)) ||
                    primarySapVehs.has(x.normVeh))
              )
            );
            const sameDate = Boolean(
              grp.some(
                (x) =>
                  (x.docDateIso && primaryDates.has(x.docDateIso)) ||
                  (b.demandDateIso && x.docDateIso === b.demandDateIso)
              )
            );
            return { grp, sumQty, sameVeh, sameDate };
          })
          .filter(
            (g) =>
              g.sumQty > 0 &&
              g.sumQty <= shortfallQty + 0.001 &&
              !otherPendingDemandNeedsExactQty(g.grp[0], g.sumQty)
          )
          .sort((a, c) => {
            if (Number(c.sameVeh) !== Number(a.sameVeh)) return Number(c.sameVeh) - Number(a.sameVeh);
            if (Number(c.sameDate) !== Number(a.sameDate)) return Number(c.sameDate) - Number(a.sameDate);
            return c.sumQty - a.sumQty;
          });

        if (extraGroups.length > 0) {
          const bounded = extraGroups.slice(0, 12);
          const searchExact = (
            idx: number,
            rem: number,
            chosen: typeof extraGroups
          ): typeof extraGroups | null => {
            if (Math.abs(rem) < 0.001) {
              return [...chosen];
            }
            if (rem < -0.001 || idx >= bounded.length) return null;
            const cur = bounded[idx];
            if (cur.sumQty <= rem + 0.001) {
              chosen.push(cur);
              const hit = searchExact(idx + 1, rem - cur.sumQty, chosen);
              if (hit) return hit;
              chosen.pop();
            }
            return searchExact(idx + 1, rem, chosen);
          };

          const bestExactSubset = searchExact(0, shortfallQty, []);

          if (bestExactSubset && bestExactSubset.length > 0) {
            for (const eg of bestExactSubset) {
              picked = [...picked, ...eg.grp];
            }
          } else {
            let remainingShort = shortfallQty;
            for (const eg of extraGroups) {
              if (b.normVeh && !eg.sameVeh) continue;
              if (b.demandDateIso && !eg.sameDate) continue;
              if (eg.sumQty <= remainingShort + 0.001) {
                picked = [...picked, ...eg.grp];
                remainingShort -= eg.sumQty;
              }
            }
          }
        }
      }
    }

    let lineBilledQty = 0;
    const lineObds = new Set<string>();
    const lineObdDates = new Set<string>();
    const lineSapVehicles = new Set<string>();
    const lineSapMats = new Set<string>();
    const lineSapPlants = new Set<string>();
    const rowTraceParts: string[] = [];
    for (const sb of picked) {
      sb.consumed = true;
      lineBilledQty += sb.totalQty;
      if (sb.obdNo) {
        lineObds.add(sb.obdNo);
        ds.obdsForDemand.add(sb.obdNo);
        if (sb.normObd) {
          ds.matchedNormObdSet.add(sb.normObd);
          if (b.existingObdSet.has(sb.normObd)) {
            ds.matchedExistingObdSet.add(sb.normObd);
          }
        }
      }
      if (sb.normVeh) {
        ds.matchedSapNormVehSet.add(sb.normVeh);
      }
      const sbPlant = normalizePlantCode(sb.plantCode) || normalizedPlantOverride;
      if (sbPlant) lineSapPlants.add(sbPlant);
      if (sb.docDateIso) {
        ds.obdDatesForDemand.add(sb.docDateIso);
        lineObdDates.add(sb.docDateIso);
      }
      sb.rowIndices.forEach((ri) => {
        matchedRowIndices.add(ri);
        const srcLine = sapLines[ri];
        if (srcLine) {
          const vClean = (srcLine.vehicleNo || '').trim().toUpperCase();
          if (vClean) lineSapVehicles.add(vClean);
          const mClean = (srcLine.materialCode || '').trim().toUpperCase();
          if (mClean) lineSapMats.add(mClean);
          const pClean = normalizePlantCode(srcLine.plantCode) || normalizedPlantOverride;
          if (pClean) lineSapPlants.add(pClean);
          const dtIso = normalizeDateIso(srcLine.docDateIso);
          if (dtIso) {
            ds.obdDatesForDemand.add(dtIso);
            lineObdDates.add(dtIso);
          }
          const customMatTag =
            srcLine.materialCode &&
            normalizeSkuKey(srcLine.materialCode) !== lg.normMat
              ? `, ${srcLine.materialCode}`
              : '';
          rowTraceParts.push(
            `Row ${srcLine.rowNum}${srcLine.obdNo ? ` (${srcLine.obdNo}${customMatTag})` : customMatTag ? ` (${customMatTag.slice(2)})` : ''}: ${srcLine.billedQty}`
          );
        }
      });
    }

    lg.matched = true;
    ds.matchedLines += 1;
    ds.totalBilled += lineBilledQty;
    const joinedLineObds = Array.from(lineObds).join(', ');
    const sortedLineDates = Array.from(lineObdDates).filter(Boolean).sort();
    const roundedLineBilled = Math.round(lineBilledQty * 100) / 100;
    const primarySapPlant = Array.from(lineSapPlants)[0] || normalizedPlantOverride || '';
    lg.sapBilledQty = roundedLineBilled;
    lg.matchedObds = Array.from(lineObds);
    lg.matchedObdDateIso = sortedLineDates[sortedLineDates.length - 1] || '';
    lg.matchedSapVehicles = Array.from(lineSapVehicles);
    lg.matchedSapMaterials = Array.from(lineSapMats);
    lg.matchedSapPlants = Array.from(lineSapPlants);
    lg.matchedRowDetails = rowTraceParts.join(' + ');

    if (joinedLineObds) {
      ds.matchedLineObds.push({
        salesOrder: lg.salesOrder,
        drCode: lg.drCode,
        materialCode: lg.materialCode,
        obdNo: joinedLineObds,
        obdDateIso: sortedLineDates[sortedLineDates.length - 1] || undefined,
        plantCode: primarySapPlant || undefined,
      });
    }

    const dDateIso = b.demandDateIso || todayIso;
    if (lineBilledQty > 0 && Math.abs(lineBilledQty - lg.plannedQty) >= 0.001) {
      ds.anyMismatch = true;
      mismatches.push({
        demandId: b.demandId,
        demandDateIso: dDateIso,
        vehicleNo: b.vehicleNo,
        colorCode: b.colorCode,
        salesOrder: lg.salesOrder,
        drCode: lg.drCode,
        partyName: lg.partyName,
        materialCode: lg.materialCode,
        productDescription: lg.productDescription,
        plannedQty: lg.plannedQty,
        sapBilledQty: roundedLineBilled,
        diffQty: Math.round((lineBilledQty - lg.plannedQty) * 100) / 100,
        obdNo: joinedLineObds,
        plantCode: primarySapPlant || undefined,
        isFromBackup: meta?.backupDemandIds?.has(b.demandId.trim().toUpperCase()) || undefined,
        matchedRowDetails: lg.matchedRowDetails,
      });
    }
  };

  // =========================================================================
  // GLOBAL MULTI-PASS MATCHING ACROSS ALL DEMANDS
  // Ensures exact Vehicle + Party/SO + Material matches claim their true OBDs
  // across ALL trucks FIRST, preventing earlier demands from stealing another
  // truck's OBD when the same party & SKU is loaded on multiple trucks!
  // =========================================================================
  const runGlobalPass = (
    findCandidates: (ds: DemandRecoState, lg: LineGroupItem, effectiveSo: string) => SapDeliveryBucket[]
  ) => {
    for (const ds of demandStates) {
      for (const lg of ds.lineGroupList) {
        if (lg.matched) continue;
        const effectiveSo = isPlaceholderSoKey(lg.normSo) ? '' : lg.normSo;
        const candidates = findCandidates(ds, lg, effectiveSo);
        if (candidates.length > 0) {
          commitLineMatch(ds, lg, candidates);
        }
      }
    }
  };

  // PASS 0: Verified Already-Punched OBD Lock (releases stale cross-truck mis-punched OBDs so real truck claims them)
  runGlobalPass((ds, lg, effectiveSo) => {
    if (ds.b.existingObdSet.size === 0) return [];
    const obdPool = getBucketsForObdSet(
      lg.lineObdSet.size > 0 ? lg.lineObdSet : ds.b.existingObdSet
    );
    return obdPool.filter((sb) => {
      if (sb.consumed || !sb.normObd) return false;
      if (sb.normMat && lg.normMat && !materialsMatchForSapReco(lg.normMat, sb.normMat)) {
        return false;
      }
      if (effectiveSo && sb.normSo && sb.normSo !== effectiveSo) return false;
      const partyOrSo =
        (Boolean(effectiveSo) && sb.normSo === effectiveSo) ||
        drOrAgMatches(lg, sb) ||
        partyNameMatches(lg, sb);
      if (!partyOrSo) return false;
      if (isStaleCrossTruckExistingObd(ds, lg, sb)) return false;
      return true;
    });
  });

  // PASS 1A: Exact Vehicle + Exact SO + Material + Exact Qty
  runGlobalPass((ds, lg, effectiveSo) => {
    if (!ds.b.normVeh || !effectiveSo || !lg.normMat) return [];
    const soPool = bucketsBySo.get(effectiveSo);
    if (!soPool) return [];
    const base = soPool.filter(
      (sb) =>
        !sb.consumed &&
        sb.normVeh &&
        vehMatchesForSapReco(sb.normVeh, ds.b.normVeh) &&
        materialsMatchForSapReco(lg.normMat, sb.normMat) &&
        isDateCompatibleForDemand(ds, sb, false) &&
        isObdTripCompatibleForLine(ds, sb, lg)
    );
    return obdGroupSumMatchesQty(base, lg.plannedQty);
  });

  // PASS 1B: Exact Vehicle + Exact SO + Material (any qty)
  runGlobalPass((ds, lg, effectiveSo) => {
    if (!ds.b.normVeh || !effectiveSo || !lg.normMat) return [];
    const soPool = bucketsBySo.get(effectiveSo);
    if (!soPool) return [];
    return soPool.filter(
      (sb) =>
        !sb.consumed &&
        sb.normVeh &&
        vehMatchesForSapReco(sb.normVeh, ds.b.normVeh) &&
        materialsMatchForSapReco(lg.normMat, sb.normMat) &&
        isDateCompatibleForDemand(ds, sb, false) &&
        isObdTripCompatibleForLine(ds, sb, lg)
    );
  });

  // PASS 2A: Exact Vehicle + Party (DR/AG/POS or Name) + Material + Non-contradicting SO + Exact Qty
  runGlobalPass((ds, lg, effectiveSo) => {
    if (!ds.b.normVeh || !lg.normMat) return [];
    const vehPool = bucketsByVehKey.get(getVehIndexKey(ds.b.normVeh));
    if (!vehPool) return [];
    const base = vehPool.filter(
      (sb) =>
        !sb.consumed &&
        sb.normVeh &&
        vehMatchesForSapReco(sb.normVeh, ds.b.normVeh) &&
        (drOrAgMatches(lg, sb) || partyNameMatches(lg, sb)) &&
        materialsMatchForSapReco(lg.normMat, sb.normMat) &&
        (!effectiveSo || !sb.normSo || sb.normSo === effectiveSo) &&
        isDateCompatibleForDemand(ds, sb, false) &&
        isObdTripCompatibleForLine(ds, sb, lg)
    );
    return obdGroupSumMatchesQty(base, lg.plannedQty);
  });

  // PASS 2B: Exact Vehicle + Party + Material + Exact Qty (even if SAP billed a sibling SO of the same party on the SAME physical truck!)
  runGlobalPass((ds, lg) => {
    if (!ds.b.normVeh || !lg.normMat) return [];
    const vehPool = bucketsByVehKey.get(getVehIndexKey(ds.b.normVeh));
    if (!vehPool) return [];
    const base = vehPool.filter(
      (sb) =>
        !sb.consumed &&
        sb.normVeh &&
        vehMatchesForSapReco(sb.normVeh, ds.b.normVeh) &&
        (drOrAgMatches(lg, sb) || partyNameMatches(lg, sb)) &&
        materialsMatchForSapReco(lg.normMat, sb.normMat) &&
        isDateCompatibleForDemand(ds, sb, false) &&
        isObdTripCompatibleForLine(ds, sb, lg)
    );
    return obdGroupSumMatchesQty(base, lg.plannedQty);
  });

  // PASS 2C: Exact Vehicle + Party + Material + Non-contradicting SO (any qty)
  runGlobalPass((ds, lg, effectiveSo) => {
    if (!ds.b.normVeh || !lg.normMat) return [];
    const vehPool = bucketsByVehKey.get(getVehIndexKey(ds.b.normVeh));
    if (!vehPool) return [];
    return vehPool.filter(
      (sb) =>
        !sb.consumed &&
        sb.normVeh &&
        vehMatchesForSapReco(sb.normVeh, ds.b.normVeh) &&
        (drOrAgMatches(lg, sb) || partyNameMatches(lg, sb)) &&
        materialsMatchForSapReco(lg.normMat, sb.normMat) &&
        (!effectiveSo || !sb.normSo || sb.normSo === effectiveSo) &&
        isDateCompatibleForDemand(ds, sb, false) &&
        isObdTripCompatibleForLine(ds, sb, lg)
    );
  });

  // PASS 2D: Exact Vehicle + Party + Material (any qty, sibling SO allowed on same truck)
  runGlobalPass((ds, lg) => {
    if (!ds.b.normVeh || !lg.normMat) return [];
    const vehPool = bucketsByVehKey.get(getVehIndexKey(ds.b.normVeh));
    if (!vehPool) return [];
    return vehPool.filter(
      (sb) =>
        !sb.consumed &&
        sb.normVeh &&
        vehMatchesForSapReco(sb.normVeh, ds.b.normVeh) &&
        (drOrAgMatches(lg, sb) || partyNameMatches(lg, sb)) &&
        materialsMatchForSapReco(lg.normMat, sb.normMat) &&
        isDateCompatibleForDemand(ds, sb, false) &&
        isObdTripCompatibleForLine(ds, sb, lg)
    );
  });

  // PASS 3A: Demand-Anchored OBD / Anchored SAP Vehicle / 1-char Vehicle Typo + Party/SO + Material + Exact Qty
  // (e.g. Demand PB29G9986 vs VL06O PB29G9886 — matches its true OBD PNL8125670 cleanly without stealing other trucks!)
  runGlobalPass((ds, lg, effectiveSo) => {
    if (!lg.normMat) return [];
    const base = allBuckets.filter((sb) => {
      if (sb.consumed) return false;
      if (otherDemandHasExactVehicleClaim(sb, ds.b.demandId)) return false;
      const anchored =
        (Boolean(sb.normObd) && ds.matchedNormObdSet.has(sb.normObd)) ||
        (Boolean(sb.normVeh) && ds.matchedSapNormVehSet.has(sb.normVeh)) ||
        (Boolean(ds.b.normVeh) && Boolean(sb.normVeh) && vehNearMatchesForSapReco(sb.normVeh, ds.b.normVeh));
      if (!anchored) return false;
      if (!materialsMatchForSapReco(lg.normMat, sb.normMat)) return false;
      const partyOrSo =
        (Boolean(effectiveSo) && sb.normSo === effectiveSo) ||
        drOrAgMatches(lg, sb) ||
        partyNameMatches(lg, sb);
      if (!partyOrSo) return false;
      return isDateCompatibleForDemand(ds, sb, false) && isObdTripCompatibleForLine(ds, sb, lg);
    });
    return obdGroupSumMatchesQty(base, lg.plannedQty);
  });

  // PASS 3B: Demand-Anchored OBD / Anchored SAP Vehicle / 1-char Vehicle Typo + Party/SO + Material (any qty)
  runGlobalPass((ds, lg, effectiveSo) => {
    if (!lg.normMat) return [];
    return allBuckets.filter((sb) => {
      if (sb.consumed) return false;
      if (otherDemandHasExactVehicleClaim(sb, ds.b.demandId)) return false;
      const anchored =
        (Boolean(sb.normObd) && ds.matchedNormObdSet.has(sb.normObd)) ||
        (Boolean(sb.normVeh) && ds.matchedSapNormVehSet.has(sb.normVeh)) ||
        (Boolean(ds.b.normVeh) && Boolean(sb.normVeh) && vehNearMatchesForSapReco(sb.normVeh, ds.b.normVeh));
      if (!anchored) return false;
      if (!materialsMatchForSapReco(lg.normMat, sb.normMat)) return false;
      const partyOrSo =
        (Boolean(effectiveSo) && sb.normSo === effectiveSo) ||
        drOrAgMatches(lg, sb) ||
        partyNameMatches(lg, sb);
      if (!partyOrSo) return false;
      return isDateCompatibleForDemand(ds, sb, false) && isObdTripCompatibleForLine(ds, sb, lg);
    });
  });

  // PASS 4A: Exact SO + Material + Exact Qty (when Vehicle is blank or changed at gate, avoiding other trucks' exact claims)
  runGlobalPass((ds, lg, effectiveSo) => {
    if (!effectiveSo || !lg.normMat) return [];
    const soPool = bucketsBySo.get(effectiveSo);
    if (!soPool) return [];
    const base = soPool.filter(
      (sb) =>
        !sb.consumed &&
        !otherDemandHasExactVehicleClaim(sb, ds.b.demandId) &&
        materialsMatchForSapReco(lg.normMat, sb.normMat) &&
        isDateCompatibleForDemand(ds, sb, false)
    );
    return obdGroupSumMatchesQty(base, lg.plannedQty);
  });

  // PASS 4B: Exact SO + Material (any qty, avoiding other trucks' exact claims)
  runGlobalPass((ds, lg, effectiveSo) => {
    if (!effectiveSo || !lg.normMat) return [];
    const soPool = bucketsBySo.get(effectiveSo);
    if (!soPool) return [];
    return soPool.filter(
      (sb) =>
        !sb.consumed &&
        !otherDemandHasExactVehicleClaim(sb, ds.b.demandId) &&
        materialsMatchForSapReco(lg.normMat, sb.normMat) &&
        isDateCompatibleForDemand(ds, sb, false)
    );
  });

  // PASS 4C: Header-level SO match ONLY when SAP file has NO Material codes
  runGlobalPass((ds, _lg, effectiveSo) => {
    if (!effectiveSo || sapHasMaterialCodes) return [];
    const soPool = bucketsBySo.get(effectiveSo);
    if (!soPool) return [];
    return soPool.filter(
      (sb) =>
        !sb.consumed &&
        !otherDemandHasExactVehicleClaim(sb, ds.b.demandId) &&
        !sb.normMat &&
        isDateCompatibleForDemand(ds, sb, false)
    );
  });

  // PASS 5A: DR/AG/POS + Material + Exact Qty (preferring non-conflicting vehicles)
  runGlobalPass((ds, lg, effectiveSo) => {
    if (!(lg.normDrKey || lg.normAgKey || lg.normPosKey) || !lg.normMat) return [];
    const partyPool = getBucketsForPartyKeys(lg);
    if (partyPool.length === 0) return [];
    const base = partyPool.filter(
      (sb) =>
        !sb.consumed &&
        !otherDemandHasExactVehicleClaim(sb, ds.b.demandId) &&
        drOrAgMatches(lg, sb) &&
        materialsMatchForSapReco(lg.normMat, sb.normMat) &&
        (!effectiveSo || !sb.normSo || sb.normSo === effectiveSo) &&
        isDateCompatibleForDemand(ds, sb, false) &&
        isObdTripCompatibleForLine(ds, sb, lg)
    );
    return obdGroupSumMatchesQty(base, lg.plannedQty);
  });

  // PASS 5B: DR/AG/POS + Material (any qty, avoiding other trucks' exact claims)
  runGlobalPass((ds, lg, effectiveSo) => {
    if (!(lg.normDrKey || lg.normAgKey || lg.normPosKey) || !lg.normMat) return [];
    const partyPool = getBucketsForPartyKeys(lg);
    if (partyPool.length === 0) return [];
    return partyPool.filter(
      (sb) =>
        !sb.consumed &&
        !otherDemandHasExactVehicleClaim(sb, ds.b.demandId) &&
        drOrAgMatches(lg, sb) &&
        materialsMatchForSapReco(lg.normMat, sb.normMat) &&
        (!effectiveSo || !sb.normSo || sb.normSo === effectiveSo) &&
        isDateCompatibleForDemand(ds, sb, false) &&
        isObdTripCompatibleForLine(ds, sb, lg)
    );
  });

  // PASS 6A: Existing OBD (+ Material) ONLY if neither SO nor DR explicitly contradicts this line
  runGlobalPass((ds, lg, effectiveSo) => {
    if (ds.b.existingObdSet.size === 0) return [];
    const obdPool = getBucketsForObdSet(ds.b.existingObdSet);
    if (obdPool.length === 0) return [];
    return obdPool.filter((sb) => {
      if (sb.consumed || !sb.normObd) return false;
      if (sb.normMat && lg.normMat && !materialsMatchForSapReco(lg.normMat, sb.normMat)) {
        return false;
      }
      if (effectiveSo && sb.normSo && sb.normSo !== effectiveSo) return false;
      if (lg.normDrKey && sb.normDrKey && sb.normDrKey !== lg.normDrKey) return false;
      return true;
    });
  });

  // PASS 6B: Vehicle + Material when SO or DR is missing on archive side
  runGlobalPass((ds, lg, effectiveSo) => {
    if (!lg.normMat || !ds.b.normVeh || (effectiveSo && lg.normDrKey)) return [];
    const vehPool = bucketsByVehKey.get(getVehIndexKey(ds.b.normVeh));
    if (!vehPool) return [];
    return vehPool.filter(
      (sb) =>
        !sb.consumed &&
        sb.normVeh &&
        vehMatchesForSapReco(sb.normVeh, ds.b.normVeh) &&
        materialsMatchForSapReco(lg.normMat, sb.normMat) &&
        (!effectiveSo || !sb.normSo || sb.normSo === effectiveSo) &&
        (!lg.normDrKey || !sb.normDrKey || sb.normDrKey === lg.normDrKey) &&
        isDateCompatibleForDemand(ds, sb, true) &&
        isObdTripCompatibleForLine(ds, sb, lg)
    );
  });

  // PASS 6C: Dispatch Register / Staggered VL06O match: same Vehicle + Material + (DR/AG/POS OR Party OR unlabelled same-date)
  runGlobalPass((ds, lg, effectiveSo) => {
    if (!ds.b.normVeh) return [];
    return allBuckets.filter((sb) => {
      if (sb.consumed || !sb.normVeh) return false;
      if (!vehMatchesForSapReco(sb.normVeh, ds.b.normVeh)) return false;
      if (!isObdTripCompatibleForLine(ds, sb, lg)) return false;
      if (effectiveSo && sb.normSo && sb.normSo !== effectiveSo) return false;
      const matOk =
        !sb.normMat || !lg.normMat || materialsMatchForSapReco(lg.normMat, sb.normMat);
      if (!matOk) return false;
      const drMatch = drOrAgMatches(lg, sb);
      const pMatch = partyNameMatches(lg, sb);
      if (drMatch || pMatch) {
        return isDateCompatibleForDemand(ds, sb, false);
      }
      return (
        !sb.normSo &&
        !sb.normDrKey &&
        !sb.normParty &&
        isDateCompatibleForDemand(ds, sb, true)
      );
    });
  });

  // PASS 6D: Party Name + Material fallback when VL06O omits Vehicle No & DR Code
  runGlobalPass((ds, lg, effectiveSo) => {
    if (!lg.normParty || !lg.normMat) return [];
    return allBuckets.filter(
      (sb) =>
        !sb.consumed &&
        !otherDemandHasExactVehicleClaim(sb, ds.b.demandId) &&
        partyNameMatches(lg, sb) &&
        materialsMatchForSapReco(lg.normMat, sb.normMat) &&
        (!effectiveSo || !sb.normSo || sb.normSo === effectiveSo) &&
        (!ds.b.normVeh || !sb.normVeh || vehMatchesForSapReco(sb.normVeh, ds.b.normVeh)) &&
        isDateCompatibleForDemand(ds, sb, false) &&
        isObdTripCompatibleForLine(ds, sb, lg)
    );
  });

  // PASS 6E: Final safety net for genuine gate-swapped vehicle lines (remaining unconsumed exact SO or DR+Material)
  runGlobalPass((ds, lg, effectiveSo) => {
    if (!lg.normMat) return [];
    if (effectiveSo) {
      const bySo = allBuckets.filter(
        (sb) =>
          !sb.consumed &&
          sb.normSo === effectiveSo &&
          materialsMatchForSapReco(lg.normMat, sb.normMat) &&
          isDateCompatibleForDemand(ds, sb, false)
      );
      if (bySo.length > 0) return bySo;
    }
    if (lg.normDrKey || lg.normAgKey || lg.normPosKey) {
      return allBuckets.filter(
        (sb) =>
          !sb.consumed &&
          drOrAgMatches(lg, sb) &&
          materialsMatchForSapReco(lg.normMat, sb.normMat) &&
          (!effectiveSo || !sb.normSo || sb.normSo === effectiveSo) &&
          isDateCompatibleForDemand(ds, sb, false) &&
          isObdTripCompatibleForLine(ds, sb, lg)
      );
    }
    return [];
  });

  // PASS 7: Backdated Material Avail. Date / Planned GI recovery for Partial SOs
  // In SAP S/4HANA Cloud VL06O, a partial delivery created today (e.g. 100 bags of a 200-bag SO)
  // often carries the original Sales Order's older Material Avail. Date / Planned GI (e.g. 17.12 vs 19.12).
  // Runs LAST so all same/future-date demands claim their OBDs first; requires exact Vehicle + Material
  // + (SO or DR/AG/POS or Party) and an unconsumed bucket so double-trips are never falsely merged.
  runGlobalPass((ds, lg, effectiveSo) => {
    if (!ds.b.normVeh || !lg.normMat) return [];
    const base = allBuckets.filter((sb) => {
      if (sb.consumed || !sb.normVeh) return false;
      if (!vehMatchesForSapReco(sb.normVeh, ds.b.normVeh)) return false;
      if (!materialsMatchForSapReco(lg.normMat, sb.normMat)) return false;
      if (!isObdTripCompatibleForLine(ds, sb, lg)) return false;
      const partyOrSo =
        (Boolean(effectiveSo) && Boolean(sb.normSo) && sb.normSo === effectiveSo) ||
        drOrAgMatches(lg, sb) ||
        partyNameMatches(lg, sb);
      if (!partyOrSo) return false;
      if (effectiveSo && sb.normSo && sb.normSo !== effectiveSo) return false;
      return true;
    });
    if (base.length === 0) return [];
    const exactQty = obdGroupSumMatchesQty(base, lg.plannedQty);
    return exactQty.length > 0 ? exactQty : base;
  });

  // =========================================================================
  // EXTRA / UNPLANNED SAP ATTRIBUTION (SAME MATCHED OBD OR UNIQUE SAME-DATE TRUCK)
  // Captures cases where Planned Demand was 86 bags but SAP billed 91 bags across
  // the same OBD(s) or same physical truck + date (e.g. an extra 5-bag SKU/party
  // added directly in SAP without being in the Demand), so Diff shows +5 & MISMATCH!
  // =========================================================================
  const attributedExtraByRowIdx = new Map<
    number,
    { demandId: string; colorCode: string; vehicleNo: string }
  >();

  for (const sb of allBuckets) {
    if (sb.consumed || sb.totalQty <= 0) continue;

    let ownerDs: DemandRecoState | undefined;

    // Rule 1: Exact same matched or punched SAP OBD already belonging to a Demand
    if (sb.normObd) {
      const obdOwners = demandStates.filter((ds) => {
        const ownsObd =
          ds.matchedNormObdSet.has(sb.normObd) || ds.b.existingObdSet.has(sb.normObd);
        if (!ownsObd) return false;
        if (sb.docDateIso && ds.b.demandDateIso && sb.docDateIso < ds.b.demandDateIso) {
          return false;
        }
        if (sb.normVeh && ds.b.normVeh) {
          return (
            vehMatchesForSapReco(sb.normVeh, ds.b.normVeh) ||
            ds.matchedSapNormVehSet.has(sb.normVeh)
          );
        }
        return true;
      });
      if (obdOwners.length === 1) {
        ownerDs = obdOwners[0];
      } else if (obdOwners.length > 1) {
        ownerDs =
          obdOwners.find((ds) => ds.matchedNormObdSet.has(sb.normObd)) || obdOwners[0];
      }
    }

    // Rule 2: Same physical truck + same date when ONLY ONE demand exists for that truck+date
    // and that demand already matched VL06O (prevents Double-Trip cross-attribution).
    if (!ownerDs && sb.normVeh) {
      const sameVehDateDemands = demandStates.filter((ds) => {
        const vehOk =
          (Boolean(ds.b.normVeh) && vehMatchesForSapReco(sb.normVeh, ds.b.normVeh)) ||
          ds.matchedSapNormVehSet.has(sb.normVeh);
        if (!vehOk) return false;
        if (sb.docDateIso) {
          if (ds.b.demandDateIso && sb.docDateIso < ds.b.demandDateIso) return false;
          return (
            ds.obdDatesForDemand.has(sb.docDateIso) ||
            ds.b.demandDateIso === sb.docDateIso ||
            ds.b.obdDateIso === sb.docDateIso
          );
        }
        return ds.matchedLines > 0;
      });
      if (sameVehDateDemands.length === 1 && sameVehDateDemands[0].matchedLines > 0) {
        ownerDs = sameVehDateDemands[0];
      }
    }

    if (ownerDs) {
      ownerDs.extraSapBuckets.push(sb);
      ownerDs.extraUnplannedBilled += sb.totalQty;
      ownerDs.totalBilled += sb.totalQty;
      ownerDs.anyMismatch = true;
      if (sb.obdNo) {
        ownerDs.obdsForDemand.add(sb.obdNo);
        if (sb.normObd) ownerDs.matchedNormObdSet.add(sb.normObd);
      }
      if (sb.docDateIso) {
        ownerDs.obdDatesForDemand.add(sb.docDateIso);
      }
      if (sb.normVeh) {
        ownerDs.matchedSapNormVehSet.add(sb.normVeh);
      }
      sb.rowIndices.forEach((ri) => {
        attributedExtraByRowIdx.set(ri, {
          demandId: ownerDs!.b.demandId,
          colorCode: ownerDs!.b.colorCode,
          vehicleNo: ownerDs!.b.vehicleNo,
        });
      });
    }
  }

  // Finalize per-demand summaries & detailed audit rows after ALL global passes complete
  demandStates.forEach((ds) => {
    const {
      b,
      lineGroups,
      lineGroupList,
      obdsForDemand,
      obdDatesForDemand,
      matchedLineObds,
      matchedLines,
      totalPlanned,
      totalBilled,
      extraSapBuckets,
      anyMismatch,
    } = ds;

    const dDateIso = b.demandDateIso || todayIso;
    const roundedPlanned = Math.round(totalPlanned * 100) / 100;
    const roundedBilled = Math.round(totalBilled * 100) / 100;
    const diffBags = Math.round((roundedBilled - roundedPlanned) * 100) / 100;
    const unbilledGapBags = Math.max(0, Math.round((roundedPlanned - roundedBilled) * 100) / 100);
    const vl06oMatched = matchedLines > 0;
    const hasDemandQtyMismatch =
      anyMismatch ||
      (vl06oMatched && (Math.abs(diffBags) >= 0.001 || extraSapBuckets.length > 0));
    const suggestedList = Array.from(obdsForDemand);

    extraSapBuckets.forEach((sb) => {
      const sampleLine = sb.rowIndices.length > 0 ? sapLines[sb.rowIndices[0]] : undefined;
      const rowTraceParts = sb.rowIndices
        .map((ri) => {
          const sl = sapLines[ri];
          if (!sl) return '';
          return `Extra Row ${sl.rowNum}${sl.obdNo ? ` (${sl.obdNo})` : ''}: +${sl.billedQty}`;
        })
        .filter(Boolean);
      const roundedExtraQty = Math.round(sb.totalQty * 100) / 100;
      mismatches.push({
        demandId: b.demandId,
        demandDateIso: dDateIso,
        vehicleNo: b.vehicleNo,
        colorCode: b.colorCode,
        salesOrder: sampleLine?.salesOrder || '',
        drCode: sampleLine?.drCode || '',
        partyName: sb.partyName || sampleLine?.partyName || '',
        materialCode: sb.materialCode || sampleLine?.materialCode || '',
        productDescription:
          sampleLine?.productDescription || sb.materialCode || 'Extra / Unplanned SAP Line',
        plannedQty: 0,
        sapBilledQty: roundedExtraQty,
        diffQty: roundedExtraQty,
        obdNo: sb.obdNo || '',
        plantCode: sb.plantCode || normalizedPlantOverride || undefined,
        isFromBackup: meta?.backupDemandIds?.has(b.demandId.trim().toUpperCase()) || undefined,
        isExtraUnplanned: true,
        matchedRowDetails: rowTraceParts.join(' + ') || 'Extra SAP row (not in Demand)',
      });
    });

    // Check if any matched line is still missing its matched OBD or SAP Punched status
    const hasMissingMatchedLineObd = matchedLineObds.some((ml) => {
      const mlSo = normalizeSapDocKey(ml.salesOrder);
      const mlDr = normalizeSapDrKey(ml.drCode);
      const mlMat = normalizeSkuKey(ml.materialCode);
      const mlObds = parseObdTokenSet(ml.obdNo);
      return b.records.some((r) => {
        const rSo = normalizeSapDocKey(r.salesOrder);
        const rDr = normalizeSapDrKey(r.drCode);
        const rMat = normalizeSkuKey(r.materialCode);
        if (rSo !== mlSo || rDr !== mlDr || rMat !== mlMat) return false;
        if (!/SAP\s*PUNCHED|BILLED/i.test(r.status || '')) return true;
        const rObds = parseObdTokenSet(r.sapObdNo);
        return Array.from(mlObds).some((tok) => !rObds.has(tok));
      });
    });
    const hasNewSuggestedObd = suggestedList.some(
      (obd) => !b.existingObdSet.has(normalizeSapDocKey(obd))
    );
    const needsObdUpdate =
      suggestedList.length > 0 && (hasMissingMatchedLineObd || hasNewSuggestedObd);

    const sapMatchedObdDates = Array.from(obdDatesForDemand).filter(Boolean).sort();
    const sapMatchedObdDate = sapMatchedObdDates[sapMatchedObdDates.length - 1] || '';
    const hasExistingObd = Boolean(b.existingObd?.trim());
    const hasPriorPunchedStatus = /SAP\s*PUNCHED|BILLED/i.test(b.status || '');
    const hasObdRecord = hasExistingObd || hasPriorPunchedStatus;
    const isSapAutoCreated =
      b.records.length > 0 &&
      b.records.every((r) => /^SAP-/i.test(String(r.salesOrder || '').trim()));

    let effectiveObdDateIso = '';
    if (vl06oMatched) {
      effectiveObdDateIso = sapMatchedObdDate || b.obdDateIso || recoDateIso;
    } else if (hasObdRecord) {
      effectiveObdDateIso = b.obdDateIso || dDateIso;
    }

    let recoCategory: SapBillingRecoCategory;
    if (vl06oMatched) {
      if (dDateIso < recoDateIso) {
        recoCategory =
          effectiveObdDateIso && effectiveObdDateIso < recoDateIso
            ? 'OLDER_OBD_EARLIER'
            : 'CARRY_FWD_OBD_TODAY';
      } else {
        recoCategory = 'TODAY_OBD_TODAY';
      }
    } else if (isSapAutoCreated && hasObdRecord) {
      recoCategory = 'SAP_OBD_ABSENT_IN_FILE';
    } else if (hasObdRecord) {
      if (dDateIso < recoDateIso) {
        recoCategory =
          effectiveObdDateIso === recoDateIso
            ? 'CARRY_FWD_OBD_TODAY'
            : 'OLDER_OBD_EARLIER';
      } else {
        recoCategory =
          effectiveObdDateIso === recoDateIso ? 'TODAY_OBD_TODAY' : 'CARRY_FWD_NEXT_DAY';
      }
    } else {
      recoCategory = dDateIso >= recoDateIso ? 'CARRY_FWD_NEXT_DAY' : 'OLDER_STILL_OPEN';
    }

    const sapAutoObdAbsent = !vl06oMatched && recoCategory === 'SAP_OBD_ABSENT_IN_FILE';
    const alreadyObdEarlier =
      !vl06oMatched && recoCategory === 'OLDER_OBD_EARLIER' && hasObdRecord;
    const obdPunchedNotInFile =
      !vl06oMatched && !sapAutoObdAbsent && recoCategory === 'TODAY_OBD_TODAY' && hasObdRecord;
    const zeroOutNonPendingGap = sapAutoObdAbsent || alreadyObdEarlier || obdPunchedNotInFile;
    const rowDiffBags = zeroOutNonPendingGap ? 0 : diffBags;
    const rowUnbilledGapBags = zeroOutNonPendingGap ? 0 : unbilledGapBags;

    summaryDemandRows.push({
      demandId: b.demandId,
      demandDateIso: dDateIso,
      obdDateIso: effectiveObdDateIso || undefined,
      recoCategory,
      isToday: dDateIso === todayIso,
      isBackdate: dDateIso < todayIso,
      vehicleNo: b.vehicleNo,
      colorCode: b.colorCode,
      route: b.route,
      status: b.status,
      existingObdNo: b.existingObd,
      suggestedObdNos: suggestedList,
      vl06oMatched,
      alreadyObdEarlier,
      sapAutoObdAbsent,
      obdPunchedNotInFile,
      matchedLines,
      totalLines: lineGroups.size,
      plannedBags: roundedPlanned,
      sapBilledBags: roundedBilled,
      diffBags: rowDiffBags,
      unbilledGapBags: rowUnbilledGapBags,
      hasMismatch: hasDemandQtyMismatch,
    });

    const dDateIsoAudit = b.demandDateIso || todayIso;
    lineGroupList.forEach((lg, lineIdx) => {
      const sapQty = lg.matched ? lg.sapBilledQty : 0;
      const diff = Math.round((sapQty - lg.plannedQty) * 100) / 100;
      const sapVehJoined = lg.matchedSapVehicles.join(', ');
      const vehicleMismatch = Boolean(
        b.normVeh &&
          lg.matchedSapVehicles.some((sv) => !vehMatchesForSapReco(normalizeSapVehKey(sv), b.normVeh))
      );
      const sapMatJoined = lg.matchedSapMaterials.join(', ');
      const hasVariantSwap = Boolean(
        lg.matchedSapMaterials.some((sm) => {
          const nsm = normalizeSkuKey(sm);
          return nsm && lg.normMat && nsm !== lg.normMat;
        })
      );
      const isAtpSplit = lg.matchedObds.length > 1;
      let auditStatus: SapBillingLineAuditStatus;
      let diagnosisReason = '';
      let isIssue = false;

      const plannedPlant = normalizePlantCode(lg.plannedPlantCode);
      const sapPlant = normalizePlantCode(lg.matchedSapPlants[0]) || (lg.matched ? normalizedPlantOverride : '');
      const plantMismatch = Boolean(
        lg.matched && sapPlant && plannedPlant && sapPlant !== plannedPlant
      );

      if (lg.matched && sapQty > 0) {
        if (diff < -0.001) {
          auditStatus = 'SHORT_BILLED';
          isIssue = true;
          diagnosisReason = `Short Billed (${diff} bags): Demand ${lg.plannedQty} vs SAP ${sapQty}${
            isAtpSplit ? ` (${lg.matchedObds.length} OBDs combined)` : ''
          } — ATP stock shortage, credit limit cut, ya partial loading.`;
        } else if (diff > 0.001) {
          auditStatus = 'OVER_BILLED';
          isIssue = true;
          diagnosisReason = `Over Billed (+${diff} bags): Demand ${lg.plannedQty} se zyada SAP ${sapQty} bill hua — VL06O Qty column (Order vs GI/Picked) ya extra loading check karein.`;
        } else if (isAtpSplit) {
          auditStatus = 'MATCHED_ATP_SPLIT';
          diagnosisReason = `ATP Split Combined OK: ${lg.matchedObds.length} OBDs (${lg.matchedObds.join(
            ' + '
          )}) milkar exact ${lg.plannedQty} bags match hue.`;
        } else if (hasVariantSwap) {
          auditStatus = 'SKU_VARIANT_SWAP';
          diagnosisReason = `Custom Feed / Variant Swap: Planned ${lg.materialCode} -> SAP billed as ${sapMatJoined} (${sapQty} bags exact).`;
        } else {
          auditStatus = 'MATCHED_EXACT';
          diagnosisReason = `100% Exact Match (${lg.plannedQty} bags · OBD ${
            lg.matchedObds.join(', ') || b.existingObd || '—'
          }).`;
        }
        if (vehicleMismatch) {
          isIssue = true;
          diagnosisReason += ` ⚠️ Gaadi No mismatch: Demand ${b.vehicleNo} vs SAP ${sapVehJoined}!`;
        }
        if (plantMismatch) {
          isIssue = true;
          diagnosisReason += ` 🏭 Plant Shift: Demand/Order Plant ${plannedPlant} → SAP VL06O ${sapPlant} (Sync Plant karein)!`;
        }
      } else if (vl06oMatched) {
        auditStatus = 'UNBILLED_LINE';
        isIssue = true;
        const effectiveSoCheck = isPlaceholderSoKey(lg.normSo) ? '' : lg.normSo;
        const sapOtherHint = sapLines.find(
          (sl) =>
            (effectiveSoCheck && normalizeSapDocKey(sl.salesOrder) === effectiveSoCheck) ||
            (lg.normDrKey && normalizeSapDrKey(sl.drCode) === lg.normDrKey)
        );
        if (sapOtherHint) {
          diagnosisReason = `Same truck (${b.vehicleNo}) ki baaki ${matchedLines}/${lineGroupList.length} lines bill hui, par ye SKU/line 0 hai (SAP mein ${
            sapOtherHint.materialCode || 'other'
          } / Qty ${sapOtherHint.billedQty} / Veh ${sapOtherHint.vehicleNo || '—'} dikh raha — check karein).`;
        } else {
          diagnosisReason = `Same truck (${b.vehicleNo}) ki baaki ${matchedLines}/${lineGroupList.length} lines bill ho gayi, par ye party/SKU VL06O mein 0 bill hai — ATP cut, Credit Block, ya VL01N pending!`;
        }
      } else {
        auditStatus = 'NO_SAP_MATCH';
        const isPriorObdAudit =
          !sapAutoObdAbsent &&
          (obdPunchedNotInFile || (Boolean(b.existingObd) && dDateIsoAudit < recoDateIso));
        isIssue = !sapAutoObdAbsent && !isPriorObdAudit;
        diagnosisReason = sapAutoObdAbsent
          ? `SAP-Auto Demand (${b.existingObd || lg.salesOrder}) aaj ki latest VL06O file mein nahi mili — purane VL06O export se auto-create hui thi (cancelled ya already closed).`
          : b.existingObd
          ? `Punched OBD (${b.existingObd}) is VL06O Excel mein nahi mila (purani date, PGI/closed, ya VL06O date filter check karein).`
          : `Poori gaadi (${b.vehicleNo}) ki koi bhi line VL06O sheet mein nahi mili — SAP billing pending hai ya SO/Date mismatch.`;
      }

      const isPriorObdAuditRow =
        auditStatus === 'NO_SAP_MATCH' &&
        !sapAutoObdAbsent &&
        (obdPunchedNotInFile || (Boolean(b.existingObd) && dDateIsoAudit < recoDateIso));
      const auditDiffQty = auditStatus === 'NO_SAP_MATCH' && !isIssue ? 0 : diff;

      lineAuditRows.push({
        auditId: `DEM::${b.demandId}::${lineIdx}::${lg.groupKey}`,
        source: 'DEMAND_LINE',
        auditStatus,
        demandId: b.demandId,
        colorCode: b.colorCode,
        demandDateIso: dDateIsoAudit,
        route: b.route,
        vehicleNo: b.vehicleNo,
        sapVehicleNo: sapVehJoined,
        vehicleMismatch,
        salesOrder: lg.salesOrder,
        drCode: lg.drCode,
        agNo: lg.agNo,
        partyName: lg.partyName,
        materialCode: lg.materialCode,
        sapMaterialCode: sapMatJoined || lg.materialCode,
        productDescription: lg.productDescription,
        plannedQty: lg.plannedQty,
        sapBilledQty: sapQty,
        diffQty: auditDiffQty,
        obdNo: lg.matchedObds.join(', ') || b.existingObd || '',
        obdDateIso: lg.matchedObdDateIso || effectiveObdDateIso || undefined,
        obdCount: lg.matchedObds.length,
        matchedRowDetails: lg.matchedRowDetails || undefined,
        diagnosisReason,
        isIssue,
        plantCode: sapPlant || plannedPlant || undefined,
        plannedPlantCode: plannedPlant || undefined,
        sapPlantCode: sapPlant || undefined,
        plantMismatch,
        isSapAutoAbsent: auditStatus === 'NO_SAP_MATCH' && sapAutoObdAbsent ? true : undefined,
        isPriorObdNotInFile: isPriorObdAuditRow ? true : undefined,
      });
    });

    if (vl06oMatched) {
      demandMatches.push({
        demandId: b.demandId,
        demandDateIso: dDateIso,
        vehicleNo: b.vehicleNo,
        colorCode: b.colorCode,
        route: b.route,
        currentStatus: b.status,
        existingObdNo: b.existingObd,
        suggestedObdNos: suggestedList,
        suggestedObdDateIso: effectiveObdDateIso || recoDateIso,
        matchedLines,
        totalLines: lineGroups.size,
        plannedQty: roundedPlanned,
        sapBilledQty: roundedBilled,
        hasMismatch: hasDemandQtyMismatch,
        needsObdUpdate,
        isFromBackup: meta?.backupDemandIds?.has(b.demandId.trim().toUpperCase()) || undefined,
        matchedLineObds,
      });
    }
  });

  const bucketMap = new Map<string, SapBillingDateBucket>();
  for (const dr of summaryDemandRows) {
    let db = bucketMap.get(dr.demandDateIso);
    if (!db) {
      db = {
        dateIso: dr.demandDateIso,
        label: dr.isToday ? `Today (${formatDisplayDate(dr.demandDateIso)})` : formatDisplayDate(dr.demandDateIso),
        isToday: dr.isToday,
        isBackdate: dr.isBackdate,
        totalDemands: 0,
        vl06oMatchedDemands: 0,
        priorObdDemands: 0,
        absentSapAutoDemands: 0,
        vl06oPendingDemands: 0,
        plannedBags: 0,
        sapBilledBags: 0,
        diffBags: 0,
        unbilledGapBags: 0,
        mismatchDemands: 0,
      };
      bucketMap.set(dr.demandDateIso, db);
    }
    db.totalDemands += 1;
    if (dr.vl06oMatched) db.vl06oMatchedDemands += 1;
    else if (dr.sapAutoObdAbsent) db.absentSapAutoDemands = (db.absentSapAutoDemands || 0) + 1;
    else if (dr.alreadyObdEarlier || dr.obdPunchedNotInFile) db.priorObdDemands = (db.priorObdDemands || 0) + 1;
    else db.vl06oPendingDemands += 1;
    db.plannedBags = Math.round((db.plannedBags + dr.plannedBags) * 100) / 100;
    db.sapBilledBags = Math.round((db.sapBilledBags + dr.sapBilledBags) * 100) / 100;
    db.diffBags = Math.round((db.diffBags + dr.diffBags) * 100) / 100;
    db.unbilledGapBags = Math.round((db.unbilledGapBags + dr.unbilledGapBags) * 100) / 100;
    if (dr.hasMismatch) db.mismatchDemands += 1;
  }

  const dateBuckets = Array.from(bucketMap.values()).sort((a, b) => {
    if (a.isToday !== b.isToday) return a.isToday ? -1 : 1;
    return b.dateIso.localeCompare(a.dateIso);
  });

  const todayBucket: SapBillingDateBucket = bucketMap.get(todayIso) || {
    dateIso: todayIso,
    label: `Today (${formatDisplayDate(todayIso)})`,
    isToday: true,
    isBackdate: false,
    totalDemands: 0,
    vl06oMatchedDemands: 0,
    priorObdDemands: 0,
    vl06oPendingDemands: 0,
    plannedBags: 0,
    sapBilledBags: 0,
    diffBags: 0,
    unbilledGapBags: 0,
    mismatchDemands: 0,
  };

  const backBuckets = dateBuckets.filter((b) => b.isBackdate);
  const backPlanned = Math.round(backBuckets.reduce((s, b) => s + b.plannedBags, 0) * 100) / 100;
  const backBilled = Math.round(backBuckets.reduce((s, b) => s + b.sapBilledBags, 0) * 100) / 100;
  const backdateTotals = {
    datesCount: backBuckets.length,
    totalDemands: backBuckets.reduce((s, b) => s + b.totalDemands, 0),
    vl06oMatchedDemands: backBuckets.reduce((s, b) => s + b.vl06oMatchedDemands, 0),
    vl06oPendingDemands: backBuckets.reduce((s, b) => s + b.vl06oPendingDemands, 0),
    plannedBags: backPlanned,
    sapBilledBags: backBilled,
    diffBags: Math.round((backBilled - backPlanned) * 100) / 100,
    unbilledGapBags: Math.round(backBuckets.reduce((s, b) => s + b.unbilledGapBags, 0) * 100) / 100,
    mismatchDemands: backBuckets.reduce((s, b) => s + b.mismatchDemands, 0),
  };

  const grandPlanned = Math.round(dateBuckets.reduce((s, b) => s + b.plannedBags, 0) * 100) / 100;
  const grandBilled = Math.round(dateBuckets.reduce((s, b) => s + b.sapBilledBags, 0) * 100) / 100;
  const grandTotals = {
    totalDemands: dateBuckets.reduce((s, b) => s + b.totalDemands, 0),
    vl06oMatchedDemands: dateBuckets.reduce((s, b) => s + b.vl06oMatchedDemands, 0),
    vl06oPendingDemands: dateBuckets.reduce((s, b) => s + b.vl06oPendingDemands, 0),
    plannedBags: grandPlanned,
    sapBilledBags: grandBilled,
    diffBags: Math.round((grandBilled - grandPlanned) * 100) / 100,
    unbilledGapBags: Math.round(dateBuckets.reduce((s, b) => s + b.unbilledGapBags, 0) * 100) / 100,
    mismatchDemands: dateBuckets.reduce((s, b) => s + b.mismatchDemands, 0),
  };

  const todayObdRows = summaryDemandRows.filter((r) => r.recoCategory === 'TODAY_OBD_TODAY');
  const carryFwdObdTodayRows = summaryDemandRows.filter(
    (r) => r.recoCategory === 'CARRY_FWD_OBD_TODAY'
  );
  const carryFwdNextDayRows = summaryDemandRows.filter(
    (r) => r.recoCategory === 'CARRY_FWD_NEXT_DAY'
  );

  const todayObdToday = {
    demandsCount: todayObdRows.length,
    plannedBags: Math.round(todayObdRows.reduce((s, r) => s + r.plannedBags, 0) * 100) / 100,
    sapBilledBags:
      Math.round(
        todayObdRows.reduce(
          (s, r) => s + (r.vl06oMatched ? r.sapBilledBags : r.plannedBags),
          0
        ) * 100
      ) / 100,
  };
  const carryFwdObdToday = {
    demandsCount: carryFwdObdTodayRows.length,
    plannedBags:
      Math.round(carryFwdObdTodayRows.reduce((s, r) => s + r.plannedBags, 0) * 100) / 100,
    sapBilledBags:
      Math.round(
        carryFwdObdTodayRows.reduce(
          (s, r) => s + (r.vl06oMatched ? r.sapBilledBags : r.plannedBags),
          0
        ) * 100
      ) / 100,
  };
  const totalObdToday = {
    demandsCount: todayObdToday.demandsCount + carryFwdObdToday.demandsCount,
    sapBilledBags:
      Math.round((todayObdToday.sapBilledBags + carryFwdObdToday.sapBilledBags) * 100) / 100,
  };
  const partialCutBags =
    Math.round(
      [...todayObdRows, ...carryFwdObdTodayRows].reduce(
        (s, r) => s + (r.vl06oMatched && r.unbilledGapBags > 0 ? r.unbilledGapBags : 0),
        0
      ) * 100
    ) / 100;
  const nextDayOpenPlanned =
    Math.round(carryFwdNextDayRows.reduce((s, r) => s + r.plannedBags, 0) * 100) / 100;
  const carryFwdNextDay = {
    demandsCount: carryFwdNextDayRows.length,
    plannedBags: nextDayOpenPlanned,
    unbilledGapBags: Math.round((nextDayOpenPlanned + partialCutBags) * 100) / 100,
    partialCutBags,
    demandIds: carryFwdNextDayRows.map((r) => r.demandId),
  };

  summaryDemandRows.sort((a, b) => {
    if (a.isToday !== b.isToday) return a.isToday ? -1 : 1;
    const dCmp = b.demandDateIso.localeCompare(a.demandDateIso);
    if (dCmp !== 0) return dCmp;
    return a.demandId.localeCompare(b.demandId);
  });

  const unmatchedSapEntries = sapLines
    .map((line, origIdx) => ({ line, origIdx }))
    .filter(({ origIdx }) => !matchedRowIndices.has(origIdx));
  const unmatchedSapRows = unmatchedSapEntries.map((e) => e.line);
  const earlierUnmatchedRows = unmatchedSapRows.filter((u) => {
    const dt = normalizeDateIso(u.docDateIso);
    return Boolean(dt && dt < recoDateIso);
  });
  const earlierDateUnmatchedBags =
    Math.round(earlierUnmatchedRows.reduce((s, u) => s + (Number(u.billedQty) || 0), 0) * 100) /
    100;
  const earlierObdCount = new Set(
    earlierUnmatchedRows.map((u) => normalizeSapDocKey(u.obdNo)).filter(Boolean)
  ).size;

  // Append Extra / Unplanned SAP rows into lineAuditRows with smart root-cause hints
  const archiveByVeh = new Map<string, typeof orderedDemands>();
  const archiveBySoOrDr = new Map<string, typeof orderedDemands>();
  for (const d of orderedDemands) {
    if (d.normVeh) {
      const arr = archiveByVeh.get(d.normVeh) || [];
      arr.push(d);
      archiveByVeh.set(d.normVeh, arr);
    }
    for (const r of d.records) {
      const rSo = normalizeSapDocKey(r.salesOrder);
      const rDr = normalizeSapDrKey(r.drCode);
      if (rSo && !isPlaceholderSoKey(rSo)) {
        const arr = archiveBySoOrDr.get(`SO:${rSo}`) || [];
        if (!arr.includes(d)) arr.push(d);
        archiveBySoOrDr.set(`SO:${rSo}`, arr);
      }
      if (rDr) {
        const arr = archiveBySoOrDr.get(`DR:${rDr}`) || [];
        if (!arr.includes(d)) arr.push(d);
        archiveBySoOrDr.set(`DR:${rDr}`, arr);
      }
    }
  }

  unmatchedSapEntries.forEach(({ line: u, origIdx }, idx) => {
    const uQty = Math.round((Number(u.billedQty) || 0) * 100) / 100;
    const uDateIso = normalizeDateIso(u.docDateIso);
    const uVehNorm = normalizeSapVehKey(u.vehicleNo);
    const uSoNorm = normalizeSapDocKey(u.salesOrder);
    const uDrNorm = normalizeSapDrKey(u.drCode);
    const attrOwner = attributedExtraByRowIdx.get(origIdx);
    const vehDemands = uVehNorm ? archiveByVeh.get(uVehNorm) || [] : [];
    const soOrDrDemands =
      (uSoNorm ? archiveBySoOrDr.get(`SO:${uSoNorm}`) : undefined) ||
      (uDrNorm ? archiveBySoOrDr.get(`DR:${uDrNorm}`) : undefined) ||
      [];

    let reason = '';
    if (uQty <= 0) {
      reason = `Zero Qty / Cancelled SAP delivery row (#${u.rowNum}).`;
    } else if (attrOwner) {
      reason = `Extra Unplanned SAP Billing (+${uQty} Bags): Demand ${attrOwner.demandId} (${attrOwner.vehicleNo}) ke same OBD/Gaadi par ye SKU/line (${u.drCode || u.salesOrder} / ${u.materialCode}) bina Demand ke bill hui hai — isliye Demand total me +${uQty} Diff dikh raha hai.`;
    } else if (uDateIso && uDateIso < recoDateIso) {
      reason = `Purani date (${formatDisplayDate(uDateIso)}) ka SAP OBD hai jiski Demand Archive mein nahi hai.`;
    } else if (vehDemands.length > 0) {
      reason = `Gaadi ${u.vehicleNo} Archive (${vehDemands[0].demandId}) mein hai, par is DR/SO/SKU (${u.drCode || u.salesOrder} / ${u.materialCode}) ki line Demand mein nahi hai — extra party/SKU bina demand add hua ya DR code alag hai.`;
    } else if (soOrDrDemands.length > 0) {
      reason = `Same SO/DR Archive mein dusri gaadi (${soOrDrDemands[0].vehicleNo} · ${soOrDrDemands[0].demandId}) par planned hai — Gaadi number swap ya Double Trip check karein!`;
    } else {
      reason = `Direct / Unplanned SAP Delivery: Archive mein is Gaadi/SO/DR ki koi Demand nahi bani.`;
    }

    const uSapPlant = normalizePlantCode(u.plantCode) || normalizedPlantOverride;
    lineAuditRows.push({
      auditId: `SAP_EXTRA::${idx}::${u.rowNum}::${u.obdNo}`,
      source: 'UNPLANNED_SAP',
      auditStatus: 'EXTRA_UNPLANNED_SAP',
      demandId: attrOwner?.demandId || vehDemands[0]?.demandId || '',
      colorCode: attrOwner?.colorCode || vehDemands[0]?.colorCode || '',
      demandDateIso: uDateIso || recoDateIso,
      route: (u.route || '').trim(),
      vehicleNo: (u.vehicleNo || '').trim().toUpperCase(),
      sapVehicleNo: (u.vehicleNo || '').trim().toUpperCase(),
      vehicleMismatch: false,
      salesOrder: (u.salesOrder || '').trim().toUpperCase(),
      drCode: (u.drCode || '').trim().toUpperCase(),
      agNo: (u.agNo || '').trim().toUpperCase(),
      partyName: (u.partyName || '').trim(),
      materialCode: '',
      sapMaterialCode: (u.materialCode || '').trim().toUpperCase(),
      productDescription: (u.productDescription || '').trim(),
      plannedQty: 0,
      sapBilledQty: uQty,
      diffQty: uQty,
      obdNo: (u.obdNo || '').trim().toUpperCase(),
      obdDateIso: uDateIso || undefined,
      obdCount: u.obdNo ? 1 : 0,
      matchedRowDetails: `Excel Row #${u.rowNum}`,
      diagnosisReason: reason,
      isIssue: !(uDateIso && uDateIso < recoDateIso && uQty > 0),
      plantCode: uSapPlant || undefined,
      sapPlantCode: uSapPlant || undefined,
      plantMismatch: false,
    });
  });

  // Sort audit rows: real active issues first, then matched lines, then non-issue absent/old OBD rows at bottom
  const getAuditRowSortPriority = (row: SapBillingLineAuditRow): number => {
    switch (row.auditStatus) {
      case 'UNBILLED_LINE':
        return 1;
      case 'SHORT_BILLED':
        return 2;
      case 'OVER_BILLED':
        return 3;
      case 'EXTRA_UNPLANNED_SAP':
        return row.isIssue ? 4 : 9;
      case 'NO_SAP_MATCH':
        if (row.isIssue) return 5;
        return row.isSapAutoAbsent ? 10 : 11;
      case 'SKU_VARIANT_SWAP':
        return 6;
      case 'MATCHED_ATP_SPLIT':
        return 7;
      case 'MATCHED_EXACT':
        return 8;
    }
  };
  lineAuditRows.sort((a, b) => {
    const pCmp = getAuditRowSortPriority(a) - getAuditRowSortPriority(b);
    if (pCmp !== 0) return pCmp;
    const dCmp = (b.demandDateIso || '').localeCompare(a.demandDateIso || '');
    if (dCmp !== 0) return dCmp;
    return (a.demandId || a.vehicleNo).localeCompare(b.demandId || b.vehicleNo);
  });

  let matchedExactCount = 0;
  let atpSplitCount = 0;
  let variantSwapCount = 0;
  let shortBilledCount = 0;
  let overBilledCount = 0;
  let unbilledLineInBilledTruckCount = 0;
  let noSapMatchTruckCount = 0;
  let activeNoSapMatchTruckCount = 0;
  let nonIssueNoSapCount = 0;
  let extraUnplannedSapCount = 0;
  let vehicleMismatchCount = 0;
  let plantMismatchCount = 0;
  let totalPlannedAuditBags = 0;
  let totalMatchedSapBags = 0;
  let totalShortBags = 0;
  let totalOverBags = 0;
  let totalUnbilledBags = 0;
  let totalExtraSapBags = 0;

  for (const row of lineAuditRows) {
    if (row.vehicleMismatch) vehicleMismatchCount += 1;
    if (row.plantMismatch) plantMismatchCount += 1;
    if (row.source === 'DEMAND_LINE') {
      totalPlannedAuditBags += row.plannedQty;
      totalMatchedSapBags += row.sapBilledQty;
    }
    switch (row.auditStatus) {
      case 'MATCHED_EXACT':
        matchedExactCount += 1;
        break;
      case 'MATCHED_ATP_SPLIT':
        atpSplitCount += 1;
        break;
      case 'SKU_VARIANT_SWAP':
        variantSwapCount += 1;
        break;
      case 'SHORT_BILLED':
        shortBilledCount += 1;
        totalShortBags += Math.max(0, -row.diffQty);
        break;
      case 'OVER_BILLED':
        overBilledCount += 1;
        totalOverBags += Math.max(0, row.diffQty);
        break;
      case 'UNBILLED_LINE':
        unbilledLineInBilledTruckCount += 1;
        totalUnbilledBags += row.plannedQty;
        break;
      case 'NO_SAP_MATCH':
        noSapMatchTruckCount += 1;
        if (row.isIssue) {
          activeNoSapMatchTruckCount += 1;
          totalUnbilledBags += row.plannedQty;
        } else {
          nonIssueNoSapCount += 1;
        }
        break;
      case 'EXTRA_UNPLANNED_SAP':
        extraUnplannedSapCount += 1;
        totalExtraSapBags += row.sapBilledQty;
        break;
    }
  }

  const suspectedMistakes: string[] = [];
  if (plantMismatchCount > 0) {
    suspectedMistakes.push(
      `${plantMismatchCount} line(s) mein Demand/Pending Order ka Plant purana hai aur SAP VL06O mein alag Plant se billing hui hai (jaise 2800 → 2100) — "Sync Plant → VL06O" se Demand aur Pending Order dono update karein.`
    );
  }
  if (unbilledLineInBilledTruckCount > 0) {
    suspectedMistakes.push(
      `${unbilledLineInBilledTruckCount} party/SKU line(s) billed trucks ke andar 0 OBD par atki hain — ATP shortage, Credit Block ya VL01N pending check karein.`
    );
  }
  if (shortBilledCount > 0) {
    suspectedMistakes.push(
      `${shortBilledCount} line(s) Short Billed hain (Total −${Math.round(totalShortBags)} Bags cut) — "Sync → SAP Billed Qty" se remaining balance wapas khol sakte hain.`
    );
  }
  if (overBilledCount > 0) {
    suspectedMistakes.push(
      `${overBilledCount} line(s) mein SAP Billed Demand se zyada hai (+${Math.round(totalOverBags)} Bags) — check karein VL06O Qty Column dropdown (Order Qty vs Actual GI Qty) ya extra loading.`
    );
  }
  if (vehicleMismatchCount > 0) {
    suspectedMistakes.push(
      `${vehicleMismatchCount} line(s) mein Demand Gaadi No aur SAP Excel Gaadi No alag hain (SO/DR se match hua — gaadi swap check karein).`
    );
  }
  const todayExtraCount = lineAuditRows.filter(
    (r) => r.auditStatus === 'EXTRA_UNPLANNED_SAP' && (!r.demandDateIso || r.demandDateIso >= recoDateIso)
  ).length;
  if (todayExtraCount > 0) {
    suspectedMistakes.push(
      `${todayExtraCount} SAP VL06O line(s) bina Demand Archive ke direct bill hui hain (Unmatched tab se 1-click Demand banayein ya merge karein).`
    );
  }
  if (atpSplitCount > 0) {
    suspectedMistakes.push(
      `${atpSplitCount} line(s) mein ATP split ki wajah se 2+ OBDs bane the — app ne unhe automatically combine karke match kar diya hai.`
    );
  }

  const auditSummary: SapBillingAuditSummary = {
    totalAuditRows: lineAuditRows.length,
    matchedExactCount,
    atpSplitCount,
    variantSwapCount,
    shortBilledCount,
    overBilledCount,
    unbilledLineInBilledTruckCount,
    noSapMatchTruckCount,
    activeNoSapMatchTruckCount,
    nonIssueNoSapCount,
    extraUnplannedSapCount,
    vehicleMismatchCount,
    plantMismatchCount,
    totalPlannedBags: Math.round(totalPlannedAuditBags * 100) / 100,
    totalMatchedSapBags: Math.round(totalMatchedSapBags * 100) / 100,
    totalShortBags: Math.round(totalShortBags * 100) / 100,
    totalOverBags: Math.round(totalOverBags * 100) / 100,
    totalUnbilledBags: Math.round(totalUnbilledBags * 100) / 100,
    totalExtraSapBags: Math.round(totalExtraSapBags * 100) / 100,
    suspectedMistakes,
  };

  const dateSummary: SapBillingDateSummarySheet = {
    todayIso,
    recoDateIso,
    todayBucket,
    todayObdToday,
    carryFwdObdToday,
    totalObdToday,
    carryFwdNextDay,
    backdateTotals,
    grandTotals,
    earlierUnmatchedSummary: {
      linesCount: earlierUnmatchedRows.length,
      bagsCount: earlierDateUnmatchedBags,
      obdsCount: earlierObdCount,
    },
    dateBuckets,
    demandRows: summaryDemandRows,
  };

  const readyToPunchCount = demandMatches.filter(
    (d) => d.suggestedObdNos.length > 0 && (!d.existingObdNo || d.needsObdUpdate)
  ).length;

  return {
    fileName,
    totalSapRows: sapLines.length,
    demandMatches,
    readyToPunchCount,
    mismatches,
    unmatchedSapRows,
    earlierDateUnmatchedCount: earlierUnmatchedRows.length,
    earlierDateUnmatchedBags,
    detectedQtyHeader: meta?.detectedQtyHeader,
    detectedSoHeader: meta?.detectedSoHeader,
    detectedObdHeader: meta?.detectedObdHeader,
    detectedMatHeader: meta?.detectedMatHeader,
    vl06oPlantOverride: normalizedPlantOverride || undefined,
    dateSummary,
    lineAuditRows,
    auditSummary,
  };
}

/* =========================================================
   14. TRANSPORTER FREIGHT & KANTA SETTLEMENT LEDGER
   ========================================================= */

export function buildTransporterFreightLedger(params: {
  archive: ArchiveRecord[];
  demandMeta: Record<string, DemandLogisticsMeta>;
  vehicleDirectory: VehicleDirectoryEntry[];
  routeRateCards?: RouteFreightRateCard[];
  defaultBagWeightKg?: number;
}): FreightSettlementRow[] {
  const bagKg = params.defaultBagWeightKg && params.defaultBagWeightKg > 0 ? params.defaultBagWeightKg : 50;
  const canonVeh = (v: string) => v.trim().toUpperCase().replace(/[^A-Z0-9]/g, '');
  const dirByVeh = new Map<string, VehicleDirectoryEntry>();
  for (const v of params.vehicleDirectory) {
    const k = canonVeh(v.vehicleNo);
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
    if (rec.sapObdNo) b.sapObdNo = mergeObdStrings(b.sapObdNo, rec.sapObdNo);
    if (rec.route && b.route && rec.route !== b.route && b.route !== 'MULTI') {
      b.route = 'MULTI';
    } else if (rec.route && !b.route) {
      b.route = rec.route;
    }
  }

  const rows: FreightSettlementRow[] = [];
  byDemand.forEach((b) => {
    const meta = getDemandMetaEntry(params.demandMeta, b.demandId);
    const dir = dirByVeh.get(canonVeh(b.vehicleNo));
    const plannedMt = Math.round((b.totalKg / 1000) * 100) / 100;
    const kantaNetMt = Math.max(0, Number(meta?.kantaNetMt) || 0);
    const varianceKg = kantaNetMt > 0 ? Math.round((kantaNetMt - plannedMt) * 1000) : 0;

    const effectiveMt = kantaNetMt > 0 ? kantaNetMt : plannedMt;
    const resolvedFreightMode = meta?.freightMode || dir?.freightMode || 'FIXED';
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

    const tdsPct = Math.max(0, Math.min(20, Number(meta?.freightTdsPct) || 0));
    const tdsAmount =
      meta?.freightTdsAmount !== undefined && Number(meta.freightTdsAmount) >= 0 && tdsPct === 0
        ? Math.round(Number(meta.freightTdsAmount) || 0)
        : Math.round((netPayable * tdsPct) / 100);
    const payableAfterTds = Math.max(0, netPayable - tdsAmount);

    const rateEval = evaluateRouteFreightRate(
      b.route || 'ALL',
      baseFreight,
      b.totalBags,
      effectiveMt,
      params.routeRateCards || []
    );

    const podStatus: PodStatus = meta?.podStatus || 'PENDING';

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
      tdsPct,
      tdsAmount,
      payableAfterTds,
      paymentUtrNo: (meta?.paymentUtrNo || '').trim(),
      paymentDateIso: (meta?.paymentDateIso || '').trim(),
      podStatus,
      podShortageBags: Math.max(0, Number(meta?.podShortageBags) || 0),
      podReturnBags: Math.max(0, Number(meta?.podReturnBags) || 0),
      podNote: (meta?.podNote || '').trim(),
      routeBenchmarkFreight: rateEval.benchmarkFreight > 0 ? rateEval.benchmarkFreight : undefined,
      overRatePct: rateEval.overRatePct,
      isOverRate: rateEval.isOverRate,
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
    if (rec.sapObdNo) bucket.sapObdNo = mergeObdStrings(bucket.sapObdNo, rec.sapObdNo);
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

/* =========================================================
   18. DIRECT DEMAND CREATION FROM UNMATCHED SAP VL06O ROWS
   ========================================================= */

export function buildUnmatchedSapDemandGroups(params: {
  unmatchedRows: SapBillingExcelLine[];
  groupBy: 'VEHICLE_TRIP_WISE' | 'VEHICLE_ELSE_OBD' | 'OBD_ONLY';
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  partyRouteMaster?: PartyRouteMasterEntry[];
  defaultBagWeightKg?: number;
  historicalObdNos?: string[];
  skipOlderDatesThanIso?: string;
}): SapUnmatchedDemandGroup[] {
  const bagKg =
    params.defaultBagWeightKg && params.defaultBagWeightKg > 0 ? params.defaultBagWeightKg : 50;

  const bySoCleaned = new Map<string, CleanedOrderRow>();
  const byDrCleaned = new Map<string, CleanedOrderRow>();
  for (const r of params.cleanedData) {
    const so = normalizeSapDocKey(r.salesOrder);
    if (so && !bySoCleaned.has(so)) bySoCleaned.set(so, r);
    const drk = normalizeSapDrKey(r.drCode);
    if (drk && !byDrCleaned.has(drk)) byDrCleaned.set(drk, r);
  }
  const byDrMaster = new Map<string, PartyRouteMasterEntry>();
  const byPosMaster = new Map<string, PartyRouteMasterEntry>();
  const byAgMaster = new Map<string, PartyRouteMasterEntry>();
  const byPartyMaster = new Map<string, PartyRouteMasterEntry>();
  for (const pm of params.partyRouteMaster || []) {
    const drk = normalizeSapDrKey(pm.drCode);
    if (drk && !byDrMaster.has(drk)) byDrMaster.set(drk, pm);
    const pk = (pm.posCode || '').trim().toUpperCase().replace(/[\s-]+/g, '');
    if (pk && !byPosMaster.has(pk)) byPosMaster.set(pk, pm);
    const ak = (pm.agNo || '').replace(/\D/g, '').replace(/^0+/, '');
    if (ak && !byAgMaster.has(ak)) byAgMaster.set(ak, pm);
    const ptn = normalizeSapPartyKey(pm.partyName);
    if (ptn && !byPartyMaster.has(ptn)) byPartyMaster.set(ptn, pm);
  }
  const bySoArchive = new Map<string, ArchiveRecord>();
  const byDrArchive = new Map<string, ArchiveRecord>();
  const existingAllObdSet = new Set<string>();
  const existingObdOnlyKeys = new Set<string>();
  const archiveByObd = new Map<string, Array<{ av: string }>>();
  const archiveBySo = new Map<string, Array<{ av: string; am: string; hasObd: boolean; obdSet: Set<string>; adt: string }>>();
  const archiveByDr = new Map<string, Array<{ av: string; am: string; adt: string; hasObd: boolean; obdSet: Set<string> }>>();
  const archiveDemandCountByVehDate = new Map<string, Set<string>>();

  for (const hObd of params.historicalObdNos || []) {
    parseObdTokenSet(hObd).forEach((tok) => {
      existingAllObdSet.add(tok);
      existingObdOnlyKeys.add(tok);
    });
  }

  for (let i = params.archive.length - 1; i >= 0; i--) {
    const ar = params.archive[i];
    const so = normalizeSapDocKey(ar.salesOrder);
    if (so && !bySoArchive.has(so)) bySoArchive.set(so, ar);
    const drk = normalizeSapDrKey(ar.drCode);
    if (drk && !byDrArchive.has(drk)) byDrArchive.set(drk, ar);
    const av = normalizeSapVehKey(ar.vehicleNo);
    const am = normalizeSkuKey(ar.materialCode);
    const adt = normalizeDateIso(ar.obdDateIso || ar.dateTime);
    const rowObdSet = parseObdTokenSet(ar.sapObdNo);
    const rowHasObd = rowObdSet.size > 0;
    if (av && adt && ar.demandId) {
      const vdKey = `${av}||${adt}`;
      const didSet = archiveDemandCountByVehDate.get(vdKey) || new Set<string>();
      didSet.add(ar.demandId);
      archiveDemandCountByVehDate.set(vdKey, didSet);
    }
    if (av && so && !isPlaceholderSoKey(so)) {
      const list = archiveBySo.get(so) || [];
      list.push({ av, am, hasObd: rowHasObd, obdSet: rowObdSet, adt });
      archiveBySo.set(so, list);
    }
    if (av && drk && am) {
      const list = archiveByDr.get(drk) || [];
      list.push({ av, am, adt, hasObd: rowHasObd, obdSet: rowObdSet });
      archiveByDr.set(drk, list);
    }
    rowObdSet.forEach((tok) => {
      existingAllObdSet.add(tok);
      existingObdOnlyKeys.add(tok);
      if (av) {
        const list = archiveByObd.get(tok) || [];
        list.push({ av });
        archiveByObd.set(tok, list);
      }
    });
  }

  const skipCutoffIso = normalizeDateIso(params.skipOlderDatesThanIso);

  interface FilteredRowCandidate {
    ln: SapBillingExcelLine;
    qty: number;
    cleanVeh: string;
    cleanObd: string;
    normObd: string;
    lnDt: string;
    drKey: string;
    partyKey: string;
    resolvedRoute: string;
    resolvedParty: string;
    hasFg500014N: boolean;
    kg: number;
  }

  const filteredCandidates: FilteredRowCandidate[] = [];

  for (const ln of params.unmatchedRows) {
    const qty = Math.max(0, Number(ln.billedQty) || 0);
    if (qty <= 0) continue;

    const cleanVeh = normalizeSapVehKey(ln.vehicleNo);
    const cleanObd = (ln.obdNo || '').trim().toUpperCase();
    const normObd = normalizeSapDocKey(cleanObd);
    const soKeyCheck = normalizeSapDocKey(ln.salesOrder);
    const drKeyCheck = normalizeSapDrKey(ln.drCode);
    const matKeyCheck = normalizeSkuKey(ln.materialCode);
    const lnDt = normalizeDateIso(ln.docDateIso);

    // Optional date cutoff (e.g. Watch Folder never auto-creates demands for yesterday's Kal OBDs)
    if (skipCutoffIso && lnDt && lnDt < skipCutoffIso) {
      continue;
    }

    // Hard global OBD duplicate guard: if this exact OBD already exists ANYWHERE in Archive or Backups, skip!
    if (normObd && existingAllObdSet.has(normObd)) {
      continue;
    }
    if (
      normObd &&
      cleanVeh &&
      (archiveByObd.get(normObd) || []).some((entry) => vehMatchesForSapReco(entry.av, cleanVeh))
    ) {
      continue;
    }
    if (normObd && !cleanVeh && existingObdOnlyKeys.has(normObd)) continue;

    // Duplicate SO+Material check on the same vehicle (only block if archive record has no distinct OBD yet or date matches without a brand new distinct OBD)
    if (
      cleanVeh &&
      soKeyCheck &&
      !isPlaceholderSoKey(soKeyCheck) &&
      (archiveBySo.get(soKeyCheck) || []).some(
        (entry) =>
          vehMatchesForSapReco(entry.av, cleanVeh) &&
          (!matKeyCheck || !entry.am || materialsMatchForSapReco(entry.am, matKeyCheck)) &&
          (!normObd || !entry.hasObd || entry.obdSet.has(normObd)) &&
          (!lnDt || !entry.adt || entry.adt === lnDt)
      )
    ) {
      continue;
    }
    // Duplicate DR+Material+Date check ONLY when there isn't a brand-new distinct SAP OBD (otherwise Double Trip 2 has same DR + same Day + brand new OBD!)
    if (
      !normObd &&
      cleanVeh &&
      drKeyCheck &&
      matKeyCheck &&
      (archiveByDr.get(drKeyCheck) || []).some(
        (entry) =>
          vehMatchesForSapReco(entry.av, cleanVeh) &&
          materialsMatchForSapReco(entry.am, matKeyCheck) &&
          (!lnDt || !entry.adt || entry.adt === lnDt)
      )
    ) {
      continue;
    }

    const soHit = soKeyCheck ? bySoCleaned.get(soKeyCheck) : undefined;
    const soArch = soKeyCheck ? bySoArchive.get(soKeyCheck) : undefined;
    const drRaw = (ln.drCode || soHit?.drCode || soArch?.drCode || '').trim().toUpperCase();
    const drKey = normalizeSapDrKey(drRaw);
    const drMaster =
      (drKey ? byDrMaster.get(drKey) : undefined) ||
      (ln.posCode ? byPosMaster.get(ln.posCode.trim().toUpperCase().replace(/[\s-]+/g, '')) : undefined) ||
      (ln.agNo ? byAgMaster.get(ln.agNo.replace(/\D/g, '').replace(/^0+/, '')) : undefined) ||
      (ln.partyName ? byPartyMaster.get(normalizeSapPartyKey(ln.partyName)) : undefined);
    const drClean = drKey ? byDrCleaned.get(drKey) : undefined;
    const drArch = drKey ? byDrArchive.get(drKey) : undefined;
    const partyMeta =
      drRaw && (!soHit || !drMaster)
        ? lookupPartyMeta(drRaw, ln.agNo || '', params.cleanedData, params.archive)
        : null;

    const resolvedRoute = (
      ln.route ||
      soHit?.route ||
      drClean?.route ||
      drMaster?.route ||
      soArch?.route ||
      drArch?.route ||
      partyMeta?.route ||
      ''
    )
      .trim()
      .toUpperCase();
    const resolvedParty = (
      ln.partyName ||
      soHit?.partyName ||
      drClean?.partyName ||
      drMaster?.partyName ||
      soArch?.partyName ||
      drArch?.partyName ||
      partyMeta?.partyName ||
      (drRaw ? `DR ${drRaw}` : cleanObd ? `OBD ${cleanObd}` : 'Direct SAP Party')
    ).trim();

    const { kg } = parseUnitWeightKg(ln.productDescription || ln.materialCode, bagKg);
    filteredCandidates.push({
      ln,
      qty,
      cleanVeh,
      cleanObd,
      normObd,
      lnDt,
      drKey,
      partyKey: normalizeSapPartyKey(resolvedParty),
      resolvedRoute,
      resolvedParty,
      hasFg500014N:
        isCustomFeedFg500014Family(ln.materialCode) && ln.materialCode.toUpperCase() !== 'FG500014',
      kg: qty * kg,
    });
  }

  // Determine trip assignments for VEHICLE_TRIP_WISE (default double-trip safe grouping)
  const tripAssignmentByRow = new Map<FilteredRowCandidate, { gKey: string; tripIndex?: number; tripLabel?: string }>();
  if (params.groupBy === 'VEHICLE_TRIP_WISE') {
    const dominantDateByVeh = new Map<string, string>();
    for (const cand of filteredCandidates) {
      if (cand.cleanVeh && cand.lnDt && !dominantDateByVeh.has(cand.cleanVeh)) {
        dominantDateByVeh.set(cand.cleanVeh, cand.lnDt);
      }
    }
    const byVehDate = new Map<string, FilteredRowCandidate[]>();
    for (const cand of filteredCandidates) {
      const effectiveDt =
        cand.lnDt || (cand.cleanVeh ? dominantDateByVeh.get(cand.cleanVeh) || '' : '');
      const vdKey = cand.cleanVeh
        ? `VEH:${cand.cleanVeh}::${effectiveDt || 'NODATE'}`
        : cand.cleanObd
        ? `OBD:${cand.cleanObd}`
        : `ROW:${cand.ln.rowNum}`;
      const list = byVehDate.get(vdKey) || [];
      list.push(cand);
      byVehDate.set(vdKey, list);
    }

    byVehDate.forEach((items, vdKey) => {
      if (!vdKey.startsWith('VEH:')) {
        for (const it of items) tripAssignmentByRow.set(it, { gKey: vdKey });
        return;
      }
      // Cluster sequentially by OBD so items belonging to one delivery always move together
      interface ObdCluster {
        obdTok: string;
        items: FilteredRowCandidate[];
        drKeys: Set<string>;
        partyKeys: Set<string>;
        bags: number;
        kg: number;
      }
      const clusters: ObdCluster[] = [];
      const clusterByObd = new Map<string, ObdCluster>();
      for (const it of items) {
        const obdTok = it.normObd || `NOOBD_ROW_${it.ln.rowNum}`;
        let cl = clusterByObd.get(obdTok);
        if (!cl) {
          cl = {
            obdTok,
            items: [],
            drKeys: new Set<string>(),
            partyKeys: new Set<string>(),
            bags: 0,
            kg: 0,
          };
          clusterByObd.set(obdTok, cl);
          clusters.push(cl);
        }
        cl.items.push(it);
        if (it.drKey) cl.drKeys.add(it.drKey);
        if (it.partyKey) cl.partyKeys.add(it.partyKey);
        cl.bags += it.qty;
        cl.kg += it.kg;
      }

      const cleanVeh = items[0].cleanVeh;
      const lnDt = items[0].lnDt;
      const existingArchTrips = lnDt
        ? archiveDemandCountByVehDate.get(`${cleanVeh}||${lnDt}`)?.size || 0
        : 0;

      const tripBuckets: ObdCluster[][] = [];
      let curTrip: ObdCluster[] = [];
      let curDrs = new Set<string>();
      let curParties = new Set<string>();
      let curBags = 0;
      let curKg = 0;

      for (const cl of clusters) {
        // Only treat repeated DR/party across OBDs as a separate 2nd trip when load is genuinely large;
        // normal split OBDs on the same truck (e.g. regular SKU + FG500014N* or partial SOs) stay in 1 demand!
        const repeatsDr =
          curDrs.size > 0 &&
          curBags >= 180 &&
          curBags + cl.bags > 320 &&
          Array.from(cl.drKeys).some((d) => curDrs.has(d));
        const repeatsParty =
          !cl.drKeys.size &&
          curParties.size > 0 &&
          curBags >= 180 &&
          curBags + cl.bags > 320 &&
          Array.from(cl.partyKeys).some((p) => curParties.has(p));
        const exceedsTruckCap =
          curBags >= 150 && (curKg + cl.kg > 30000 || curBags + cl.bags > 620);

        if (curTrip.length > 0 && (repeatsDr || repeatsParty || exceedsTruckCap)) {
          tripBuckets.push(curTrip);
          curTrip = [];
          curDrs = new Set<string>();
          curParties = new Set<string>();
          curBags = 0;
          curKg = 0;
        }
        curTrip.push(cl);
        cl.drKeys.forEach((d) => curDrs.add(d));
        cl.partyKeys.forEach((p) => curParties.add(p));
        curBags += cl.bags;
        curKg += cl.kg;
      }
      if (curTrip.length > 0) tripBuckets.push(curTrip);

      const multiTripTotal = existingArchTrips + tripBuckets.length;
      tripBuckets.forEach((bucket, idx) => {
        const tripNum = existingArchTrips + idx + 1;
        const gKey = `${vdKey}::T${tripNum}`;
        const tripLabel = multiTripTotal > 1 ? `Trip ${tripNum}` : undefined;
        for (const cl of bucket) {
          for (const it of cl.items) {
            tripAssignmentByRow.set(it, {
              gKey,
              tripIndex: multiTripTotal > 1 ? tripNum : undefined,
              tripLabel,
            });
          }
        }
      });
    });
  }

  const groupMap = new Map<
    string,
    {
      groupKey: string;
      vehicleNo: string;
      routes: Set<string>;
      obds: Set<string>;
      dates: Set<string>;
      parties: Set<string>;
      rows: SapBillingExcelLine[];
      totalBags: number;
      totalKg: number;
      hasFg500014N: boolean;
      tripIndex?: number;
      tripLabel?: string;
    }
  >();

  for (const cand of filteredCandidates) {
    const tripMeta = tripAssignmentByRow.get(cand);
    const gKey =
      params.groupBy === 'VEHICLE_TRIP_WISE' && tripMeta
        ? tripMeta.gKey
        : params.groupBy === 'VEHICLE_ELSE_OBD'
        ? cand.cleanVeh
          ? `VEH:${cand.cleanVeh}::${cand.lnDt || 'NODATE'}`
          : cand.cleanObd
          ? `OBD:${cand.cleanObd}`
          : `ROW:${cand.ln.rowNum}`
        : cand.cleanObd
        ? `OBD:${cand.cleanObd}`
        : cand.cleanVeh
        ? `VEH:${cand.cleanVeh}::${cand.lnDt || 'NODATE'}`
        : `ROW:${cand.ln.rowNum}`;

    let grp = groupMap.get(gKey);
    if (!grp) {
      grp = {
        groupKey: gKey,
        vehicleNo:
          cand.cleanVeh || (cand.cleanObd ? `OBD-${cand.cleanObd.slice(-6)}` : `SAP-${cand.ln.rowNum}`),
        routes: new Set<string>(),
        obds: new Set<string>(),
        dates: new Set<string>(),
        parties: new Set<string>(),
        rows: [],
        totalBags: 0,
        totalKg: 0,
        hasFg500014N: false,
        tripIndex: tripMeta?.tripIndex,
        tripLabel: tripMeta?.tripLabel,
      };
      groupMap.set(gKey, grp);
    }

    if (cand.resolvedRoute) grp.routes.add(cand.resolvedRoute);
    if (cand.cleanObd) grp.obds.add(cand.cleanObd);
    if (cand.ln.docDateIso) grp.dates.add(cand.ln.docDateIso);
    if (cand.resolvedParty) grp.parties.add(cand.resolvedParty);
    if (cand.hasFg500014N) grp.hasFg500014N = true;

    grp.rows.push(cand.ln);
    grp.totalBags = Math.round((grp.totalBags + cand.qty) * 100) / 100;
    grp.totalKg += cand.kg;
  }

  return Array.from(groupMap.values()).map((g) => {
    const routeList = Array.from(g.routes);
    const partyList = Array.from(g.parties);
    const dateList = Array.from(g.dates).sort();
    const docDateIso = dateList[0] || localDateIso();
    const existingMatchDemand = findMatchingExistingDemandForSapGroup({
      archive: params.archive,
      vehicleNo: g.vehicleNo,
      docDateIso,
      rows: g.rows,
    });
    return {
      groupKey: g.groupKey,
      vehicleNo: g.vehicleNo,
      route: routeList.length === 1 ? routeList[0] : routeList.length > 1 ? routeList[0] : 'ALL',
      obdNos: Array.from(g.obds),
      docDateIso,
      tripIndex: g.tripIndex,
      tripLabel: g.tripLabel,
      rows: g.rows,
      totalBags: g.totalBags,
      totalMt: Math.round((g.totalKg / 1000) * 100) / 100,
      partyPreview:
        partyList.slice(0, 2).join(', ') +
        (partyList.length > 2 ? ` +${partyList.length - 2} more` : ''),
      hasFg500014N: g.hasFg500014N,
      existingMatchDemand: existingMatchDemand || undefined,
    };
  });
}

export function findMatchingExistingDemandForSapGroup(params: {
  archive: ArchiveRecord[];
  vehicleNo: string;
  docDateIso: string;
  rows: SapBillingExcelLine[];
}): SapUnmatchedDemandGroup['existingMatchDemand'] | null {
  const cleanVeh = normalizeSapVehKey(params.vehicleNo);
  const isPseudoVeh =
    !cleanVeh ||
    params.vehicleNo.trim().toUpperCase().startsWith('OBD-') ||
    params.vehicleNo.trim().toUpperCase().startsWith('SAP-');
  const grpDate = normalizeDateIso(params.docDateIso) || localDateIso();

  const rowSoSet = new Set<string>();
  const rowDrSet = new Set<string>();
  const rowPartySet = new Set<string>();
  const rowAgencyTokens = new Set<string>();
  for (const r of params.rows) {
    const so = normalizeSapDocKey(r.salesOrder);
    if (so && !isPlaceholderSoKey(so)) {
      rowSoSet.add(so);
      rowAgencyTokens.add(`SO:${so}`);
    }
    const dr = normalizeSapDrKey(r.drCode) || normalizeSapDrKey(r.agNo);
    if (dr) {
      rowDrSet.add(dr);
      if (!so || isPlaceholderSoKey(so)) rowAgencyTokens.add(`DR:${dr}`);
    }
    const pt = normalizeSapPartyKey(r.partyName);
    if (pt) {
      rowPartySet.add(pt);
      if ((!so || isPlaceholderSoKey(so)) && !dr) rowAgencyTokens.add(`PT:${pt}`);
    }
  }
  const totalGroupAgencies = Math.max(1, rowAgencyTokens.size);

  const byDemand = new Map<
    string,
    {
      demandId: string;
      vehicleNo: string;
      normVeh: string;
      colorCode: string;
      dateIso: string;
      existingBags: number;
      existingObdNo: string;
      soSet: Set<string>;
      drSet: Set<string>;
      partySet: Set<string>;
      unbilledCount: number;
    }
  >();

  for (const rec of params.archive) {
    const did = (rec.demandId || '').trim();
    if (!did) continue;
    const dIso = normalizeDateIso(rec.dateTime) || '';
    let entry = byDemand.get(did);
    if (!entry) {
      entry = {
        demandId: did,
        vehicleNo: (rec.vehicleNo || '').trim().toUpperCase(),
        normVeh: normalizeSapVehKey(rec.vehicleNo),
        colorCode: (rec.colorCode || '').trim().toUpperCase(),
        dateIso: dIso,
        existingBags: 0,
        existingObdNo: '',
        soSet: new Set<string>(),
        drSet: new Set<string>(),
        partySet: new Set<string>(),
        unbilledCount: 0,
      };
      byDemand.set(did, entry);
    }
    entry.existingBags += Number(rec.qty) || 0;
    if (rec.sapObdNo) entry.existingObdNo = mergeObdStrings(entry.existingObdNo, rec.sapObdNo);
    else entry.unbilledCount += 1;
    const so = normalizeSapDocKey(rec.salesOrder);
    if (so && !isPlaceholderSoKey(so)) entry.soSet.add(so);
    const dr = normalizeSapDrKey(rec.drCode);
    if (dr) entry.drSet.add(dr);
    const ag = normalizeSapDrKey(rec.agNo);
    if (ag) entry.drSet.add(ag);
    const pt = normalizeSapPartyKey(rec.partyName);
    if (pt) entry.partySet.add(pt);
  }

  let best: {
    score: number;
    info: NonNullable<SapUnmatchedDemandGroup['existingMatchDemand']>;
  } | null = null;

  for (const d of byDemand.values()) {
    // Allow same date or up to 14 days earlier pending/partial demand getting billed today
    if (d.dateIso && grpDate) {
      const diffDays = computeDateDiffDays(d.dateIso, grpDate);
      if (diffDays !== null && (diffDays < 0 || diffDays > 14)) continue;
    }
    const vehOk = !isPseudoVeh && Boolean(d.normVeh && vehMatchesForSapReco(d.normVeh, cleanVeh));

    let matchedAgencies = 0;
    const matchedReasons: string[] = [];
    const countedAgency = new Set<string>();

    for (const r of params.rows) {
      const so = normalizeSapDocKey(r.salesOrder);
      const dr = normalizeSapDrKey(r.drCode) || normalizeSapDrKey(r.agNo);
      const pt = normalizeSapPartyKey(r.partyName);
      const agKey =
        (so && !isPlaceholderSoKey(so) ? `SO:${so}` : '') ||
        (dr ? `DR:${dr}` : '') ||
        (pt ? `PT:${pt}` : `ROW:${r.rowNum}`);
      if (countedAgency.has(agKey)) continue;

      const soHit = Boolean(so && !isPlaceholderSoKey(so) && d.soSet.has(so));
      const drHit = Boolean(dr && d.drSet.has(dr));
      const ptHit = Boolean(
        pt &&
          Array.from(d.partySet).some(
            (dp) => dp === pt || (pt.length >= 4 && dp.includes(pt)) || (dp.length >= 4 && pt.includes(dp))
          )
      );

      if (soHit || drHit || ptHit) {
        countedAgency.add(agKey);
        matchedAgencies += 1;
        if (soHit && !matchedReasons.includes('Same SO')) matchedReasons.push('Same SO');
        else if (drHit && !matchedReasons.includes('Same DR/AG')) matchedReasons.push('Same DR/AG');
        else if (ptHit && !matchedReasons.includes('Same Party')) matchedReasons.push('Same Party');
      }
    }

    // Require either:
    // 1) Same Vehicle + at least 1 matching agency (strongest — staggered OBD on same truck!), OR
    // 2) Same SO even if VL06O omitted Vehicle No, OR
    // 3) Same Vehicle + Same Date with open/unbilled lines
    if (!vehOk && !(matchedAgencies > 0 && matchedReasons.includes('Same SO'))) {
      continue;
    }
    if (vehOk && matchedAgencies === 0 && !(d.dateIso === grpDate && d.unbilledCount > 0)) {
      continue;
    }

    const score =
      (vehOk ? 100 : 0) +
      matchedAgencies * 50 +
      (d.dateIso === grpDate ? 20 : 0) +
      (d.unbilledCount > 0 ? 15 : 0);

    const reasonText =
      matchedAgencies > 0
        ? `${matchedAgencies}/${totalGroupAgencies} agency pehle se demand mein (${matchedReasons.join(' + ')})`
        : 'Same Gaadi par open unbilled lines maujood hain';

    if (!best || score > best.score) {
      best = {
        score,
        info: {
          demandId: d.demandId,
          vehicleNo: d.vehicleNo,
          colorCode: d.colorCode,
          dateIso: d.dateIso || grpDate,
          existingBags: Math.round(d.existingBags * 100) / 100,
          matchedAgencyCount: matchedAgencies,
          totalGroupAgencies,
          existingObdNo: d.existingObdNo,
          matchReason: reasonText,
        },
      };
    }
  }

  return best ? best.info : null;
}

export function mergeSapRowsIntoExistingDemand(params: {
  archive: ArchiveRecord[];
  demandId: string;
  rows: SapBillingExcelLine[];
  cleanedData: CleanedOrderRow[];
  partyRouteMaster?: PartyRouteMasterEntry[];
}): {
  nextArchive: ArchiveRecord[];
  updatedExistingLines: number;
  addedNewLines: number;
  mergedObdNos: string[];
} {
  const targetIdUp = params.demandId.trim().toUpperCase();
  const targetRows = params.archive.filter(
    (r) => r.demandId.trim().toUpperCase() === targetIdUp
  );
  if (targetRows.length === 0 || params.rows.length === 0) {
    return {
      nextArchive: params.archive,
      updatedExistingLines: 0,
      addedNewLines: 0,
      mergedObdNos: [],
    };
  }

  const template = targetRows[0];
  const todayStampIso = localDateIso();
  const punchedAtNow = new Date().toISOString();
  const touchedRowIds = new Set<string>();
  const addedObdSet = new Set<string>();
  const obdUpdatesByRecId = new Map<string, { obd: string; obdDateIso: string; plantCode?: string }>();
  const unmatchedForAppend: SapBillingExcelLine[] = [];

  for (const sapRow of params.rows) {
    const qty = Math.max(0, Number(sapRow.billedQty) || 0);
    if (qty <= 0) continue;
    const sapObd = (sapRow.obdNo || '').trim().toUpperCase();
    const sapSo = normalizeSapDocKey(sapRow.salesOrder);
    const sapDr = normalizeSapDrKey(sapRow.drCode) || normalizeSapDrKey(sapRow.agNo);
    const sapParty = normalizeSapPartyKey(sapRow.partyName);
    const sapMat = normalizeSkuKey(sapRow.materialCode);
    const sapDate = normalizeDateIso(sapRow.docDateIso) || todayStampIso;

    // 1. Exact SO + Mat, then DR + Mat, then Party + Mat, then SO-only, then DR-only, then Party-only
    let hits = targetRows.filter((rec) => {
      const rSo = normalizeSapDocKey(rec.salesOrder);
      const rMat = normalizeSkuKey(rec.materialCode);
      return (
        Boolean(sapSo && !isPlaceholderSoKey(sapSo) && rSo === sapSo) &&
        (!sapMat || !rMat || materialsMatchForSapReco(rMat, sapMat))
      );
    });
    if (hits.length === 0 && sapDr) {
      hits = targetRows.filter((rec) => {
        const rDr = normalizeSapDrKey(rec.drCode) || normalizeSapDrKey(rec.agNo);
        const rMat = normalizeSkuKey(rec.materialCode);
        return (
          rDr === sapDr && (!sapMat || !rMat || materialsMatchForSapReco(rMat, sapMat))
        );
      });
    }
    if (hits.length === 0 && sapParty) {
      hits = targetRows.filter((rec) => {
        const rPt = normalizeSapPartyKey(rec.partyName);
        const rMat = normalizeSkuKey(rec.materialCode);
        const ptOk =
          Boolean(rPt) &&
          (rPt === sapParty ||
            (sapParty.length >= 4 && rPt.includes(sapParty)) ||
            (rPt.length >= 4 && sapParty.includes(rPt)));
        return ptOk && (!sapMat || !rMat || materialsMatchForSapReco(rMat, sapMat));
      });
    }
    // Same agency exists in demand (even if SKU/variant was swapped in SAP) -> mark OBD on that agency's unbilled line(s) instead of duplicating!
    if (hits.length === 0 && (sapSo || sapDr || sapParty)) {
      const agencyHits = targetRows.filter((rec) => {
        const rSo = normalizeSapDocKey(rec.salesOrder);
        const rDr = normalizeSapDrKey(rec.drCode) || normalizeSapDrKey(rec.agNo);
        const rPt = normalizeSapPartyKey(rec.partyName);
        return (
          (sapSo && !isPlaceholderSoKey(sapSo) && rSo === sapSo) ||
          (sapDr && rDr === sapDr) ||
          (sapParty &&
            rPt &&
            (rPt === sapParty ||
              (sapParty.length >= 4 && rPt.includes(sapParty)) ||
              (rPt.length >= 4 && sapParty.includes(rPt))))
        );
      });
      if (agencyHits.length > 0) {
        const unbilledAgencyHits = agencyHits.filter((rec) => !(rec.sapObdNo || '').trim());
        hits = unbilledAgencyHits.length > 0 ? unbilledAgencyHits : agencyHits;
      }
    }

    if (hits.length > 0) {
      if (sapObd) addedObdSet.add(sapObd);
      const sapPlant = normalizePlantCode(sapRow.plantCode);
      for (const h of hits) {
        touchedRowIds.add(h.id);
        const prev = obdUpdatesByRecId.get(h.id);
        obdUpdatesByRecId.set(h.id, {
          obd: mergeObdStrings(prev?.obd || h.sapObdNo, sapObd),
          obdDateIso: sapDate || prev?.obdDateIso || h.obdDateIso || todayStampIso,
          plantCode: sapPlant || prev?.plantCode || '',
        });
      }
    } else {
      unmatchedForAppend.push(sapRow);
    }
  }

  let updatedExistingLines = 0;
  const updatedArchive = params.archive.map((rec) => {
    const upd = obdUpdatesByRecId.get(rec.id);
    if (!upd) return rec;
    updatedExistingLines += 1;
    const isDeducted = /\(Deducted\)/i.test(rec.status || '');
    return {
      ...rec,
      status: isDeducted ? ('SAP Punched (Deducted)' as const) : ('SAP Punched' as const),
      sapObdNo: upd.obd || rec.sapObdNo,
      obdDateIso: upd.obdDateIso || rec.obdDateIso || todayStampIso,
      plantCode: upd.plantCode || rec.plantCode,
      obdPunchedAt:
        rec.obdPunchedAt ||
        (upd.obdDateIso && upd.obdDateIso < todayStampIso
          ? `${upd.obdDateIso}T23:59:59`
          : punchedAtNow),
    };
  });

  // Append only genuinely new agency/SKU rows into the SAME existing demandId
  const appendedRecords: ArchiveRecord[] = [];
  if (unmatchedForAppend.length > 0) {
    const bySoClean = new Map<string, CleanedOrderRow>();
    const byDrClean = new Map<string, CleanedOrderRow>();
    for (const r of params.cleanedData) {
      const so = normalizeSapDocKey(r.salesOrder);
      if (so && !bySoClean.has(so)) bySoClean.set(so, r);
      const dr = normalizeSapDrKey(r.drCode);
      if (dr && !byDrClean.has(dr)) byDrClean.set(dr, r);
    }
    const byDrMaster = new Map<string, PartyRouteMasterEntry>();
    for (const pm of params.partyRouteMaster || []) {
      const dr = normalizeSapDrKey(pm.drCode);
      if (dr && !byDrMaster.has(dr)) byDrMaster.set(dr, pm);
    }

    unmatchedForAppend.forEach((ln, idx) => {
      const sapObd = (ln.obdNo || '').trim().toUpperCase();
      if (sapObd) addedObdSet.add(sapObd);
      const soNorm = normalizeSapDocKey(ln.salesOrder);
      const soHit = soNorm ? bySoClean.get(soNorm) : undefined;
      const drRaw = (ln.drCode || soHit?.drCode || '').trim().toUpperCase() || 'SAP-DIRECT';
      const drNorm = normalizeSapDrKey(drRaw);
      const drClean = drNorm ? byDrClean.get(drNorm) : undefined;
      const drMaster = drNorm ? byDrMaster.get(drNorm) : undefined;
      const obdDt = normalizeDateIso(ln.docDateIso) || todayStampIso;
      const matCode = (ln.materialCode || 'SAP-ITEM').trim().toUpperCase();
      const lookedUpProd = lookupProductDescription(matCode, params.cleanedData, params.archive);
      const prodDesc =
        (ln.productDescription || '').trim() ||
        lookedUpProd.productDescription ||
        matCode;

      appendedRecords.push({
        id: `${template.demandId}_sapm_${idx + 1}_${Math.random().toString(36).slice(2, 7)}`,
        demandId: template.demandId,
        dateTime: template.dateTime,
        vehicleNo: template.vehicleNo,
        route: (
          ln.route ||
          soHit?.route ||
          drClean?.route ||
          drMaster?.route ||
          template.route ||
          'ALL'
        )
          .trim()
          .toUpperCase(),
        agNo: (
          ln.agNo ||
          soHit?.agency ||
          drClean?.agency ||
          drMaster?.agNo ||
          extractAgency(drRaw, '')
        )
          .trim()
          .toUpperCase(),
        drCode: drRaw,
        salesOrder: (ln.salesOrder || soHit?.salesOrder || `SAP-${sapObd || ln.rowNum}`)
          .trim()
          .toUpperCase(),
        partyName: (
          ln.partyName ||
          soHit?.partyName ||
          drClean?.partyName ||
          drMaster?.partyName ||
          drRaw
        ).trim(),
        materialCode: matCode,
        productDescription: prodDesc,
        lineItemNo: normalizeLineItemNo(ln.itemNo) || undefined,
        plantCode: normalizePlantCode(ln.plantCode || soHit?.plantCode) || template.plantCode,
        qty: Math.max(0, Number(ln.billedQty) || 0),
        status: 'SAP Punched',
        sapObdNo: sapObd,
        obdDateIso: obdDt,
        obdPunchedAt: obdDt < todayStampIso ? `${obdDt}T23:59:59` : punchedAtNow,
        colorCode: template.colorCode,
        channel: template.channel,
        posCode: ln.posCode || drMaster?.posCode || template.posCode,
        orderDate: template.orderDate || obdDt,
        distributionChannel: ln.distributionChannel || template.distributionChannel,
        isManual: false,
        shortageReason: 'VL06O Staggered OBD Merged into Demand',
      });
    });
  }

  return {
    nextArchive: appendedRecords.length > 0 ? [...updatedArchive, ...appendedRecords] : updatedArchive,
    updatedExistingLines,
    addedNewLines: appendedRecords.length,
    mergedObdNos: Array.from(addedObdSet),
  };
}

export function createDemandsFromSapBillingGroups(params: {
  groups: Array<{
    vehicleNo: string;
    route: string;
    demandDateIso: string;
    rows: SapBillingExcelLine[];
  }>;
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  partyRouteMaster?: PartyRouteMasterEntry[];
  colorCounter: number;
  historicalObdNos?: string[];
}): {
  createdDemands: Array<{
    matrix: DemandMatrixData;
    archiveRecords: ArchiveRecord[];
  }>;
  nextColorCounter: number;
} {
  const bySoCleaned = new Map<string, CleanedOrderRow>();
  const byDrCleaned = new Map<string, CleanedOrderRow>();
  for (const r of params.cleanedData) {
    const so = normalizeSapDocKey(r.salesOrder);
    if (so && !bySoCleaned.has(so)) bySoCleaned.set(so, r);
    const drk = normalizeSapDrKey(r.drCode);
    if (drk && !byDrCleaned.has(drk)) byDrCleaned.set(drk, r);
  }
  const byDrMaster = new Map<string, PartyRouteMasterEntry>();
  const byPosMaster = new Map<string, PartyRouteMasterEntry>();
  const byAgMaster = new Map<string, PartyRouteMasterEntry>();
  const byPartyMaster = new Map<string, PartyRouteMasterEntry>();
  for (const pm of params.partyRouteMaster || []) {
    const drk = normalizeSapDrKey(pm.drCode);
    if (drk && !byDrMaster.has(drk)) byDrMaster.set(drk, pm);
    const pk = (pm.posCode || '').trim().toUpperCase().replace(/[\s-]+/g, '');
    if (pk && !byPosMaster.has(pk)) byPosMaster.set(pk, pm);
    const ak = (pm.agNo || '').replace(/\D/g, '').replace(/^0+/, '');
    if (ak && !byAgMaster.has(ak)) byAgMaster.set(ak, pm);
    const ptn = normalizeSapPartyKey(pm.partyName);
    if (ptn && !byPartyMaster.has(ptn)) byPartyMaster.set(ptn, pm);
  }
  const bySoArchive = new Map<string, ArchiveRecord>();
  const byDrArchive = new Map<string, ArchiveRecord>();
  const historicalObdSet = new Set<string>();
  for (const hObd of params.historicalObdNos || []) {
    parseObdTokenSet(hObd).forEach((t) => historicalObdSet.add(t));
  }
  for (let i = params.archive.length - 1; i >= 0; i--) {
    const ar = params.archive[i];
    const so = normalizeSapDocKey(ar.salesOrder);
    if (so && !bySoArchive.has(so)) bySoArchive.set(so, ar);
    const drk = normalizeSapDrKey(ar.drCode);
    if (drk && !byDrArchive.has(drk)) byDrArchive.set(drk, ar);
  }

  let workingArchive = [...params.archive];
  let workingCounter = params.colorCounter;
  const usedColors = new Set(
    workingArchive.map((r) => (r.colorCode || '').trim().toUpperCase()).filter(Boolean)
  );
  const createdDemands: Array<{ matrix: DemandMatrixData; archiveRecords: ArchiveRecord[] }> = [];

  for (const grp of params.groups) {
    const rawFallbackVeh = `SAP-${validSafeObdTag(grp.rows)}`;
    const normInputVeh = normalizeSapVehKey(grp.vehicleNo);
    const vehNo =
      grp.vehicleNo.trim().toUpperCase().startsWith('OBD-') ||
      grp.vehicleNo.trim().toUpperCase().startsWith('SAP-')
        ? grp.vehicleNo.trim().toUpperCase().replace(/\s+/g, '')
        : normInputVeh || rawFallbackVeh;
    const normVehKey = normalizeSapVehKey(vehNo);

    const existingAllObds = new Set<string>(historicalObdSet);
    const existingVehObds = new Set<string>();
    const existingVehSoEntries: Array<{ so: string; mat: string; hasObd: boolean; obdSet: Set<string>; dt: string }> = [];
    const existingVehDrEntries: Array<{ dr: string; mat: string; dt: string }> = [];
    for (const ar of workingArchive) {
      const arObdSet = parseObdTokenSet(ar.sapObdNo);
      arObdSet.forEach((t) => existingAllObds.add(t));
      const av = normalizeSapVehKey(ar.vehicleNo);
      if (!av || !normVehKey) continue;
      const isPseudoVeh = vehNo.startsWith('OBD-') || vehNo.startsWith('SAP-');
      if (isPseudoVeh ? av !== normVehKey : !vehMatchesForSapReco(av, normVehKey)) continue;
      arObdSet.forEach((t) => existingVehObds.add(t));
      const aSo = normalizeSapDocKey(ar.salesOrder);
      const aDr = normalizeSapDrKey(ar.drCode);
      const aMat = normalizeSkuKey(ar.materialCode);
      const aDt = normalizeDateIso(ar.obdDateIso || ar.dateTime);
      if (aSo && !isPlaceholderSoKey(aSo)) {
        existingVehSoEntries.push({
          so: aSo,
          mat: aMat,
          hasObd: arObdSet.size > 0,
          obdSet: arObdSet,
          dt: aDt,
        });
      }
      if (aDr && aMat) existingVehDrEntries.push({ dr: aDr, mat: aMat, dt: aDt });
    }

    const effectiveDt = resolveEffectiveDemandDateTime(grp.demandDateIso);
    const validLines = grp.rows.filter((r) => {
      if ((Number(r.billedQty) || 0) <= 0) return false;
      const rObd = normalizeSapDocKey(r.obdNo);
      if (rObd && (existingAllObds.has(rObd) || existingVehObds.has(rObd))) return false;
      const rSo = normalizeSapDocKey(r.salesOrder);
      const rMat = normalizeSkuKey(r.materialCode);
      const rDt = normalizeDateIso(r.docDateIso) || effectiveDt.dateIso;
      if (
        rSo &&
        !isPlaceholderSoKey(rSo) &&
        existingVehSoEntries.some(
          (e) =>
            e.so === rSo &&
            (!rMat || !e.mat || materialsMatchForSapReco(e.mat, rMat)) &&
            (!rObd || !e.hasObd || e.obdSet.has(rObd)) &&
            (!e.dt || e.dt === rDt)
        )
      ) {
        return false;
      }
      const rDr = normalizeSapDrKey(r.drCode);
      if (
        !rObd &&
        rDr &&
        rMat &&
        existingVehDrEntries.some(
          (e) =>
            e.dr === rDr &&
            materialsMatchForSapReco(e.mat, rMat) &&
            (!e.dt || e.dt === rDt)
        )
      ) {
        return false;
      }
      return true;
    });
    if (validLines.length === 0) continue;

    const demandId = buildUniqueDemandId(workingArchive, vehNo, effectiveDt.dateObj);
    const { code: colorCode, nextCounter } = nextUnusedColorCode(usedColors, workingCounter);
    usedColors.add(colorCode);
    workingCounter = nextCounter;

    const prodMap = new Map<string, ProductColumn>();
    const rowGroupMap = new Map<
      string,
      {
        orderKey: string;
        drCode: string;
        agNo: string;
        salesOrder: string;
        partyName: string;
        route: string;
        channel: DispatchChannel;
        posCode: string;
        distributionChannel: string;
        plantCode: string;
        orderDate: string;
        obdDateIso: string;
        salesman?: string;
        salesManager?: string;
        obdSet: Set<string>;
        quantities: Record<string, number>;
        lineItemNos: Record<string, string>;
        plantCodes: Record<string, string>;
      }
    >();

    for (const ln of validLines) {
      const soNorm = normalizeSapDocKey(ln.salesOrder);
      const soHit = soNorm ? bySoCleaned.get(soNorm) : undefined;
      const soArch = soNorm ? bySoArchive.get(soNorm) : undefined;
      const drRaw =
        (ln.drCode || soHit?.drCode || soArch?.drCode || '').trim().toUpperCase() || 'SAP-DIRECT';
      const drNorm = normalizeSapDrKey(drRaw);
      const drHit =
        (drNorm ? byDrMaster.get(drNorm) : undefined) ||
        (ln.posCode ? byPosMaster.get(ln.posCode.trim().toUpperCase().replace(/[\s-]+/g, '')) : undefined) ||
        (ln.agNo ? byAgMaster.get(ln.agNo.replace(/\D/g, '').replace(/^0+/, '')) : undefined) ||
        (ln.partyName ? byPartyMaster.get(normalizeSapPartyKey(ln.partyName)) : undefined);
      const drCleanHit = drNorm ? byDrCleaned.get(drNorm) : undefined;
      const drArchHit = drNorm ? byDrArchive.get(drNorm) : undefined;
      const fallbackMeta = lookupPartyMeta(
        drRaw === 'SAP-DIRECT' ? '' : drRaw,
        ln.agNo || '',
        params.cleanedData,
        workingArchive
      );

      const resolvedNameHint =
        ln.partyName ||
        soHit?.partyName ||
        drCleanHit?.partyName ||
        drMasterNameFallback(drHit?.partyName) ||
        soArch?.partyName ||
        drArchHit?.partyName ||
        fallbackMeta?.partyName ||
        '';
      const agVal =
        extractAgency(
          ln.agNo ||
            soHit?.agency ||
            drCleanHit?.agency ||
            drHit?.agNo ||
            soArch?.agNo ||
            drArchHit?.agNo ||
            fallbackMeta?.agNo ||
            '',
          resolvedNameHint
        ) ||
        ln.agNo ||
        drHit?.agNo ||
        soArch?.agNo ||
        drArchHit?.agNo ||
        fallbackMeta?.agNo ||
        '';
      const soVal = (ln.salesOrder || '').trim().toUpperCase() || `SAP-${ln.obdNo || ln.rowNum}`;
      const partyVal = (
        resolvedNameHint || (drRaw !== 'SAP-DIRECT' ? `Party ${drRaw}` : `Direct SAP ${soVal}`)
      ).trim();
      const routeVal = (
        ln.route ||
        soHit?.route ||
        drCleanHit?.route ||
        drHit?.route ||
        soArch?.route ||
        drArchHit?.route ||
        fallbackMeta?.route ||
        (grp.route && grp.route !== 'ALL' ? grp.route : '')
      )
        .trim()
        .toUpperCase();
      const rawPosCandidate = (
        ln.posCode ||
        soHit?.posCode ||
        drCleanHit?.posCode ||
        drHit?.posCode ||
        soArch?.posCode ||
        drArchHit?.posCode ||
        fallbackMeta?.posCode ||
        (/^POS[\s\-_]*[A-Z0-9]+/i.test(drRaw) ? drRaw : '')
      )
        .trim()
        .toUpperCase();
      const distNormHint = (ln.distributionChannel || '').trim().toUpperCase();
      const channel: DispatchChannel =
        soHit?.channel ||
        drCleanHit?.channel ||
        drHit?.defaultChannel ||
        soArch?.channel ||
        drArchHit?.channel ||
        fallbackMeta?.channel ||
        (rawPosCandidate || distNormHint.includes('POS')
          ? 'POS'
          : routeVal === 'OPENMARKET' || distNormHint === '03' || distNormHint === '3'
          ? 'OPEN_MARKET'
          : 'STANDARD');
      const posCode =
        channel === 'POS' || Boolean(ln.posCode?.trim()) ? rawPosCandidate : '';
      const distChan = (
        ln.distributionChannel ||
        soHit?.distributionChannel ||
        drCleanHit?.distributionChannel ||
        soArch?.distributionChannel ||
        drArchHit?.distributionChannel ||
        (channel === 'POS' ? 'POS' : 'Trade')
      ).trim();

      const rawMat = (ln.materialCode || '').trim().toUpperCase() || 'FG500014';
      const matLookup = lookupProductDescription(rawMat, params.cleanedData, workingArchive);
      const canonicalMat =
        isCustomFeedFg500014Family(rawMat) && rawMat !== 'FG500014'
          ? rawMat
          : matLookup.canonicalCode || rawMat;
      const prodDesc =
        (ln.productDescription || '').trim() ||
        matLookup.productDescription ||
        (isCustomFeedFg500014Family(canonicalMat)
          ? `CUSTOM FEED (${canonicalMat})`
          : canonicalMat);
      const prodKey = `${canonicalMat.toUpperCase()}||${prodDesc.toUpperCase()}`;

      if (!prodMap.has(prodKey)) {
        prodMap.set(prodKey, {
          key: prodKey,
          materialCode: canonicalMat,
          productDescription: prodDesc,
        });
      }

      const resolvedPlant = normalizePlantCode(
        ln.plantCode ||
          soHit?.plantCode ||
          drCleanHit?.plantCode ||
          soArch?.plantCode ||
          drArchHit?.plantCode
      );
      const lineDocIso = normalizeDateIso(ln.docDateIso);

      const rowOrderKey = `${drRaw}||${soVal}||${channel}||${posCode}||SAP_DIRECT`;
      let rg = rowGroupMap.get(rowOrderKey);
      if (!rg) {
        rg = {
          orderKey: rowOrderKey,
          drCode: drRaw,
          agNo: agVal,
          salesOrder: soVal,
          partyName: partyVal,
          route: routeVal,
          channel,
          posCode,
          distributionChannel: distChan,
          plantCode: resolvedPlant,
          orderDate: lineDocIso || soHit?.orderDate || soArch?.orderDate || effectiveDt.dateIso,
          obdDateIso: lineDocIso || effectiveDt.dateIso,
          salesman:
            ln.salesman ||
            soHit?.salesman ||
            drCleanHit?.salesman ||
            drHit?.salesman ||
            soArch?.salesman ||
            drArchHit?.salesman,
          salesManager:
            ln.salesManager ||
            soHit?.salesManager ||
            drCleanHit?.salesManager ||
            drHit?.salesManager ||
            soArch?.salesManager ||
            drArchHit?.salesManager,
          obdSet: new Set<string>(),
          quantities: {},
          lineItemNos: {},
          plantCodes: {},
        };
        rowGroupMap.set(rowOrderKey, rg);
      }
      if (ln.obdNo?.trim()) rg.obdSet.add(ln.obdNo.trim().toUpperCase());
      if (lineDocIso && (!rg.obdDateIso || lineDocIso > rg.obdDateIso)) {
        rg.obdDateIso = lineDocIso;
      }
      const q = Math.max(0, Number(ln.billedQty) || 0);
      rg.quantities[prodKey] = (rg.quantities[prodKey] || 0) + q;
      const itemNorm = normalizeLineItemNo(ln.itemNo || soHit?.lineItemNo || soArch?.lineItemNo);
      if (itemNorm && !rg.lineItemNos[prodKey]) {
        rg.lineItemNos[prodKey] = itemNorm;
      }
      if (resolvedPlant && !rg.plantCodes[prodKey]) {
        rg.plantCodes[prodKey] = resolvedPlant;
      }
    }

    const products = Array.from(prodMap.values());
    const routeFreq = grp.route && grp.route !== 'ALL' ? grp.route.trim().toUpperCase() : '';
    const firstRowGroup = Array.from(rowGroupMap.values())[0];
    const resolvedDemandRoute = routeFreq || firstRowGroup?.route || 'ALL';

    const matrixRows = Array.from(rowGroupMap.values()).map((rg, idx) => ({
      orderKey: rg.orderKey,
      seqIdx: idx + 1,
      demandId,
      vehicleNo: vehNo,
      route: rg.route,
      agNo: rg.agNo,
      drCode: rg.drCode,
      salesOrder: rg.salesOrder,
      partyName: rg.partyName,
      colorCode,
      quantities: rg.quantities,
      lineItemNos: Object.keys(rg.lineItemNos).length > 0 ? rg.lineItemNos : undefined,
      plantCode: summarizeRowPlants(rg.plantCodes, rg.quantities, rg.plantCode) || undefined,
      plantCodes: Object.keys(rg.plantCodes).length > 0 ? rg.plantCodes : undefined,
      multiSoCount: 1,
      multiSoList: rg.salesOrder ? [rg.salesOrder] : [],
      channel: rg.channel,
      posCode: rg.posCode || undefined,
      orderDate: rg.orderDate,
      distributionChannel: rg.distributionChannel,
      salesman: rg.salesman,
      salesManager: rg.salesManager,
      isManual: false,
    }));

    const rawMatrix: DemandMatrixData = {
      demandId,
      colorCode,
      vehicleNo: vehNo,
      route: resolvedDemandRoute,
      dateTime: effectiveDt.isoString,
      isMultiDemand: false,
      planChannel: matrixRows.every((r) => r.channel === 'POS') ? 'POS' : 'STANDARD',
      posCode: matrixRows.every((r) => r.channel === 'POS') ? matrixRows[0]?.posCode : undefined,
      products,
      rows: matrixRows,
    };
    const matrix = enrichMatrixOrderMetadata(rawMatrix, params.cleanedData, workingArchive);

    const archiveRecords: ArchiveRecord[] = [];
    const obdByOrderKey = new Map<string, string>();
    const obdDateByOrderKey = new Map<string, string>();
    rowGroupMap.forEach((rg, ok) => {
      obdByOrderKey.set(ok, Array.from(rg.obdSet).join(', '));
      obdDateByOrderKey.set(ok, rg.obdDateIso || effectiveDt.dateIso);
    });
    const allObdsFallback = Array.from(
      new Set(validLines.map((l) => (l.obdNo || '').trim().toUpperCase()).filter(Boolean))
    ).join(', ');

    let lineSeq = 0;
    for (const row of matrix.rows) {
      const rowObd = obdByOrderKey.get(row.orderKey) || allObdsFallback;
      const rowObdDate = obdDateByOrderKey.get(row.orderKey) || effectiveDt.dateIso;
      for (const prod of products) {
        const q = Number(row.quantities[prod.key]) || 0;
        if (q <= 0) continue;
        lineSeq += 1;
        archiveRecords.push({
          id: `${demandId}_sap_${lineSeq}_${Math.random().toString(36).slice(2, 7)}`,
          demandId,
          dateTime: effectiveDt.isoString,
          vehicleNo: vehNo,
          route: row.route,
          agNo: row.agNo,
          drCode: row.drCode,
          salesOrder: row.salesOrder,
          partyName: row.partyName,
          materialCode: prod.materialCode,
          productDescription: prod.productDescription,
          lineItemNo: row.lineItemNos?.[prod.key],
          plantCode: row.plantCodes?.[prod.key] || row.plantCode || undefined,
          qty: q,
          status: 'SAP Punched',
          sapObdNo: rowObd,
          obdDateIso: rowObdDate,
          obdPunchedAt:
            rowObdDate && rowObdDate < localDateIso()
              ? `${rowObdDate}T23:59:59`
              : new Date().toISOString(),
          colorCode,
          channel: row.channel,
          posCode: row.posCode,
          orderDate: row.orderDate || effectiveDt.dateIso,
          distributionChannel: row.distributionChannel,
          salesman: row.salesman,
          salesManager: row.salesManager,
          isManual: false,
          shortageReason: 'Direct SAP VL06O Entry',
        });
      }
    }

    if (archiveRecords.length > 0) {
      workingArchive = [...workingArchive, ...archiveRecords];
      createdDemands.push({ matrix, archiveRecords });
    }
  }

  return {
    createdDemands,
    nextColorCounter: workingCounter,
  };
}

function validSafeObdTag(rows: SapBillingExcelLine[]): string {
  const first = rows.find((r) => (Number(r.billedQty) || 0) > 0) || rows[0];
  if (!first) return 'DIRECT';
  const obd = (first.obdNo || '').trim().toUpperCase().replace(/[^A-Z0-9]/g, '');
  return obd ? obd.slice(-6) : String(first.rowNum || 'DIRECT');
}

function drMasterNameFallback(val?: string): string {
  return (val || '').trim();
}

/* =========================================================
   ROUTE RATE CARD, VEHICLE COMPLIANCE, MILL PRIORITY & DAILY AUDIT
   ========================================================= */

export function evaluateRouteFreightRate(
  route: string,
  actualBaseFreight: number,
  totalBags: number,
  effectiveMt: number,
  routeRateCards: RouteFreightRateCard[]
): {
  matchedCard?: RouteFreightRateCard;
  benchmarkFreight: number;
  overRatePct: number;
  isOverRate: boolean;
} {
  const cleanRoute = (route || '').trim().toUpperCase();
  if (!cleanRoute || cleanRoute === 'ALL' || cleanRoute === 'MULTI' || !routeRateCards.length) {
    return { benchmarkFreight: 0, overRatePct: 0, isOverRate: false };
  }
  const matchedCard = routeRateCards.find(
    (c) => (c.route || '').trim().toUpperCase() === cleanRoute && (Number(c.rate) || 0) > 0
  );
  if (!matchedCard) {
    return { benchmarkFreight: 0, overRatePct: 0, isOverRate: false };
  }
  const rateVal = Number(matchedCard.rate) || 0;
  let benchmarkFreight = 0;
  if (matchedCard.rateUnit === 'PER_MT') {
    benchmarkFreight = Math.round(rateVal * Math.max(0, effectiveMt));
  } else if (matchedCard.rateUnit === 'PER_BAG') {
    const eqBags = effectiveMt > 0 ? effectiveMt * 20 : Math.max(0, totalBags);
    benchmarkFreight = Math.round(rateVal * eqBags);
  } else {
    benchmarkFreight = Math.round(rateVal);
  }
  if (benchmarkFreight <= 0 || actualBaseFreight <= 0) {
    return { matchedCard, benchmarkFreight, overRatePct: 0, isOverRate: false };
  }
  const overRatePct = Math.round(((actualBaseFreight - benchmarkFreight) / benchmarkFreight) * 100);
  const tolerancePct = Math.max(0, Number(matchedCard.maxOverRatePct) || 5);
  return {
    matchedCard,
    benchmarkFreight,
    overRatePct,
    isOverRate: overRatePct > tolerancePct,
  };
}

export interface VehicleComplianceResult {
  isBlacklisted: boolean;
  holdReason: string;
  expiredDocs: Array<{ label: string; expiryIso: string }>;
  expiringSoonDocs: Array<{ label: string; expiryIso: string; daysLeft: number }>;
  hasAlert: boolean;
}

export function getVehicleComplianceAlerts(
  entry: VehicleDirectoryEntry | undefined | null,
  referenceDateIso = localDateIso()
): VehicleComplianceResult {
  if (!entry) {
    return {
      isBlacklisted: false,
      holdReason: '',
      expiredDocs: [],
      expiringSoonDocs: [],
      hasAlert: false,
    };
  }
  const docs: Array<{ label: string; expiryIso?: string }> = [
    { label: 'RC', expiryIso: entry.rcExpiryIso },
    { label: 'Insurance', expiryIso: entry.insuranceExpiryIso },
    { label: 'Fitness', expiryIso: entry.fitnessExpiryIso },
    { label: 'Permit', expiryIso: entry.permitExpiryIso },
    { label: 'Driver DL', expiryIso: entry.driverLicenseExpiryIso },
  ];
  const expiredDocs: Array<{ label: string; expiryIso: string }> = [];
  const expiringSoonDocs: Array<{ label: string; expiryIso: string; daysLeft: number }> = [];
  const refMs = Date.parse(`${referenceDateIso}T00:00:00`);
  for (const d of docs) {
    const iso = (d.expiryIso || '').trim();
    if (!iso) continue;
    const expMs = Date.parse(`${iso}T00:00:00`);
    if (!Number.isFinite(expMs) || !Number.isFinite(refMs)) continue;
    const diffDays = Math.ceil((expMs - refMs) / 86400000);
    if (diffDays < 0) {
      expiredDocs.push({ label: d.label, expiryIso: iso });
    } else if (diffDays <= 15) {
      expiringSoonDocs.push({ label: d.label, expiryIso: iso, daysLeft: diffDays });
    }
  }
  const isBlacklisted = Boolean(entry.isBlacklisted);
  const holdReason = (entry.holdReason || '').trim();
  return {
    isBlacklisted,
    holdReason,
    expiredDocs,
    expiringSoonDocs,
    hasAlert: isBlacklisted || expiredDocs.length > 0 || expiringSoonDocs.length > 0,
  };
}

export function computeOrderAgingDays(
  orderDate?: string,
  referenceDateIso = localDateIso()
): number | null {
  const norm = normalizeDateIso(orderDate || '');
  if (!norm) return null;
  const diff = computeDateDiffDays(norm, referenceDateIso);
  return diff !== null ? Math.max(0, diff) : null;
}

export function buildMillProductionPriorityList(params: {
  cleanedData: CleanedOrderRow[];
  fgStock: FgStockItem[];
  archive: ArchiveRecord[];
  opsConfig: WorkspaceOpsConfig;
  fgDeductionMode: FgDeductionMode;
}): MillProductionPriorityRow[] {
  const effectiveFg = buildEffectiveFgStock(
    params.fgStock,
    params.opsConfig.productionReceipts || []
  );
  const committedBySku = buildCommittedFgBySku(params.archive, params.fgDeductionMode, undefined, {
    fgStock: effectiveFg,
    fgBaselineAt: params.opsConfig.fgBaselineAt,
  });
  const fgMap = new Map<string, { qty: number; desc: string }>();
  for (const f of effectiveFg) {
    const k = normalizeSkuKey(f.materialCode);
    if (!k) continue;
    const prev = fgMap.get(k);
    if (!prev) fgMap.set(k, { qty: Number(f.stockQty) || 0, desc: f.productDescription || f.materialCode });
    else prev.qty += Number(f.stockQty) || 0;
  }

  const pipelineBySku = new Map<string, { qty: number; eta: string }>();
  for (const p of params.opsConfig.millPipeline || []) {
    if (p.status === 'CANCELLED' || p.status === 'READY') continue;
    const rem = Math.max(0, (Number(p.expectedQty) || 0) - (Number(p.receivedQty) || 0));
    if (rem <= 0) continue;
    const k = normalizeSkuKey(p.materialCode);
    if (!k) continue;
    const prev = pipelineBySku.get(k);
    if (!prev) {
      pipelineBySku.set(k, { qty: rem, eta: p.etaTime || '' });
    } else {
      prev.qty += rem;
      if (p.etaTime && (!prev.eta || p.etaTime < prev.eta)) prev.eta = p.etaTime;
    }
  }

  const pendingPlannedByOrder = buildPlannedQtyMap(params.archive);
  const pendingBySku = new Map<
    string,
    { code: string; desc: string; qty: number; parties: Set<string> }
  >();
  for (const row of params.cleanedData) {
    const k = normalizeSkuKey(row.productCode);
    if (!k) continue;
    const key = buildOrderPlanKey(row.drCode, row.salesOrder, row.productCode);
    const alreadyPlanned = pendingPlannedByOrder.get(key) || 0;
    const openAvail = Math.max(0, (Number(row.openQuantity) || 0) - alreadyPlanned);
    if (openAvail <= 0) continue;
    let bucket = pendingBySku.get(k);
    if (!bucket) {
      bucket = {
        code: row.productCode.trim().toUpperCase(),
        desc: row.productDescription || row.productCode,
        qty: 0,
        parties: new Set<string>(),
      };
      pendingBySku.set(k, bucket);
    }
    bucket.qty += openAvail;
    bucket.parties.add((row.drCode || row.partyName || '').trim().toUpperCase());
  }

  const blockedVehBySku = new Map<string, Set<string>>();
  for (const r of params.archive) {
    if ((r.sapObdNo || '').trim()) continue;
    const k = normalizeSkuKey(r.materialCode);
    if (!k) continue;
    if (!blockedVehBySku.has(k)) blockedVehBySku.set(k, new Set<string>());
    blockedVehBySku.get(k)!.add((r.vehicleNo || r.demandId).trim().toUpperCase());
  }

  const allKeys = new Set<string>([
    ...fgMap.keys(),
    ...pendingBySku.keys(),
    ...committedBySku.keys(),
  ]);

  const out: MillProductionPriorityRow[] = [];
  allKeys.forEach((k) => {
    const fg = fgMap.get(k);
    const pend = pendingBySku.get(k);
    const committed = Math.round(committedBySku.get(k) || 0);
    const livePhysicalStock = Math.round(fg?.qty || 0);
    const readyAvailable = livePhysicalStock - committed;
    const pendingOrderBags = Math.round(pend?.qty || 0);
    const shortBags = Math.max(0, pendingOrderBags - readyAvailable);
    if (shortBags <= 0 && readyAvailable >= 0) return;

    const pipe = pipelineBySku.get(k);
    const pipelineExpected = Math.round(pipe?.qty || 0);
    const totalShort = shortBags > 0 ? shortBags : Math.abs(readyAvailable);
    const netToProduceBags = Math.max(0, totalShort - pipelineExpected);
    const blockedPartiesCount = pend?.parties.size || 0;
    const blockedVehiclesCount = blockedVehBySku.get(k)?.size || 0;
    const priorityScore =
      netToProduceBags + blockedVehiclesCount * 120 + blockedPartiesCount * 40 + (readyAvailable < 0 ? 300 : 0);

    out.push({
      materialCode: pend?.code || k,
      productDescription: pend?.desc || fg?.desc || k,
      livePhysicalStock,
      committedBags: committed,
      readyAvailable,
      pendingOrderBags,
      shortBags: totalShort,
      blockedPartiesCount,
      blockedVehiclesCount,
      pipelineExpected,
      pipelineNextEta: pipe?.eta || '',
      netToProduceBags,
      priorityScore,
    });
  });

  return out.sort((a, b) => b.priorityScore - a.priorityScore);
}

export function buildDailyDispatchAudit(params: {
  archive: ArchiveRecord[];
  cleanedData: CleanedOrderRow[];
  fgStock: FgStockItem[];
  demandMeta: Record<string, DemandLogisticsMeta>;
  opsConfig: WorkspaceOpsConfig;
  fgDeductionMode: FgDeductionMode;
  defaultBagWeightKg?: number;
  targetDateIso?: string;
}): DailyAuditIssue[] {
  const issues: DailyAuditIssue[] = [];
  const dateIso = params.targetDateIso || localDateIso();
  const freightRows = buildTransporterFreightLedger({
    archive: params.archive,
    demandMeta: params.demandMeta,
    vehicleDirectory: params.opsConfig.vehicleDirectory || [],
    routeRateCards: params.opsConfig.routeRateCards || [],
    defaultBagWeightKg: params.defaultBagWeightKg,
  });

  const dirByVeh = new Map<string, VehicleDirectoryEntry>();
  for (const v of params.opsConfig.vehicleDirectory || []) {
    const k = v.vehicleNo.trim().toUpperCase().replace(/[^A-Z0-9]/g, '');
    if (k && !dirByVeh.has(k)) dirByVeh.set(k, v);
  }

  const todayRows = freightRows.filter((r) => {
    const d = normalizeDateIso(r.dateTime);
    return !d || d === dateIso;
  });

  // 1. Missing Freight & Over-Rate Freight & Pending POD on OUT vehicles
  const unpunchedToday = todayRows.filter((r) => !(r.sapObdNo || '').trim());
  if (unpunchedToday.length > 0) {
    issues.push({
      id: 'audit_unpunched_obd',
      severity: 'warning',
      category: 'OBD',
      title: `${unpunchedToday.length} Demands me SAP OBD abhi pending hai`,
      detail: unpunchedToday.slice(0, 4).map((r) => `${r.vehicleNo} (${r.demandId})`).join(', '),
      targetTab: 'sap_punch',
    });
  }

  const zeroFreightRows = todayRows.filter((r) => r.baseFreight <= 0);
  if (zeroFreightRows.length > 0) {
    issues.push({
      id: 'audit_zero_freight',
      severity: 'error',
      category: 'FREIGHT',
      title: `${zeroFreightRows.length} Gaadiyon ka Freight ₹0 hai`,
      detail: zeroFreightRows.slice(0, 4).map((r) => `${r.vehicleNo} (${r.demandId})`).join(', '),
      targetTab: 'freight_ledger',
    });
  }

  for (const r of freightRows) {
    if (r.isOverRate && r.routeBenchmarkFreight) {
      issues.push({
        id: `audit_overrate_${r.demandId}`,
        severity: 'warning',
        category: 'FREIGHT',
        title: `Over-Rate Freight: ${r.vehicleNo} (+${r.overRatePct}%)`,
        detail: `Entered ₹${r.baseFreight.toLocaleString()} vs Route ${r.route} card ₹${r.routeBenchmarkFreight.toLocaleString()}`,
        targetTab: 'freight_ledger',
        demandId: r.demandId,
      });
    }
    if (r.dockStage === 'OUT' && r.podStatus === 'PENDING') {
      issues.push({
        id: `audit_pod_${r.demandId}`,
        severity: 'warning',
        category: 'POD',
        title: `Gate-OUT Gaadi ka POD Pending: ${r.vehicleNo}`,
        detail: `${r.demandId} (${r.route}) gate out ho chuki hai — POD mark karein.`,
        targetTab: 'freight_ledger',
        demandId: r.demandId,
      });
    }
    if (r.kantaNetMt > 0 && Math.abs(r.varianceKg) > 250) {
      const meta = getDemandMetaEntry(params.demandMeta, r.demandId);
      if (!(meta?.kantaOverrideReason || '').trim()) {
        issues.push({
          id: `audit_kanta_${r.demandId}`,
          severity: 'warning',
          category: 'KANTA',
          title: `High Kanta Variance (${r.varianceKg > 0 ? '+' : ''}${r.varianceKg} kg): ${r.vehicleNo}`,
          detail: `Plan ${r.plannedMt.toFixed(2)} MT vs Kanta ${r.kantaNetMt.toFixed(2)} MT (Reason missing).`,
          targetTab: 'loading_floor',
          demandId: r.demandId,
        });
      }
    }
    const dir = dirByVeh.get(r.vehicleNo.replace(/[^A-Z0-9]/g, ''));
    const comp = getVehicleComplianceAlerts(dir, dateIso);
    if (comp.isBlacklisted || comp.expiredDocs.length > 0) {
      issues.push({
        id: `audit_veh_${r.demandId}`,
        severity: 'error',
        category: 'VEHICLE',
        title: comp.isBlacklisted
          ? `Blacklisted / Hold Gaadi Assigned: ${r.vehicleNo}`
          : `Expired Paper (${comp.expiredDocs.map((d) => d.label).join(', ')}): ${r.vehicleNo}`,
        detail: comp.holdReason || `Demand ${r.demandId} check karein.`,
        targetTab: 'master_sheet',
        demandId: r.demandId,
      });
    }
  }

  // Negative Live FG Stock check
  const effectiveFg = buildEffectiveFgStock(
    params.fgStock,
    params.opsConfig.productionReceipts || []
  );
  const committedBySku = buildCommittedFgBySku(params.archive, params.fgDeductionMode, undefined, {
    fgStock: effectiveFg,
    fgBaselineAt: params.opsConfig.fgBaselineAt,
  });
  const physMap = buildFgStockMaps(effectiveFg).byNormalizedCode;
  const negSkus: string[] = [];
  committedBySku.forEach((comm, k) => {
    const phys = physMap.get(k) || 0;
    if (phys - comm < 0) {
      negSkus.push(`${k} (${Math.round(phys - comm)}b)`);
    }
  });
  if (negSkus.length > 0) {
    issues.push({
      id: 'audit_neg_fg',
      severity: 'error',
      category: 'FG_STOCK',
      title: `${negSkus.length} SKUs me Live FG Stock Negative hai`,
      detail: negSkus.slice(0, 5).join(', '),
      targetTab: 'fg_pipeline',
    });
  }

  // Overdue 3+ days Pending Orders
  const overdueParties = new Set<string>();
  const plannedMap = buildPlannedQtyMap(params.archive);
  for (const r of params.cleanedData) {
    const avail = Math.max(
      0,
      (Number(r.openQuantity) || 0) -
        (plannedMap.get(buildOrderPlanKey(r.drCode, r.salesOrder, r.productCode)) || 0)
    );
    if (avail <= 0) continue;
    const age = computeOrderAgingDays(r.orderDate, dateIso);
    if (age !== null && age >= 3) {
      overdueParties.add(`${r.partyName} (${age}d)`);
    }
  }
  if (overdueParties.size > 0) {
    issues.push({
      id: 'audit_aging_3plus',
      severity: 'info',
      category: 'AGING',
      title: `${overdueParties.size} Parties 3+ din se Pending hain`,
      detail: Array.from(overdueParties).slice(0, 5).join(', '),
      targetTab: 'cleaned_data',
    });
  }

  return issues.slice(0, 40);
}

export function buildPartyDispatchWhatsAppText(params: {
  companyName?: string;
  partyName: string;
  drCode?: string;
  vehicleNo: string;
  driverName?: string;
  driverMobile?: string;
  route?: string;
  totalBags: number;
  totalMt: number;
  dateTime?: string;
  sapObdNo?: string;
  items?: Array<{ productDescription: string; qty: number }>;
}): string {
  const lines = [
    `*${params.companyName || 'Dispatch Update'}*`,
    `Namaste *${params.partyName}*${params.drCode ? ` (${params.drCode})` : ''},`,
    `Aapka order load/dispatch ho gaya hai:`,
    `• Gaadi No: *${params.vehicleNo}*${params.route ? ` (Route: ${params.route})` : ''}`,
    `• Total Quantity: *${params.totalBags} Bags* (~${params.totalMt.toFixed(2)} MT)`,
  ];
  if (params.sapObdNo) lines.push(`• SAP OBD / Bill: ${params.sapObdNo}`);
  if (params.driverName || params.driverMobile) {
    lines.push(
      `• Driver: ${params.driverName || 'Driver'}${
        params.driverMobile ? ` (${params.driverMobile})` : ''
      }`
    );
  }
  if (params.dateTime) {
    lines.push(`• Dispatch Time: ${formatDisplayDateTime(params.dateTime)}`);
  }
  if (params.items && params.items.length > 0) {
    lines.push('--- Items ---');
    for (const it of params.items.slice(0, 12)) {
      lines.push(`- ${it.productDescription}: ${it.qty} bags`);
    }
    if (params.items.length > 12) lines.push(`... +${params.items.length - 12} more items`);
  }
  lines.push('Dhanyavaad!');
  return lines.join('\n');
}

export function mergeMultipleDemandsInArchive(params: {
  archive: ArchiveRecord[];
  demandMeta: Record<string, DemandLogisticsMeta>;
  targetDemandIds: string[];
  preferredMasterDemandId?: string;
}): {
  nextArchive: ArchiveRecord[];
  nextDemandMeta: Record<string, DemandLogisticsMeta>;
  masterDemandId: string;
  masterVehicleNo: string;
  masterColorCode: string;
  mergedDemandIds: string[];
  movedLinesCount: number;
  totalBags: number;
  distinctVehicles: string[];
} | null {
  const uniqueIds: string[] = [];
  const seenUp = new Set<string>();
  for (const raw of params.targetDemandIds) {
    const clean = (raw || '').trim();
    const up = clean.toUpperCase();
    if (!up || seenUp.has(up)) continue;
    seenUp.add(up);
    uniqueIds.push(clean);
  }
  if (uniqueIds.length < 2) return null;

  const isPseudoOrHold = (veh?: string) => {
    const v = (veh || '').trim().toUpperCase();
    return (
      !v ||
      v.startsWith('HOLD') ||
      v.startsWith('OBD-') ||
      v.startsWith('SAP-') ||
      v === 'UNASSIGNED'
    );
  };

  const buckets = new Map<
    string,
    {
      demandId: string;
      firstIdx: number;
      records: ArchiveRecord[];
      vehicleNo: string;
      colorCode: string;
      dateTime: string;
    }
  >();

  params.archive.forEach((rec, idx) => {
    const up = (rec.demandId || '').trim().toUpperCase();
    if (!seenUp.has(up)) return;
    let b = buckets.get(up);
    if (!b) {
      b = {
        demandId: rec.demandId.trim(),
        firstIdx: idx,
        records: [],
        vehicleNo: (rec.vehicleNo || '').trim().toUpperCase(),
        colorCode: (rec.colorCode || '').trim().toUpperCase(),
        dateTime: rec.dateTime || '',
      };
      buckets.set(up, b);
    }
    b.records.push(rec);
    if (isPseudoOrHold(b.vehicleNo) && !isPseudoOrHold(rec.vehicleNo)) {
      b.vehicleNo = (rec.vehicleNo || '').trim().toUpperCase();
    }
    if (!b.colorCode && rec.colorCode) {
      b.colorCode = rec.colorCode.trim().toUpperCase();
    }
  });

  const activeBuckets = Array.from(buckets.values());
  if (activeBuckets.length < 2) return null;

  const prefUp = (params.preferredMasterDemandId || '').trim().toUpperCase();
  const masterBucket =
    (prefUp ? buckets.get(prefUp) : undefined) ||
    activeBuckets.find((b) => !isPseudoOrHold(b.vehicleNo)) ||
    activeBuckets[0];

  const masterDemandId = masterBucket.demandId;
  const masterUp = masterDemandId.toUpperCase();
  const realVehBucket = activeBuckets.find((b) => !isPseudoOrHold(b.vehicleNo));
  const masterVehicleNo =
    (!isPseudoOrHold(masterBucket.vehicleNo)
      ? masterBucket.vehicleNo
      : realVehBucket?.vehicleNo) || masterBucket.vehicleNo;
  const masterColorCode =
    masterBucket.colorCode ||
    activeBuckets.find((b) => b.colorCode)?.colorCode ||
    '';
  const masterDateTime =
    masterBucket.dateTime ||
    activeBuckets.find((b) => b.dateTime)?.dateTime ||
    new Date().toISOString();

  const distinctVehicles = Array.from(
    new Set(activeBuckets.map((b) => b.vehicleNo).filter(Boolean))
  );

  // Preserve archive placement at the earliest record among merged demands
  const insertAtFirstIdx = Math.min(...activeBuckets.map((b) => b.firstIdx));
  const orderedBuckets = [
    masterBucket,
    ...activeBuckets.filter((b) => b.demandId.toUpperCase() !== masterUp),
  ];
  const mergedRecords: ArchiveRecord[] = orderedBuckets.flatMap((b) =>
    b.records.map((rec) => ({
      ...rec,
      demandId: masterDemandId,
      vehicleNo: masterVehicleNo || rec.vehicleNo,
      colorCode: masterColorCode || rec.colorCode,
      dateTime: masterDateTime || rec.dateTime,
    }))
  );

  const nextArchive: ArchiveRecord[] = [];
  let inserted = false;
  params.archive.forEach((rec, idx) => {
    if (idx === insertAtFirstIdx && !inserted) {
      nextArchive.push(...mergedRecords);
      inserted = true;
    }
    const up = (rec.demandId || '').trim().toUpperCase();
    if (!buckets.has(up)) {
      nextArchive.push(rec);
    }
  });
  if (!inserted) {
    nextArchive.push(...mergedRecords);
  }

  const nextDemandMeta: Record<string, DemandLogisticsMeta> = {};
  for (const [k, v] of Object.entries(params.demandMeta || {})) {
    const normK = normalizeDemandMetaKey(k);
    if (!buckets.has(normK)) {
      nextDemandMeta[k] = v;
    }
  }

  const masterMetaKey = normalizeDemandMetaKey(masterDemandId) || masterDemandId;
  let mergedMeta: DemandLogisticsMeta | null = null;
  for (const b of orderedBuckets) {
    const m = getDemandMetaEntry(params.demandMeta || {}, b.demandId);
    if (!m) continue;
    if (mergedMeta === null) {
      mergedMeta = { ...m };
    } else {
      const prevMeta: DemandLogisticsMeta = mergedMeta;
      mergedMeta = {
        ...m,
        ...prevMeta,
        driverName: prevMeta.driverName || m.driverName || '',
        driverMobile: prevMeta.driverMobile || m.driverMobile || '',
        transporterName: prevMeta.transporterName || m.transporterName || '',
        lrChallanNo: prevMeta.lrChallanNo || m.lrChallanNo || '',
        truckCapacityMt: prevMeta.truckCapacityMt || m.truckCapacityMt || 0,
        freightAmount: prevMeta.freightAmount ?? m.freightAmount,
        freightMode: prevMeta.freightMode || m.freightMode,
        freightRate: prevMeta.freightRate ?? m.freightRate,
        remarks:
          prevMeta.remarks && m.remarks && prevMeta.remarks !== m.remarks
            ? `${prevMeta.remarks} | ${m.remarks}`
            : prevMeta.remarks || m.remarks,
        customValues:
          prevMeta.customValues || m.customValues
            ? { ...(m.customValues || {}), ...(prevMeta.customValues || {}) }
            : undefined,
        postponedFromDate: prevMeta.postponedFromDate || m.postponedFromDate,
        carryForwardReason: prevMeta.carryForwardReason || m.carryForwardReason,
      };
    }
  }
  if (mergedMeta) {
    nextDemandMeta[masterMetaKey] = mergedMeta;
  }

  const movedLinesCount = activeBuckets
    .filter((b) => b.demandId.toUpperCase() !== masterUp)
    .reduce((sum, b) => sum + b.records.length, 0);
  const totalBags = mergedRecords.reduce((sum, r) => sum + (Number(r.qty) || 0), 0);

  return {
    nextArchive,
    nextDemandMeta,
    masterDemandId,
    masterVehicleNo,
    masterColorCode,
    mergedDemandIds: activeBuckets.map((b) => b.demandId),
    movedLinesCount,
    totalBags,
    distinctVehicles,
  };
}

export interface PastFreightTripRef {
  demandId: string;
  vehicleNo: string;
  route: string;
  dateIso: string;
  mode: 'FIXED' | 'PER_MT' | 'PER_BAG';
  rate: number;
  amount: number;
  bags: number;
  mt: number;
  effectivePerBag: number;
  effectivePerMt: number;
}

export interface PastFreightComparisonResult {
  effectiveRoute: string;
  lastVehicleTrip: PastFreightTripRef | null;
  lastRouteTrip: PastFreightTripRef | null;
  routeTripCount: number;
  routeAvgPerBag: number;
  routeAvgPerMt: number;
  routeAvgAmount: number;
  rateCard?: RouteFreightRateCard;
  recommendedApply: {
    mode: 'FIXED' | 'PER_MT' | 'PER_BAG';
    rate: number;
    label: string;
    sourceLabel: string;
  } | null;
  comparisonSummary: string;
  deltaLabel: string;
  deltaTone: 'neutral' | 'good' | 'warn';
}

export function computePastFreightComparison(params: {
  routeFilter: string;
  vehicleNo: string;
  archive: ArchiveRecord[];
  demandMeta?: Record<string, DemandLogisticsMeta>;
  routeRateCards?: RouteFreightRateCard[];
  enteredMode: '' | 'FIXED' | 'PER_MT' | 'PER_BAG';
  enteredRate: number;
  totalBags: number;
  totalMt: number;
  defaultBagWeightKg?: number;
  fallbackRoutes?: string[];
}): PastFreightComparisonResult | null {
  const {
    routeFilter,
    vehicleNo,
    archive,
    demandMeta = {},
    routeRateCards = [],
    enteredMode,
    enteredRate,
    totalBags,
    totalMt,
    defaultBagWeightKg = 50,
    fallbackRoutes = [],
  } = params;

  const cleanRoute = (routeFilter || '').trim().toUpperCase();
  const inferredRoute =
    cleanRoute && cleanRoute !== 'ALL' && cleanRoute !== 'MULTI'
      ? cleanRoute
      : (fallbackRoutes.find((r) => {
          const up = (r || '').trim().toUpperCase();
          return Boolean(up && up !== 'ALL' && up !== 'MULTI');
        }) || '')
          .trim()
          .toUpperCase();

  const normVeh = (vehicleNo || '').trim().toUpperCase().replace(/\s+/g, '');

  // Group archive records by demandId (newest first)
  const grouped = new Map<
    string,
    {
      demandId: string;
      vehicleNo: string;
      route: string;
      dateTime: string;
      dateMs: number;
      bags: number;
      mt: number;
    }
  >();

  for (const rec of archive) {
    const did = (rec.demandId || '').trim();
    if (!did) continue;
    const qty = Number(rec.qty) || 0;
    if (qty <= 0) continue;
    const { kg } = parseUnitWeightKg(rec.productDescription || '', defaultBagWeightKg);
    const mt = (qty * kg) / 1000;
    const existing = grouped.get(did);
    const recRoute = (rec.route || '').trim().toUpperCase();
    if (existing) {
      existing.bags += qty;
      existing.mt += mt;
      if (
        (!existing.route || existing.route === 'ALL' || existing.route === 'MULTI') &&
        recRoute &&
        recRoute !== 'ALL' &&
        recRoute !== 'MULTI'
      ) {
        existing.route = recRoute;
      }
    } else {
      grouped.set(did, {
        demandId: did,
        vehicleNo: (rec.vehicleNo || '').trim().toUpperCase().replace(/\s+/g, ''),
        route: recRoute,
        dateTime: rec.dateTime || '',
        dateMs: parseFlexibleDateTimeMs(rec.dateTime || '') ?? 0,
        bags: qty,
        mt,
      });
    }
  }

  const tripsWithRate: PastFreightTripRef[] = [];
  grouped.forEach((g) => {
    const meta = getDemandMetaEntry(demandMeta, g.demandId);
    if (!meta) return;
    const rateVal = Math.max(0, Number(meta.freightRate) || 0);
    const amtVal = Math.max(0, Number(meta.freightAmount) || 0);
    if (rateVal <= 0 && amtVal <= 0) return;

    const eqMt = g.mt > 0 ? g.mt : g.bags * 0.05;
    const eqBags = g.bags > 0 ? g.bags : Math.round(eqMt * 20);
    let mode: 'FIXED' | 'PER_MT' | 'PER_BAG' =
      meta.freightMode === 'PER_BAG' ||
      meta.freightMode === 'PER_MT' ||
      meta.freightMode === 'FIXED'
        ? meta.freightMode
        : amtVal > 0
        ? 'FIXED'
        : 'PER_BAG';

    let rate = rateVal;
    let amount = amtVal;
    if (rate <= 0 && amount > 0) {
      mode = 'FIXED';
      rate = amount;
    }
    if (amount <= 0 && rate > 0) {
      amount =
        mode === 'PER_MT'
          ? Math.round(rate * eqMt)
          : mode === 'PER_BAG'
          ? Math.round(rate * eqBags)
          : Math.round(rate);
    }
    const effectivePerBag = eqBags > 0 ? amount / eqBags : 0;
    const effectivePerMt = eqMt > 0 ? amount / eqMt : 0;

    tripsWithRate.push({
      demandId: g.demandId,
      vehicleNo: g.vehicleNo,
      route: g.route,
      dateIso: normalizeDateIso(g.dateTime) || g.dateTime,
      mode,
      rate,
      amount,
      bags: g.bags,
      mt: eqMt,
      effectivePerBag,
      effectivePerMt,
    });
  });

  tripsWithRate.sort((a, b) => {
    const msA = parseFlexibleDateTimeMs(a.dateIso) ?? 0;
    const msB = parseFlexibleDateTimeMs(b.dateIso) ?? 0;
    if (msB !== msA) return msB - msA;
    return b.demandId.localeCompare(a.demandId);
  });

  const lastVehicleTrip = normVeh
    ? tripsWithRate.find((t) => t.vehicleNo === normVeh) || null
    : null;

  const routeTrips = inferredRoute
    ? tripsWithRate.filter((t) => routeMatches(t.route, inferredRoute))
    : [];
  const lastRouteTrip = routeTrips[0] || null;

  const recentRouteSlice = routeTrips.slice(0, 10);
  const routeTripCount = routeTrips.length;
  const routeAvgPerBag =
    recentRouteSlice.length > 0
      ? recentRouteSlice.reduce((s, t) => s + t.effectivePerBag, 0) / recentRouteSlice.length
      : 0;
  const routeAvgPerMt =
    recentRouteSlice.length > 0
      ? recentRouteSlice.reduce((s, t) => s + t.effectivePerMt, 0) / recentRouteSlice.length
      : 0;
  const routeAvgAmount =
    recentRouteSlice.length > 0
      ? Math.round(
          recentRouteSlice.reduce((s, t) => s + t.amount, 0) / recentRouteSlice.length
        )
      : 0;

  const rateCard = inferredRoute
    ? routeRateCards.find(
        (c) =>
          (c.route || '').trim().toUpperCase() === inferredRoute && (Number(c.rate) || 0) > 0
      )
    : undefined;

  if (!lastVehicleTrip && !lastRouteTrip && !rateCard) {
    return null;
  }

  let recommendedApply: PastFreightComparisonResult['recommendedApply'] = null;
  if (lastRouteTrip) {
    const uLbl =
      lastRouteTrip.mode === 'PER_BAG'
        ? 'Bag'
        : lastRouteTrip.mode === 'PER_MT'
        ? 'MT'
        : 'Fix';
    recommendedApply = {
      mode: lastRouteTrip.mode,
      rate: Math.round(lastRouteTrip.rate * 100) / 100,
      label: `Rs.${Math.round(lastRouteTrip.rate)}/${uLbl}`,
      sourceLabel: `Last ${inferredRoute}`,
    };
  } else if (rateCard) {
    const uLbl =
      rateCard.rateUnit === 'PER_BAG'
        ? 'Bag'
        : rateCard.rateUnit === 'PER_MT'
        ? 'MT'
        : 'Fix';
    recommendedApply = {
      mode: rateCard.rateUnit,
      rate: rateCard.rate,
      label: `Rs.${rateCard.rate}/${uLbl}`,
      sourceLabel: `${inferredRoute} Card`,
    };
  } else if (lastVehicleTrip) {
    const uLbl =
      lastVehicleTrip.mode === 'PER_BAG'
        ? 'Bag'
        : lastVehicleTrip.mode === 'PER_MT'
        ? 'MT'
        : 'Fix';
    recommendedApply = {
      mode: lastVehicleTrip.mode,
      rate: Math.round(lastVehicleTrip.rate * 100) / 100,
      label: `Rs.${Math.round(lastVehicleTrip.rate)}/${uLbl}`,
      sourceLabel: `Last ${lastVehicleTrip.vehicleNo}`,
    };
  }

  // Build readable comparison string
  const summaryParts: string[] = [];
  if (lastRouteTrip && routeAvgPerBag > 0) {
    const u =
      lastRouteTrip.mode === 'PER_BAG'
        ? '/Bag'
        : lastRouteTrip.mode === 'PER_MT'
        ? '/MT'
        : ' Fix';
    summaryParts.push(
      `Last ${inferredRoute} (${formatDisplayDate(lastRouteTrip.dateIso)} · ${lastRouteTrip.vehicleNo || 'Truck'}): ₹${Math.round(lastRouteTrip.rate)}${u}`
    );
    if (routeTripCount > 1) {
      summaryParts.push(
        `Avg (${Math.min(10, routeTripCount)} trips): ₹${routeAvgPerBag.toFixed(1).replace(/\.0$/, '')}/Bag · ₹${Math.round(routeAvgPerMt)}/MT`
      );
    }
  } else if (lastVehicleTrip) {
    const u =
      lastVehicleTrip.mode === 'PER_BAG'
        ? '/Bag'
        : lastVehicleTrip.mode === 'PER_MT'
        ? '/MT'
        : ' Fix';
    summaryParts.push(
      `Last ${lastVehicleTrip.vehicleNo} (${formatDisplayDate(lastVehicleTrip.dateIso)} · ${lastVehicleTrip.route || 'MIX'}): ₹${Math.round(lastVehicleTrip.rate)}${u}`
    );
  } else if (rateCard) {
    const u =
      rateCard.rateUnit === 'PER_BAG'
        ? '/Bag'
        : rateCard.rateUnit === 'PER_MT'
        ? '/MT'
        : ' Fix';
    summaryParts.push(`Route Card (${inferredRoute}): ₹${rateCard.rate}${u}`);
  }

  // Delta calculation against entered rate
  let deltaLabel = '';
  let deltaTone: 'neutral' | 'good' | 'warn' = 'neutral';
  if (enteredRate > 0 && enteredMode) {
    const curBags = Math.max(0, totalBags);
    const curMt = curBags > 0 && totalMt > 0 ? totalMt : curBags * 0.05;
    const curPerBag =
      enteredMode === 'PER_BAG'
        ? enteredRate
        : enteredMode === 'PER_MT'
        ? enteredRate / 20
        : curBags > 0
        ? enteredRate / curBags
        : 0;
    const curPerMt =
      enteredMode === 'PER_MT'
        ? enteredRate
        : enteredMode === 'PER_BAG'
        ? enteredRate * 20
        : curMt > 0
        ? enteredRate / curMt
        : 0;

    const refPerBag =
      routeAvgPerBag > 0
        ? routeAvgPerBag
        : lastRouteTrip?.effectivePerBag ||
          (rateCard
            ? rateCard.rateUnit === 'PER_BAG'
              ? rateCard.rate
              : rateCard.rateUnit === 'PER_MT'
              ? rateCard.rate / 20
              : 0
            : lastVehicleTrip?.effectivePerBag || 0);

    if (enteredMode === 'PER_MT' && routeAvgPerMt > 0 && curPerMt > 0) {
      const diff = Math.round(curPerMt - routeAvgPerMt);
      if (Math.abs(diff) <= 5) {
        deltaLabel = 'Within avg';
        deltaTone = 'good';
      } else if (diff < 0) {
        deltaLabel = `₹${Math.abs(diff)}/MT cheaper`;
        deltaTone = 'good';
      } else {
        deltaLabel = `+₹${diff}/MT vs avg`;
        deltaTone = 'warn';
      }
    } else if (refPerBag > 0 && curPerBag > 0) {
      const diff = Number((curPerBag - refPerBag).toFixed(1));
      if (Math.abs(diff) <= 0.5) {
        deltaLabel = 'Within avg';
        deltaTone = 'good';
      } else if (diff < 0) {
        deltaLabel = `₹${Math.abs(diff).toFixed(1).replace(/\.0$/, '')}/Bag lower`;
        deltaTone = 'good';
      } else {
        deltaLabel = `+₹${diff.toFixed(1).replace(/\.0$/, '')}/Bag vs avg`;
        deltaTone = 'warn';
      }
    }
  }

  return {
    effectiveRoute: inferredRoute,
    lastVehicleTrip,
    lastRouteTrip,
    routeTripCount,
    routeAvgPerBag,
    routeAvgPerMt,
    routeAvgAmount,
    rateCard,
    recommendedApply,
    comparisonSummary: summaryParts.join(' · '),
    deltaLabel,
    deltaTone,
  };
}

export function buildTransporterDispatchMemo(params: {
  vehicleNo: string;
  route: string;
  planDateLabel: string;
  demandId?: string;
  colorCode?: string;
  transporterName?: string;
  driverName?: string;
  driverMobile?: string;
  capacityMt?: number;
  freightMode?: '' | 'FIXED' | 'PER_BAG' | 'PER_MT';
  freightRate?: number;
  estimatedFreight?: number;
  totalBags: number;
  totalMt: number;
  parties: Array<{
    stopNo: number;
    codeLabel: string;
    partyName: string;
    bags: number;
    route?: string;
  }>;
  obdNo?: string;
  lrChallanNo?: string;
}): string {
  const {
    vehicleNo,
    route,
    planDateLabel,
    demandId,
    colorCode,
    transporterName,
    driverName,
    driverMobile,
    capacityMt = 0,
    freightMode = '',
    freightRate = 0,
    estimatedFreight = 0,
    totalBags,
    totalMt,
    parties,
    obdNo,
    lrChallanNo,
  } = params;

  const unitLabel =
    freightMode === 'PER_BAG'
      ? '/Bag'
      : freightMode === 'PER_MT'
      ? '/MT'
      : freightMode === 'FIXED'
      ? ' Fixed'
      : '';
  const freightStr =
    freightRate > 0 && freightMode
      ? `₹${freightRate.toLocaleString('en-IN')}${unitLabel}${
          estimatedFreight > 0 && freightMode !== 'FIXED'
            ? ` (Est. Total: ₹${estimatedFreight.toLocaleString('en-IN')})`
            : ''
        }`
      : estimatedFreight > 0
      ? `₹${estimatedFreight.toLocaleString('en-IN')}`
      : 'Rate Finalization Pending';

  const lines: string[] = [
    `*TRANSPORTER DISPATCH MEMO${vehicleNo ? ` — ${vehicleNo}` : ''}*`,
    demandId
      ? `Demand ID: ${demandId}${colorCode ? ` (${colorCode})` : ''} | Date: ${planDateLabel}`
      : `Plan Date: ${planDateLabel}`,
    `Gaadi No: *${vehicleNo || 'PENDING ASSIGNMENT'}*${capacityMt > 0 ? ` (${capacityMt} MT)` : ''}`,
    transporterName ? `Transporter: ${transporterName}` : '',
    driverName || driverMobile
      ? `Driver: ${driverName || '—'}${driverMobile ? ` (${driverMobile})` : ''}`
      : 'Driver Name & Mob: Please Confirm',
    `Route: *${route || 'MIX / ALL'}*`,
    obdNo ? `SAP OBD: ${obdNo}` : '',
    lrChallanNo ? `Gate Pass / LR: ${lrChallanNo}` : '',
    `Total Load: *${totalBags.toLocaleString('en-IN')} Bags (${totalMt.toFixed(2)} MT)*`,
    `Decided Freight: *${freightStr}*`,
  ].filter(Boolean);

  if (parties.length > 0) {
    lines.push('----------------------------------');
    lines.push(`*Unloading Stops (${parties.length}):*`);
    for (const p of parties) {
      lines.push(
        `${p.stopNo}. ${p.partyName}${p.codeLabel ? ` (${p.codeLabel})` : ''} — ${p.bags} Bags${
          p.route ? ` [${p.route}]` : ''
        }`
      );
    }
  }

  lines.push('----------------------------------');
  lines.push('Kripaya Gaadi gate-in / reporting time aur driver details share karein.');
  return lines.join('\n');
}



