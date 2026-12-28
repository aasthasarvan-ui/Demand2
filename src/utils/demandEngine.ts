import {
  AgeingBucketId,
  ArchiveBatchBreakdownItem,
  ArchiveBatchBreakdownSummary,
  ArchiveRecord,
  CleanedOrderRow,
  CreatedShortVariantSnapshot,
  DemandLogisticsMeta,
  DemandMatrixData,
  DemandMatrixRow,
  DemandSummaryItem,
  DispatchAgeingBucket,
  DispatchChannel,
  DispatchRegisterDateTrend,
  DispatchRegisterDetailRow,
  DispatchRegisterResult,
  DispatchRegisterSummaryRow,
  FgDeductionMode,
  FgStockItem,
  ManualDemandEntryPayload,
  ManualExcelParsedRow,
  ManualExcelProductCol,
  MatrixWeightSummary,
  OrderDateOption,
  OverQtyInfo,
  PartialMaterialRow,
  PartialMaterialSummary,
  PendingOrderBaselineItem,
  PendingUploadBatch,
  PreDemandLineOverride,
  ProductColumn,
  ProductTallyRow,
  QuickInputPreviewOrderLine,
  QuickInputPreviewResult,
  QuickInputTokenDiagnostic,
  QuickInputTokenOrderDateGroup,
  QuickInputTokenStatus,
  QuickPlanMode,
  RegisterLineStatus,
  RemainingBalanceRow,
  RouteMaterialSummary,
  RouteOverviewSummary,
  RoutePlanLine,
  RouteStockStatus,
  RouteTruckTrip,
  RowWiseDemandLine,
  SapPunchLine,
  VariantShortageInfo,
  VehicleSummaryRow,
} from '../types/demand';
import { extractDigits, nextUnusedColorCode } from './colorEngine';

export function localDateIso(d: Date = new Date()): string {
  if (Number.isNaN(d.getTime())) return '';
  const yyyy = d.getFullYear();
  const mm = String(d.getMonth() + 1).padStart(2, '0');
  const dd = String(d.getDate()).padStart(2, '0');
  return `${yyyy}-${mm}-${dd}`;
}

export interface InlineSkuSpec {
  skuHint: string;
  qty?: number;
  exclude: boolean;
}

export interface ParsedInlinePartyToken {
  rawToken: string;
  baseToken: string;
  partyMaxQty?: number;
  skuRules: InlineSkuSpec[];
  hasPositiveSkuRules: boolean;
}

export function tokenizeInSequence(rawText: string): string[] {
  if (!rawText) return [];
  const rawTokens: string[] = [];
  let cur = '';
  let depth = 0;

  for (let i = 0; i < rawText.length; i += 1) {
    const ch = rawText[i];
    if (ch === '(' || ch === '[') {
      depth += 1;
      cur += ch;
      continue;
    }
    if (ch === ')' || ch === ']') {
      depth = Math.max(0, depth - 1);
      cur += ch;
      continue;
    }
    if (depth === 0 && /[\r\n\t,;\s+/&]/.test(ch)) {
      if (cur.trim()) {
        rawTokens.push(cur.trim());
      }
      cur = '';
      continue;
    }
    cur += ch;
  }
  if (cur.trim()) {
    rawTokens.push(cur.trim());
  }

  // Merge accidental space before "(...)" or "[...]" with previous token, e.g. "81 (DP=30)" -> "81(DP=30)"
  const merged: string[] = [];
  for (const tok of rawTokens) {
    if (
      merged.length > 0 &&
      (tok.startsWith('(') || tok.startsWith('[')) &&
      !/[()[\]]/.test(merged[merged.length - 1])
    ) {
      merged[merged.length - 1] = `${merged[merged.length - 1]}${tok}`;
    } else {
      merged.push(tok);
    }
  }
  return merged;
}

export function parseInlinePartyTokenSpec(rawToken: string): ParsedInlinePartyToken {
  const trimmed = String(rawToken || '').trim();
  const parenMatch = trimmed.match(/^(.+?)\s*(?:\(([^)]*)\)|\[([^\]]*)\])$/);
  const headRaw = (parenMatch ? parenMatch[1] : trimmed).trim();
  const bodyRaw = (parenMatch ? parenMatch[2] ?? parenMatch[3] ?? '' : '').trim();

  let baseToken = headRaw;
  let partyMaxQty: number | undefined;
  const qtyCapMatch = headRaw.match(/^(.+?)\s*[=:]\s*(\d+)$/);
  if (qtyCapMatch && qtyCapMatch[1].trim()) {
    baseToken = qtyCapMatch[1].trim();
    const q = Math.round(Number(qtyCapMatch[2]) || 0);
    if (q >= 0) partyMaxQty = q;
  }

  const skuRules: InlineSkuSpec[] = [];
  if (bodyRaw) {
    const parts = /[,;/+]/.test(bodyRaw)
      ? bodyRaw.split(/[,;/+]+/)
      : bodyRaw.split(/\s+/);
    for (const partRaw of parts) {
      let part = partRaw.trim();
      if (!part) continue;
      let exclude = false;
      if (part.startsWith('-') || part.startsWith('!')) {
        exclude = true;
        part = part.slice(1).trim();
      }
      if (!part) continue;
      let qty: number | undefined;
      let skuHint = part;
      const eqMatch = part.match(/^(.+?)\s*[=:]\s*(\d+)$/);
      if (eqMatch && eqMatch[1].trim()) {
        skuHint = eqMatch[1].trim();
        qty = Math.max(0, Math.round(Number(eqMatch[2]) || 0));
      }
      if (!skuHint) continue;
      skuRules.push({ skuHint, qty, exclude });
    }
  }

  return {
    rawToken: trimmed,
    baseToken: baseToken || trimmed,
    partyMaxQty,
    skuRules,
    hasPositiveSkuRules: skuRules.some((r) => !r.exclude),
  };
}

function matchesInlineSkuHint(skuHint: string, productCode: string, productDescription: string): boolean {
  const rawHint = String(skuHint || '').trim().toUpperCase();
  if (!rawHint) return false;
  const hintClean = rawHint.replace(/[^A-Z0-9]/g, '');
  const normCode = normalizeSkuKey(productCode);
  const descUp = String(productDescription || '').trim().toUpperCase();
  const codeUp = String(productCode || '').trim().toUpperCase();

  if (
    normCode &&
    hintClean &&
    (hintClean === normCode ||
      codeUp.replace(/[^A-Z0-9]/g, '') === hintClean ||
      (hintClean.length >= 4 && normCode.endsWith(hintClean)))
  ) {
    return true;
  }

  const hintDigits = rawHint.match(/\d{5,}/)?.[0];
  if (hintDigits && normCode.includes(hintDigits)) {
    return true;
  }

  const hintWords = rawHint
    .replace(/[^A-Z0-9]+/g, ' ')
    .split(/\s+/)
    .filter((w) => w.length >= 1);
  const descWords = `${codeUp} ${descUp}`
    .replace(/[^A-Z0-9]+/g, ' ')
    .split(/\s+/)
    .filter((w) => w.length >= 1);

  if (hintWords.length > 0 && descWords.length > 0) {
    const allWordsHit = hintWords.every((hw) =>
      descWords.some(
        (dw) => dw === hw || (hw.length >= 2 && (dw.startsWith(hw) || dw.includes(hw)))
      )
    );
    if (allWordsHit) return true;
  }

  // Acronym check e.g. DP -> DAIRY POWER, BGF -> BUFFALO GOLD FEED
  const alphaOnly = rawHint.replace(/[^A-Z]/g, '');
  const descInitials = descUp
    .replace(/[^A-Z0-9]+/g, ' ')
    .split(/\s+/)
    .filter((w) => w.length > 0 && !/^\d+$/.test(w))
    .map((w) => w[0])
    .join('');
  if (alphaOnly.length >= 2 && descInitials.startsWith(alphaOnly)) {
    const weightHint = rawHint.match(/\b(\d{2})\b/)?.[1];
    if (!weightHint || descWords.includes(weightHint)) {
      return true;
    }
  }

  return false;
}

function createInlineTokenEvaluator(spec: ParsedInlinePartyToken): {
  active: boolean;
  evaluateRow: (
    availPendingQty: number,
    productCode: string,
    productDescription: string
  ) => { matched: boolean; qty: number };
} {
  const active = spec.skuRules.length > 0 || spec.partyMaxQty !== undefined;
  if (!active) {
    return {
      active: false,
      evaluateRow: (availPendingQty) => ({ matched: availPendingQty > 0, qty: availPendingQty }),
    };
  }
  let partyCapRem = spec.partyMaxQty !== undefined ? Math.max(0, spec.partyMaxQty) : Infinity;
  const posRules = spec.skuRules
    .filter((r) => !r.exclude)
    .map((r) => ({ ...r, remQty: r.qty !== undefined ? Math.max(0, r.qty) : Infinity }));
  const negRules = spec.skuRules.filter((r) => r.exclude);

  return {
    active: true,
    evaluateRow: (availPendingQty, productCode, productDescription) => {
      if (availPendingQty <= 0) return { matched: false, qty: 0 };
      if (negRules.some((nr) => matchesInlineSkuHint(nr.skuHint, productCode, productDescription))) {
        return { matched: false, qty: 0 };
      }
      let takeQty = availPendingQty;
      if (posRules.length > 0) {
        const matchingRules = posRules.filter((pr) =>
          matchesInlineSkuHint(pr.skuHint, productCode, productDescription)
        );
        if (matchingRules.length === 0) {
          return { matched: false, qty: 0 };
        }
        const activeRule = matchingRules.find((pr) => pr.remQty > 0);
        if (!activeRule) {
          return { matched: false, qty: 0 };
        }
        takeQty = Math.min(availPendingQty, activeRule.remQty);
        if (activeRule.remQty < Infinity) {
          activeRule.remQty = Math.max(0, activeRule.remQty - takeQty);
        }
      }
      if (partyCapRem < Infinity) {
        if (partyCapRem <= 0) return { matched: false, qty: 0 };
        takeQty = Math.min(takeQty, partyCapRem);
        partyCapRem = Math.max(0, partyCapRem - takeQty);
      }
      return { matched: takeQty > 0, qty: takeQty };
    },
  };
}

export function extractAgency(agencyVal: string, partyVal: string): string {
  const cleanAgency = (agencyVal || '').trim();
  const digits = extractDigits(cleanAgency);
  if (digits && cleanAgency !== '#') {
    return digits;
  }

  const upperParty = (partyVal || '').toUpperCase();
  const pos = upperParty.indexOf('AG');
  if (pos >= 0) {
    let numStr = '';
    for (let i = pos + 2; i < upperParty.length; i++) {
      const ch = upperParty[i];
      if (ch >= '0' && ch <= '9') {
        numStr += ch;
      } else if (numStr.length > 0) {
        break;
      }
    }
    return numStr;
  }

  return '';
}

export function routeMatches(rowRoute: string, routeFilter: string): boolean {
  const rf = (routeFilter || '').trim().toUpperCase();
  if (!rf || rf === 'ALL') return true;
  const normFilter = rf.replace(/^R[-\s]*/, '');
  const normRow = (rowRoute || '').trim().toUpperCase().replace(/^R[-\s]*/, '');
  return normRow === normFilter;
}

export function formatDispatchChannelLabel(
  channel?: DispatchChannel,
  posCode?: string
): string {
  const cleanPos = (posCode || '').trim().toUpperCase();
  if (channel === 'POS') {
    return cleanPos ? `POS (${cleanPos})` : 'POS';
  }
  if (channel === 'OPEN_MARKET') {
    return cleanPos ? `Open Market (${cleanPos})` : 'Open Market';
  }
  if (channel === 'SELF_PICKUP') {
    return cleanPos ? `Self Pickup (${cleanPos})` : 'Self Pickup (Ex-Factory)';
  }
  if (cleanPos) return `Standard (${cleanPos})`;
  return 'Standard';
}

export function normalizeLineItemNo(raw?: string): string {
  const s = String(raw ?? '')
    .trim()
    .replace(/^#+/, '')
    .trim()
    .toUpperCase();
  if (!s) return '';
  if (/^\d+$/.test(s)) {
    const stripped = s.replace(/^0+(?=\d)/, '');
    return stripped === '0' ? '' : stripped;
  }
  return s;
}

export function normalizePlantCode(raw?: string): string {
  return String(raw ?? '')
    .trim()
    .replace(/^P:/i, '')
    .trim()
    .toUpperCase();
}

export function normalizeDemandMetaKey(demandId?: string | null): string {
  return String(demandId ?? '').trim().toUpperCase();
}

export function getDemandMetaEntry(
  demandMeta: Record<string, DemandLogisticsMeta> | undefined | null,
  demandId: string | undefined | null
): DemandLogisticsMeta | undefined {
  if (!demandMeta || !demandId) return undefined;
  if (demandMeta[demandId]) return demandMeta[demandId];
  const trimmed = demandId.trim();
  if (trimmed && demandMeta[trimmed]) return demandMeta[trimmed];
  const normalized = trimmed.toUpperCase();
  if (!normalized) return undefined;
  if (demandMeta[normalized]) return demandMeta[normalized];
  for (const [key, value] of Object.entries(demandMeta)) {
    if (key.trim().toUpperCase() === normalized) {
      return value;
    }
  }
  return undefined;
}

export function summarizeRowPlants(
  plantCodes?: Record<string, string>,
  quantities?: Record<string, number>,
  fallbackPlant?: string
): string {
  const seen = new Set<string>();
  const list: string[] = [];
  if (plantCodes) {
    Object.entries(plantCodes).forEach(([pKey, rawPlant]) => {
      const qty = quantities ? Number(quantities[pKey]) || 0 : 1;
      if (qty <= 0) return;
      const p = normalizePlantCode(rawPlant);
      if (p && !seen.has(p)) {
        seen.add(p);
        list.push(p);
      }
    });
  }
  if (list.length > 0) return list.join(' / ');
  return normalizePlantCode(fallbackPlant);
}

export function assignSalesOrderLineItems<
  T extends {
    salesOrder?: string;
    drCode?: string;
    partyName?: string;
    productCode?: string;
    lineItemNo?: string;
  }
>(rows: T[]): T[] {
  if (!Array.isArray(rows) || rows.length === 0) return rows;

  const explicitByOrderProd = new Map<string, string>();
  const usedNumsByOrder = new Map<string, Set<number>>();

  const getOrderGroupKey = (r: T): string => {
    const so = (r.salesOrder || '').trim().toUpperCase();
    if (so) return `SO:${so}`;
    const dr = (r.drCode || '').trim().toUpperCase();
    if (dr) return `DR:${dr}`;
    const p = (r.partyName || '').trim().toUpperCase();
    return p ? `P:${p}` : '__NO_ORDER__';
  };

  rows.forEach((r) => {
    const oKey = getOrderGroupKey(r);
    const pKey = normalizeSkuKey(r.productCode || '');
    const normLi = normalizeLineItemNo(r.lineItemNo);
    if (pKey && normLi) {
      const composite = `${oKey}||${pKey}`;
      if (!explicitByOrderProd.has(composite)) {
        explicitByOrderProd.set(composite, normLi);
      }
      if (/^\d+$/.test(normLi)) {
        let used = usedNumsByOrder.get(oKey);
        if (!used) {
          used = new Set<number>();
          usedNumsByOrder.set(oKey, used);
        }
        used.add(Number(normLi));
      }
    }
  });

  const assignedByOrderProd = new Map<string, string>(explicitByOrderProd);
  const nextCounterByOrder = new Map<string, number>();

  let anyChanged = false;
  const next = rows.map((r) => {
    const oKey = getOrderGroupKey(r);
    const pKey = normalizeSkuKey(r.productCode || '');
    if (!pKey) return r;
    const composite = `${oKey}||${pKey}`;
    let li = normalizeLineItemNo(r.lineItemNo) || assignedByOrderProd.get(composite) || '';
    if (!li) {
      let used = usedNumsByOrder.get(oKey);
      if (!used) {
        used = new Set<number>();
        usedNumsByOrder.set(oKey, used);
      }
      let nextNum = nextCounterByOrder.get(oKey) || 10;
      while (used.has(nextNum)) {
        nextNum += 10;
      }
      used.add(nextNum);
      nextCounterByOrder.set(oKey, nextNum + 10);
      li = String(nextNum);
      assignedByOrderProd.set(composite, li);
    }
    if (r.lineItemNo === li) return r;
    anyChanged = true;
    return { ...r, lineItemNo: li };
  });

  return anyChanged ? next : rows;
}

export function enrichMatrixOrderMetadata(
  matrix: DemandMatrixData,
  cleanedData: CleanedOrderRow[] = [],
  archive: ArchiveRecord[] = []
): DemandMatrixData {
  if (!matrix || matrix.rows.length === 0 || matrix.products.length === 0) return matrix;

  const normalizedCleaned =
    cleanedData.length > 0 ? assignSalesOrderLineItems(cleanedData) : cleanedData;

  const lineItemByDrSoProd = new Map<string, string>();
  const lineItemBySoProd = new Map<string, string>();
  const distChBySo = new Map<string, string>();
  const distChByDr = new Map<string, string>();
  const plantByDrSoProd = new Map<string, string>();
  const plantBySoProd = new Map<string, string>();
  const plantBySo = new Map<string, string>();
  const plantByDr = new Map<string, string>();
  const orderDateByDrSo = new Map<string, string>();
  const orderDateBySo = new Map<string, string>();
  const orderDateByDr = new Map<string, string>();
  const rateByDrSoProd = new Map<string, { rate: number; unit: 'BAG' | 'MT' }>();
  const rateBySoProd = new Map<string, { rate: number; unit: 'BAG' | 'MT' }>();
  const rateByDrProd = new Map<string, { rate: number; unit: 'BAG' | 'MT' }>();
  const rateByProd = new Map<string, { rate: number; unit: 'BAG' | 'MT' }>();
  const salesmanBySo = new Map<string, string>();
  const salesmanByDr = new Map<string, string>();
  const managerBySo = new Map<string, string>();
  const managerByDr = new Map<string, string>();
  const usedNumsByOrder = new Map<string, Set<number>>();

  const registerUsedNum = (orderKey: string, li: string) => {
    if (!orderKey || !/^\d+$/.test(li)) return;
    let s = usedNumsByOrder.get(orderKey);
    if (!s) {
      s = new Set<number>();
      usedNumsByOrder.set(orderKey, s);
    }
    s.add(Number(li));
  };

  const registerSource = (
    drRaw: string,
    soRaw: string,
    matRaw: string,
    liRaw?: string,
    distRaw?: string,
    plantRaw?: string,
    orderDateRaw?: string,
    unitRateRaw?: number,
    rateUnitRaw?: 'BAG' | 'MT',
    salesmanRaw?: string,
    salesManagerRaw?: string
  ) => {
    const dr = (drRaw || '').trim().toUpperCase();
    const so = (soRaw || '').trim().toUpperCase();
    const mat = normalizeSkuKey(matRaw || '');
    const li = normalizeLineItemNo(liRaw);
    const dist = (distRaw || '').trim();
    const plant = normalizePlantCode(plantRaw);
    const ordDate = normalizeDateIso(orderDateRaw) || (orderDateRaw || '').trim();
    const orderGroup = so ? `SO:${so}` : dr ? `DR:${dr}` : '';
    const unitRateVal = Number(unitRateRaw) || 0;
    const rateUnitVal: 'BAG' | 'MT' = rateUnitRaw === 'MT' ? 'MT' : 'BAG';

    if (mat && li) {
      if (dr && so) {
        const k1 = `${dr}||${so}||${mat}`;
        if (!lineItemByDrSoProd.has(k1)) lineItemByDrSoProd.set(k1, li);
      }
      if (so) {
        const k2 = `${so}||${mat}`;
        if (!lineItemBySoProd.has(k2)) lineItemBySoProd.set(k2, li);
      }
      if (orderGroup) registerUsedNum(orderGroup, li);
    }
    if (mat && unitRateVal > 0) {
      const rateInfo = { rate: unitRateVal, unit: rateUnitVal };
      if (dr && so && !rateByDrSoProd.has(`${dr}||${so}||${mat}`)) {
        rateByDrSoProd.set(`${dr}||${so}||${mat}`, rateInfo);
      }
      if (so && !rateBySoProd.has(`${so}||${mat}`)) {
        rateBySoProd.set(`${so}||${mat}`, rateInfo);
      }
      if (dr && !rateByDrProd.has(`${dr}||${mat}`)) {
        rateByDrProd.set(`${dr}||${mat}`, rateInfo);
      }
      if (!rateByProd.has(mat)) {
        rateByProd.set(mat, rateInfo);
      }
    }
    if (dist) {
      if (so && !distChBySo.has(so)) distChBySo.set(so, dist);
      if (dr && !distChByDr.has(dr)) distChByDr.set(dr, dist);
    }
    if (ordDate) {
      if (dr && so && !orderDateByDrSo.has(`${dr}||${so}`)) {
        orderDateByDrSo.set(`${dr}||${so}`, ordDate);
      }
      if (so && !orderDateBySo.has(so)) orderDateBySo.set(so, ordDate);
      if (dr && !orderDateByDr.has(dr)) orderDateByDr.set(dr, ordDate);
    }
    if (plant) {
      if (mat) {
        if (dr && so) {
          const pk1 = `${dr}||${so}||${mat}`;
          if (!plantByDrSoProd.has(pk1)) plantByDrSoProd.set(pk1, plant);
        }
        if (so) {
          const pk2 = `${so}||${mat}`;
          if (!plantBySoProd.has(pk2)) plantBySoProd.set(pk2, plant);
        }
      }
      if (so && !plantBySo.has(so)) plantBySo.set(so, plant);
      if (dr && !plantByDr.has(dr)) plantByDr.set(dr, plant);
    }
    const sm = (salesmanRaw || '').trim();
    if (sm) {
      if (so && !salesmanBySo.has(so)) salesmanBySo.set(so, sm);
      if (dr && !salesmanByDr.has(dr)) salesmanByDr.set(dr, sm);
    }
    const mgr = (salesManagerRaw || '').trim();
    if (mgr) {
      if (so && !managerBySo.has(so)) managerBySo.set(so, mgr);
      if (dr && !managerByDr.has(dr)) managerByDr.set(dr, mgr);
    }
  };

  for (const c of normalizedCleaned) {
    registerSource(
      c.drCode,
      c.salesOrder,
      c.productCode,
      c.lineItemNo,
      c.distributionChannel,
      c.plantCode,
      c.orderDate,
      c.unitRate,
      c.rateUnit,
      c.salesman,
      c.salesManager
    );
  }
  for (const a of archive) {
    registerSource(
      a.drCode,
      a.salesOrder,
      a.materialCode,
      a.lineItemNo,
      a.distributionChannel,
      a.plantCode,
      a.orderDate,
      a.unitRate,
      a.rateUnit,
      a.salesman,
      a.salesManager
    );
  }

  const prodByKey = new Map(matrix.products.map((p) => [p.key, p]));
  matrix.rows.forEach((row) => {
    const so = (row.salesOrder || '').trim().toUpperCase();
    const dr = (row.drCode || '').trim().toUpperCase();
    const orderGroup = so ? `SO:${so}` : dr ? `DR:${dr}` : `ROW:${row.orderKey}`;
    if (row.lineItemNos) {
      Object.entries(row.lineItemNos).forEach(([pKey, rawLi]) => {
        const li = normalizeLineItemNo(rawLi);
        if (!li) return;
        const prod = prodByKey.get(pKey);
        if (prod) {
          registerSource(
            row.drCode,
            row.salesOrder,
            prod.materialCode,
            li,
            row.distributionChannel,
            row.plantCodes?.[pKey] || row.plantCode
          );
        }
        registerUsedNum(orderGroup, li);
      });
    }
    if (row.plantCodes) {
      Object.entries(row.plantCodes).forEach(([pKey, rawPlant]) => {
        const p = normalizePlantCode(rawPlant);
        if (!p) return;
        const prod = prodByKey.get(pKey);
        if (prod) {
          registerSource(row.drCode, row.salesOrder, prod.materialCode, undefined, undefined, p);
        }
      });
    }
    if (row.distributionChannel?.trim()) {
      if (so && !distChBySo.has(so)) distChBySo.set(so, row.distributionChannel.trim());
      if (dr && !distChByDr.has(dr)) distChByDr.set(dr, row.distributionChannel.trim());
    }
    const rowPlant = normalizePlantCode(row.plantCode);
    if (rowPlant && !rowPlant.includes('/')) {
      if (so && !plantBySo.has(so)) plantBySo.set(so, rowPlant);
      if (dr && !plantByDr.has(dr)) plantByDr.set(dr, rowPlant);
    }
  });

  const nextCounterByOrder = new Map<string, number>();
  let anyRowChanged = false;

  const enrichedRows = matrix.rows.map((row) => {
    const so = (row.salesOrder || '').trim().toUpperCase();
    const dr = (row.drCode || '').trim().toUpperCase();
    const orderGroup = so ? `SO:${so}` : dr ? `DR:${dr}` : `ROW:${row.orderKey}`;

    let resolvedDist = (row.distributionChannel || '').trim();
    if (!resolvedDist) {
      resolvedDist =
        (so ? distChBySo.get(so) : undefined) ||
        (dr ? distChByDr.get(dr) : undefined) ||
        (row.channel === 'POS'
          ? 'POS'
          : row.channel === 'OPEN_MARKET'
          ? 'Open Market'
          : row.channel === 'SELF_PICKUP'
          ? 'Self Pickup'
          : '');
    }

    const nextLineItems: Record<string, string> = { ...(row.lineItemNos || {}) };
    const nextPlantCodes: Record<string, string> = { ...(row.plantCodes || {}) };
    const nextUnitRates: Record<string, number> = { ...(row.unitRates || {}) };
    const nextRateUnits: Record<string, 'BAG' | 'MT'> = { ...(row.rateUnits || {}) };
    let lineItemsChanged = false;
    let plantCodesChanged = false;
    let unitRatesChanged = false;

    for (const prod of matrix.products) {
      const qty = Number(row.quantities[prod.key]) || 0;
      const matKey = normalizeSkuKey(prod.materialCode);

      // Line item resolution
      const existingRaw = nextLineItems[prod.key];
      const existingNorm = normalizeLineItemNo(existingRaw);
      if (existingNorm) {
        if (existingRaw !== existingNorm) {
          nextLineItems[prod.key] = existingNorm;
          lineItemsChanged = true;
        }
      } else if (qty > 0) {
        let resolvedLi =
          (dr && so && matKey ? lineItemByDrSoProd.get(`${dr}||${so}||${matKey}`) : undefined) ||
          (so && matKey ? lineItemBySoProd.get(`${so}||${matKey}`) : undefined) ||
          '';

        if (!resolvedLi) {
          let used = usedNumsByOrder.get(orderGroup);
          if (!used) {
            used = new Set<number>();
            usedNumsByOrder.set(orderGroup, used);
          }
          let seq = nextCounterByOrder.get(orderGroup) || 10;
          while (used.has(seq)) {
            seq += 10;
          }
          used.add(seq);
          nextCounterByOrder.set(orderGroup, seq + 10);
          resolvedLi = String(seq);
          if (so && matKey) {
            lineItemBySoProd.set(`${so}||${matKey}`, resolvedLi);
          }
        }

        if (resolvedLi) {
          nextLineItems[prod.key] = resolvedLi;
          lineItemsChanged = true;
        }
      }

      // Plant resolution per SKU
      const existingPlantRaw = nextPlantCodes[prod.key];
      const existingPlantNorm = normalizePlantCode(existingPlantRaw);
      if (existingPlantNorm) {
        if (existingPlantRaw !== existingPlantNorm) {
          nextPlantCodes[prod.key] = existingPlantNorm;
          plantCodesChanged = true;
        }
      } else if (qty > 0) {
        const singleRowPlant =
          row.plantCode && !row.plantCode.includes('/')
            ? normalizePlantCode(row.plantCode)
            : '';
        const resolvedPlant =
          (dr && so && matKey ? plantByDrSoProd.get(`${dr}||${so}||${matKey}`) : undefined) ||
          (so && matKey ? plantBySoProd.get(`${so}||${matKey}`) : undefined) ||
          singleRowPlant ||
          (so ? plantBySo.get(so) : undefined) ||
          (dr ? plantByDr.get(dr) : undefined) ||
          '';
        if (resolvedPlant) {
          nextPlantCodes[prod.key] = resolvedPlant;
          plantCodesChanged = true;
        }
      }

      // Unit Rate resolution per SKU / Party / SO
      const existingRate = Number(nextUnitRates[prod.key]) || 0;
      if (existingRate <= 0 && qty > 0 && matKey) {
        const resolvedRate =
          (dr && so ? rateByDrSoProd.get(`${dr}||${so}||${matKey}`) : undefined) ||
          (so ? rateBySoProd.get(`${so}||${matKey}`) : undefined) ||
          (dr ? rateByDrProd.get(`${dr}||${matKey}`) : undefined) ||
          rateByProd.get(matKey);
        if (resolvedRate && resolvedRate.rate > 0) {
          nextUnitRates[prod.key] = resolvedRate.rate;
          nextRateUnits[prod.key] = resolvedRate.unit;
          unitRatesChanged = true;
        }
      }
    }

    const fallbackOrderPlant =
      row.plantCode ||
      (so ? plantBySo.get(so) : undefined) ||
      (dr ? plantByDr.get(dr) : undefined);
    const resolvedRowPlant = summarizeRowPlants(
      nextPlantCodes,
      row.quantities,
      fallbackOrderPlant
    );

    const existingOrderDateRaw = (row.orderDate || '').trim();
    const existingOrderDateNorm = normalizeDateIso(existingOrderDateRaw) || existingOrderDateRaw;
    const resolvedOrderDate =
      existingOrderDateNorm ||
      (dr && so ? orderDateByDrSo.get(`${dr}||${so}`) : undefined) ||
      (so ? orderDateBySo.get(so) : undefined) ||
      (dr ? orderDateByDr.get(dr) : undefined) ||
      '';

    const resolvedSalesman =
      (row.salesman || '').trim() ||
      (so ? salesmanBySo.get(so) : undefined) ||
      (dr ? salesmanByDr.get(dr) : undefined) ||
      '';
    const resolvedManager =
      (row.salesManager || '').trim() ||
      (so ? managerBySo.get(so) : undefined) ||
      (dr ? managerByDr.get(dr) : undefined) ||
      '';

    const distChanged = Boolean(resolvedDist && resolvedDist !== (row.distributionChannel || '').trim());
    const rowPlantChanged = Boolean(
      resolvedRowPlant && resolvedRowPlant !== normalizePlantCode(row.plantCode)
    );
    const orderDateChanged = Boolean(
      resolvedOrderDate && resolvedOrderDate !== existingOrderDateRaw
    );
    const salesmanChanged = Boolean(resolvedSalesman && resolvedSalesman !== (row.salesman || '').trim());
    const managerChanged = Boolean(resolvedManager && resolvedManager !== (row.salesManager || '').trim());
    if (
      !lineItemsChanged &&
      !distChanged &&
      !plantCodesChanged &&
      !rowPlantChanged &&
      !orderDateChanged &&
      !unitRatesChanged &&
      !salesmanChanged &&
      !managerChanged
    ) {
      return row;
    }
    anyRowChanged = true;
    return {
      ...row,
      orderDate: resolvedOrderDate || row.orderDate,
      distributionChannel: resolvedDist || row.distributionChannel,
      lineItemNos: Object.keys(nextLineItems).length > 0 ? nextLineItems : row.lineItemNos,
      plantCode: resolvedRowPlant || row.plantCode,
      plantCodes: Object.keys(nextPlantCodes).length > 0 ? nextPlantCodes : row.plantCodes,
      unitRates: Object.keys(nextUnitRates).length > 0 ? nextUnitRates : row.unitRates,
      rateUnits: Object.keys(nextRateUnits).length > 0 ? nextRateUnits : row.rateUnits,
      salesman: resolvedSalesman || row.salesman,
      salesManager: resolvedManager || row.salesManager,
    };
  });

  if (!anyRowChanged) return matrix;
  return {
    ...matrix,
    rows: enrichedRows,
  };
}

export function lookupProductDescription(
  productCode: string,
  cleanedData: CleanedOrderRow[],
  archive: ArchiveRecord[] = []
): { productDescription: string; source: 'cleaned' | 'archive' | 'none'; canonicalCode?: string } {
  const raw = (productCode || '').trim().toUpperCase();
  if (!raw) return { productDescription: '', source: 'none' };
  const stripped = raw.replace(/^0+/, '') || raw;

  // 1. Exact match in Pending Orders (Cleaned_Data)
  for (const row of cleanedData) {
    const code = (row.productCode || '').trim();
    const codeUp = code.toUpperCase();
    const desc = (row.productDescription || '').trim();
    if (codeUp === raw && desc) {
      return { productDescription: desc, source: 'cleaned', canonicalCode: code };
    }
  }
  // 2. Leading-zero normalized match in Pending Orders
  for (const row of cleanedData) {
    const code = (row.productCode || '').trim();
    const codeStripped = code.toUpperCase().replace(/^0+/, '') || code.toUpperCase();
    const desc = (row.productDescription || '').trim();
    if (codeStripped === stripped && desc) {
      return { productDescription: desc, source: 'cleaned', canonicalCode: code };
    }
  }
  // 3. Fallback: match from Demand Archive
  for (let i = archive.length - 1; i >= 0; i--) {
    const rec = archive[i];
    const code = (rec.materialCode || '').trim();
    const codeUp = code.toUpperCase();
    const codeStripped = codeUp.replace(/^0+/, '') || codeUp;
    const desc = (rec.productDescription || '').trim();
    if ((codeUp === raw || codeStripped === stripped) && desc) {
      return { productDescription: desc, source: 'archive', canonicalCode: code };
    }
  }

  return { productDescription: '', source: 'none' };
}

export function lookupPartyMeta(
  drCode: string,
  agNo: string,
  cleanedData: CleanedOrderRow[],
  archive: ArchiveRecord[] = []
): {
  drCode: string;
  agNo: string;
  partyName: string;
  route: string;
  posCode: string;
  channel?: DispatchChannel;
} | null {
  const drUp = (drCode || '').trim().toUpperCase();
  const drClean = drUp.replace(/[\s-]+/g, '');
  const agDigits = extractDigits((agNo || '').trim());
  if (!drUp && !agDigits) return null;

  for (const row of cleanedData) {
    const rDr = (row.drCode || '').trim().toUpperCase();
    const rAg = extractAgency(row.agency, row.partyName);
    const rPos = (row.posCode || '').trim().toUpperCase();
    const rPosClean = rPos.replace(/[\s-]+/g, '');
    if (
      (drUp && (rDr === drUp || rPos === drUp || (drClean && rPosClean === drClean))) ||
      (agDigits && rAg === agDigits)
    ) {
      return {
        drCode: rDr,
        agNo: rAg,
        partyName: (row.partyName || '').trim(),
        route: (row.route || '').trim(),
        posCode: rPos,
        channel: row.channel,
      };
    }
  }

  for (let i = archive.length - 1; i >= 0; i--) {
    const rec = archive[i];
    const rDr = (rec.drCode || '').trim().toUpperCase();
    const rAg = extractAgency(rec.agNo, rec.partyName);
    const rPos = (rec.posCode || '').trim().toUpperCase();
    const rPosClean = rPos.replace(/[\s-]+/g, '');
    if (
      (drUp && (rDr === drUp || rPos === drUp || (drClean && rPosClean === drClean))) ||
      (agDigits && rAg === agDigits)
    ) {
      return {
        drCode: rDr,
        agNo: rAg,
        partyName: (rec.partyName || '').trim(),
        route: (rec.route || '').trim(),
        posCode: rPos,
        channel: rec.channel,
      };
    }
  }

  return null;
}

export function getUniqueCatalogProducts(
  cleanedData: CleanedOrderRow[],
  archive: ArchiveRecord[] = []
): Array<{ productCode: string; productDescription: string; source: 'cleaned' | 'archive' }> {
  const map = new Map<
    string,
    { productCode: string; productDescription: string; source: 'cleaned' | 'archive' }
  >();
  for (const row of cleanedData) {
    const code = (row.productCode || '').trim();
    const desc = (row.productDescription || '').trim();
    if (!code) continue;
    const key = code.toUpperCase();
    if (!map.has(key)) {
      map.set(key, { productCode: code, productDescription: desc || code, source: 'cleaned' });
    }
  }
  for (const rec of archive) {
    const code = (rec.materialCode || '').trim();
    const desc = (rec.productDescription || '').trim();
    if (!code) continue;
    const key = code.toUpperCase();
    if (!map.has(key)) {
      map.set(key, { productCode: code, productDescription: desc || code, source: 'archive' });
    }
  }
  return Array.from(map.values()).sort((a, b) =>
    a.productDescription.localeCompare(b.productDescription)
  );
}

/**
 * Exact parity with VBA MatchesPartyTokenV16:
 * 1. Exact DR Code match
 * 2. Exact Agency Number match (81 ONLY matches 81, never 8150 or 181; POS1717 never grabs unrelated AG 1717)
 * 3. Exact Sales Order match
 * 4. Exact POS / Column-AA match (supports POS1717, POS-1717, POS 1717, DR/POS tokens)
 */
export function isPosOrderRow(row: {
  channel?: DispatchChannel;
  posCode?: string;
  drCode?: string;
  distributionChannel?: string;
}): boolean {
  const chan = (row.channel || '').trim().toUpperCase();
  const pos = (row.posCode || '').trim().toUpperCase();
  const dr = (row.drCode || '').trim().toUpperCase();
  const distCh = (row.distributionChannel || '').trim().toUpperCase();
  return (
    chan === 'POS' ||
    Boolean(pos) ||
    dr.startsWith('POS') ||
    distCh === 'POS' ||
    /\bPOS\b/.test(distCh)
  );
}

export function matchesPartyToken(
  drVal: string,
  agencyVal: string,
  soVal: string,
  partyVal: string,
  kRaw: string,
  kClean: string,
  kDigits: string,
  posVal = '',
  altDrVal = '',
  allowParentDrToMatchPos = true
): boolean {
  const drUp = (drVal || '').trim().toUpperCase();
  const altDrUp = (altDrVal || '').trim().toUpperCase();
  const agencyUp = (agencyVal || '').trim().toUpperCase();
  const soUp = (soVal || '').trim().toUpperCase();
  const posUp = (posVal || '').trim().toUpperCase();
  const partyUp = (partyVal || '').trim().toUpperCase();

  const isPosToken = /^POS[\s\-_]*[A-Z0-9]*$/i.test(kClean) && kClean.startsWith('POS');
  const posDigitsOnly = isPosToken ? kClean.slice(3) : '';
  const rowLooksPos = Boolean(posUp) || drUp.startsWith('POS');

  // 1. Exact DR Code match (supports Column AA DR Code, fallback Sold-to Party, and space/hyphen normalization)
  if (drUp && (drUp === kRaw || drUp.replace(/[\s-]+/g, '') === kClean)) {
    if (!rowLooksPos || isPosToken || allowParentDrToMatchPos) {
      return true;
    }
  }
  if (
    altDrUp &&
    (allowParentDrToMatchPos || (!rowLooksPos && !isPosToken)) &&
    (altDrUp === kRaw || altDrUp.replace(/[\s-]+/g, '') === kClean)
  ) {
    return true;
  }

  // 2. Exact Agency text or Agency Number match (never let Retail Agency token pull POS sub-orders unless allowed)
  if (!rowLooksPos || isPosToken || allowParentDrToMatchPos) {
    if (agencyUp && (agencyUp === kRaw || agencyUp.replace(/[\s-]+/g, '') === kClean)) {
      return true;
    }
    if (kDigits && !isPosToken) {
      const cleanAgencyCol = extractDigits(agencyVal);
      const extractedPartyAg = extractAgency(agencyVal, partyVal);
      if (
        (cleanAgencyCol && cleanAgencyCol === kDigits) ||
        (extractedPartyAg && extractedPartyAg === kDigits)
      ) {
        return true;
      }
    }
  }

  // 3. Exact Sales Order match (Sales Order number is uniquely per-order)
  if (soUp && (soUp === kRaw || soUp.replace(/[\s-]+/g, '') === kClean)) {
    return true;
  }

  // 4. Exact POS / Column AA match (including combined tokens like "POS1717 / DR1234" or numeric POS under POS column)
  if (posUp && (isPosToken || allowParentDrToMatchPos)) {
    const posClean = posUp.replace(/[\s-]+/g, '');
    if (posUp === kRaw || posClean === kClean) {
      return true;
    }
    const posSubTokens = posUp.split(/[\s,;/|()]+/).filter(Boolean);
    for (const sub of posSubTokens) {
      const subClean = sub.replace(/[\s-]+/g, '');
      if (sub === kRaw || subClean === kClean) {
        return true;
      }
      if (posDigitsOnly && (subClean === posDigitsOnly || sub === posDigitsOnly)) {
        return true;
      }
      if (!isPosToken && allowParentDrToMatchPos && kClean && subClean === `POS${kClean}`) {
        return true;
      }
    }
    if (posDigitsOnly && posClean === posDigitsOnly) {
      return true;
    }
    if (!isPosToken && allowParentDrToMatchPos && kClean && posClean === `POS${kClean}`) {
      return true;
    }
  }

  // 5. Exact word-token match in Party Name for explicit POS codes (e.g. POS1717 inside Sold-to Party Name)
  if (isPosToken && partyUp) {
    const partyCompact = partyUp.replace(/POS[\s\-_]+/g, 'POS');
    const partyTokens = partyCompact.split(/[\s,;/|()]+/).filter(Boolean);
    if (partyTokens.some((t) => t === kClean || t === kRaw)) {
      return true;
    }
  }

  return false;
}

export function matchesPartyTokenForPlanMode(
  cleanRow: Pick<
    CleanedOrderRow,
    'drCode' | 'altDrCode' | 'agency' | 'salesOrder' | 'partyName' | 'posCode' | 'channel' | 'distributionChannel'
  >,
  kRaw: string,
  kClean: string,
  kDigits: string,
  planMode: QuickPlanMode = 'ALL'
): boolean {
  const drVal = (cleanRow.drCode || '').trim().toUpperCase();
  const altDrVal = (cleanRow.altDrCode || '').trim().toUpperCase();
  const agencyVal = (cleanRow.agency || '').trim().toUpperCase();
  const soVal = (cleanRow.salesOrder || '').trim().toUpperCase();
  const posVal = (cleanRow.posCode || '').trim().toUpperCase();
  const partyVal = (cleanRow.partyName || '').trim();

  const rowIsPos = isPosOrderRow(cleanRow);
  const isExplicitPosToken = /^POS[\s\-_]*[A-Z0-9]*$/i.test(kClean) && kClean.startsWith('POS');
  const isDirectSoMatch = Boolean(soVal) && (soVal === kRaw || soVal.replace(/[\s-]+/g, '') === kClean);

  // In Retail / Standard / Open Market / Self Pickup modes, never pull POS orders via DR Code / Agency
  if (
    (planMode === 'STANDARD' || planMode === 'OPEN_MARKET' || planMode === 'SELF_PICKUP') &&
    rowIsPos &&
    !isExplicitPosToken &&
    !isDirectSoMatch
  ) {
    return false;
  }

  // In Auto (ALL) mode: typing a Retail DR Code / Agency never drags POS child orders unless token itself is POS or SO
  if (planMode === 'ALL' && rowIsPos && !isExplicitPosToken && !isDirectSoMatch) {
    return false;
  }

  const allowParentDrToMatchPos = planMode === 'POS';
  return matchesPartyToken(
    drVal,
    agencyVal,
    soVal,
    partyVal,
    kRaw,
    kClean,
    kDigits,
    posVal,
    altDrVal,
    allowParentDrToMatchPos
  );
}

export function isArchiveDeducted(rec: ArchiveRecord): boolean {
  return (
    rec.deducted === true ||
    (rec.status || '').trim().toUpperCase().includes('DEDUCTED')
  );
}

export function buildOrderPlanKey(
  drCode: string,
  salesOrder: string,
  materialCode: string,
  agNo = '',
  posCode = '',
  partyName = ''
): string {
  const dr = (drCode || '').trim().toUpperCase();
  const so = (salesOrder || '').trim().toUpperCase();
  const mat = (materialCode || '').trim().toUpperCase();
  if (!mat) return '';
  if (dr) return `${dr}||${so}||${mat}`;
  const ag = extractAgency(agNo, partyName);
  const pos = (posCode || '').trim().toUpperCase();
  const party = (partyName || '').trim().toUpperCase();
  const partyId = ag ? `AG:${ag}` : pos ? `POS:${pos}` : party ? `P:${party}` : so ? `SO:${so}` : '';
  if (!partyId) return '';
  return `${partyId}||${so}||${mat}`;
}

/**
 * Sums ONLY active (non-deducted) archived quantities per party||SO||MAT.
 * Records already deducted from Cleaned_Data are excluded so remaining
 * balances from partial plans/dispatches are never double-subtracted.
 */
export function buildPlannedQtyMap(
  archive: ArchiveRecord[],
  excludeDemandId?: string
): Map<string, number> {
  const map = new Map<string, number>();
  const skipId = excludeDemandId ? excludeDemandId.trim().toUpperCase() : '';
  for (const rec of archive) {
    if (isArchiveDeducted(rec)) continue;
    if (skipId && (rec.demandId || '').trim().toUpperCase() === skipId) continue;
    const qty = Number(rec.qty) || 0;
    if (qty <= 0) continue;
    const key = buildOrderPlanKey(
      rec.drCode,
      rec.salesOrder,
      rec.materialCode,
      rec.agNo,
      rec.posCode || '',
      rec.partyName
    );
    if (key) {
      map.set(key, (map.get(key) || 0) + qty);
    }
  }
  return map;
}

export function buildUniqueDemandId(
  existingArchive: ArchiveRecord[],
  vehNo: string,
  now: Date
): string {
  const pad = (n: number) => String(n).padStart(2, '0');
  const stamp = `${now.getFullYear()}${pad(now.getMonth() + 1)}${pad(now.getDate())}_${pad(
    now.getHours()
  )}${pad(now.getMinutes())}${pad(now.getSeconds())}`;
  const baseId = `${vehNo.toUpperCase()}_${stamp}`;

  const existingIds = new Set(existingArchive.map((r) => r.demandId.trim().toUpperCase()));
  if (!existingIds.has(baseId.toUpperCase())) return baseId;

  let seq = 2;
  while (existingIds.has(`${baseId}_${seq}`.toUpperCase())) {
    seq += 1;
  }
  return `${baseId}_${seq}`;
}

export function formatLocalIsoWithOffset(d: Date): string {
  const pad = (n: number) => String(n).padStart(2, '0');
  const yr = d.getFullYear();
  const mo = pad(d.getMonth() + 1);
  const dy = pad(d.getDate());
  const hr = pad(d.getHours());
  const mn = pad(d.getMinutes());
  const sc = pad(d.getSeconds());
  const offsetMin = -d.getTimezoneOffset();
  const sign = offsetMin >= 0 ? '+' : '-';
  const absMin = Math.abs(offsetMin);
  const offH = pad(Math.floor(absMin / 60));
  const offM = pad(absMin % 60);
  return `${yr}-${mo}-${dy}T${hr}:${mn}:${sc}${sign}${offH}:${offM}`;
}

export function resolveEffectiveDemandDateTime(demandDateIso?: string): {
  dateObj: Date;
  isoString: string;
  dateIso: string;
  isBackdate: boolean;
} {
  const realNow = new Date();
  const todayIso = localDateIso(realNow);
  const cleanIso = normalizeDateIso(demandDateIso);
  if (!cleanIso || cleanIso === todayIso) {
    return {
      dateObj: realNow,
      isoString: formatLocalIsoWithOffset(realNow),
      dateIso: todayIso,
      isBackdate: false,
    };
  }
  const m = cleanIso.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) {
    return {
      dateObj: realNow,
      isoString: formatLocalIsoWithOffset(realNow),
      dateIso: todayIso,
      isBackdate: false,
    };
  }
  const yr = Number(m[1]);
  const mo = Number(m[2]);
  const dy = Number(m[3]);
  const d = new Date(
    yr,
    mo - 1,
    dy,
    realNow.getHours(),
    realNow.getMinutes(),
    realNow.getSeconds()
  );
  if (Number.isNaN(d.getTime())) {
    return {
      dateObj: realNow,
      isoString: formatLocalIsoWithOffset(realNow),
      dateIso: todayIso,
      isBackdate: false,
    };
  }
  return {
    dateObj: d,
    isoString: formatLocalIsoWithOffset(d),
    dateIso: cleanIso,
    isBackdate: cleanIso < todayIso,
  };
}

export function annotateMultiSalesOrders(rows: DemandMatrixRow[]): {
  rows: DemandMatrixRow[];
  multiSoRowCount: number;
} {
  const partySoMap = new Map<string, Set<string>>();
  for (const row of rows) {
    const dr = (row.drCode || '').trim();
    const ag = (row.agNo || '').trim();
    const pKey = ag ? `${ag}|${dr}` : dr;
    const so = (row.salesOrder || '').trim();
    if (!partySoMap.has(pKey)) {
      partySoMap.set(pKey, new Set());
    }
    if (so) partySoMap.get(pKey)!.add(so);
  }

  let multiSoRowCount = 0;
  const annotated = rows.map((row) => {
    const dr = (row.drCode || '').trim();
    const ag = (row.agNo || '').trim();
    const pKey = ag ? `${ag}|${dr}` : dr;
    const soList = Array.from(partySoMap.get(pKey) || []);
    const multiSoCount = soList.length;
    if (multiSoCount >= 2) multiSoRowCount += 1;
    return {
      ...row,
      multiSoCount,
      multiSoList: soList,
    };
  });

  return { rows: annotated, multiSoRowCount };
}

export interface GenerateDemandResult {
  matrix: DemandMatrixData;
  archiveRecords: ArchiveRecord[];
  multiSoRowCount: number;
  overQtyCount: number;
  nextColorCounter: number;
  unmatchedTokens: string[];
}

export function generateDemandInTypedSequence(params: {
  vehicleNo: string;
  rawParties: string;
  routeFilter: string;
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  colorCounter: number;
  planMode?: QuickPlanMode;
  posCodeInput?: string;
  orderDateFilter?: string[];
  tokenOrderDates?: Record<string, string[]>;
  demandDateIso?: string;
  preDemandOverrides?: Record<string, PreDemandLineOverride>;
}): GenerateDemandResult | null {
  const vehNo = params.vehicleNo.trim().toUpperCase();
  const routeFilter = params.routeFilter.trim();
  const planMode: QuickPlanMode = params.planMode || 'ALL';
  const cleanPosInput = (params.posCodeInput || '').trim().toUpperCase();
  const rawSeqTokens = tokenizeInSequence(params.rawParties);
  const seqTokens =
    rawSeqTokens.length > 0 ? rawSeqTokens : cleanPosInput ? [cleanPosInput] : [];
  if (!vehNo || seqTokens.length === 0) return null;

  const dateFilterSet =
    params.orderDateFilter && params.orderDateFilter.length > 0
      ? new Set(params.orderDateFilter.map((d) => d.trim()).filter(Boolean))
      : null;

  const tokenDateSets = new Map<string, Set<string>>();
  if (params.tokenOrderDates) {
    for (const [tk, list] of Object.entries(params.tokenOrderDates)) {
      const normK = tk.trim().toUpperCase().replace(/[\s-]+/g, '');
      const cleanList = Array.isArray(list) ? list.map((x) => x.trim()).filter(Boolean) : [];
      if (normK && cleanList.length > 0) {
        tokenDateSets.set(normK, new Set(cleanList));
      }
    }
  }

  const alreadyPlanned = buildPlannedQtyMap(params.archive);
  const processedRowIds = new Set<string>();
  const rowMap = new Map<string, DemandMatrixRow>();
  const orderedRows: DemandMatrixRow[] = [];
  const prodMap = new Map<string, ProductColumn>();
  const unmatchedTokens: string[] = [];

  for (let seqIdx = 0; seqIdx < seqTokens.length; seqIdx++) {
    const tokenSpec = parseInlinePartyTokenSpec(seqTokens[seqIdx]);
    const kRaw = tokenSpec.baseToken.trim().toUpperCase();
    const kClean = kRaw.replace(/[\s-]+/g, '');
    const kDigits = extractDigits(kRaw);
    const inlineEvaluator = createInlineTokenEvaluator(tokenSpec);
    let tokenMatchedAny = false;

    const tokenBaseCandidates = params.cleanedData.filter((cleanRow) => {
      if (processedRowIds.has(cleanRow.id)) return false;
      const rawOpenQty = Number(cleanRow.openQuantity) || 0;
      if (rawOpenQty <= 0) return false;
      if (!routeMatches(cleanRow.route, routeFilter)) return false;
      return matchesPartyTokenForPlanMode(cleanRow, kRaw, kClean, kDigits, planMode);
    });
    const perTokenDateSet = tokenDateSets.get(kClean);
    const effectiveTokenDateSet = perTokenDateSet
      ? perTokenDateSet
      : dateFilterSet &&
        tokenBaseCandidates.some((cleanRow) => {
          const rowDateKey = normalizeDateIso(cleanRow.orderDate) || '__NO_DATE__';
          return dateFilterSet.has(rowDateKey);
        })
      ? dateFilterSet
      : null;
    const tokenCandidates = effectiveTokenDateSet
      ? tokenBaseCandidates.filter((cleanRow) => {
          const rowDateKey = normalizeDateIso(cleanRow.orderDate) || '__NO_DATE__';
          return effectiveTokenDateSet.has(rowDateKey);
        })
      : tokenBaseCandidates;
    const posModeOnlyPos =
      planMode === 'POS' &&
      !cleanPosInput &&
      tokenCandidates.some((r) => isPosOrderRow(r));
    const filteredCandidates = posModeOnlyPos
      ? tokenCandidates.filter((r) => isPosOrderRow(r))
      : tokenCandidates;

    for (const cleanRow of filteredCandidates) {
      if (processedRowIds.has(cleanRow.id)) continue;
      const rawOpenQty = Number(cleanRow.openQuantity) || 0;
      if (rawOpenQty <= 0) continue;

      const drVal = (cleanRow.drCode || '').trim().toUpperCase();
      const agencyVal = (cleanRow.agency || '').trim().toUpperCase();
      const soVal = (cleanRow.salesOrder || '').trim().toUpperCase();
      const posVal = (cleanRow.posCode || '').trim().toUpperCase();
      const partyVal = (cleanRow.partyName || '').trim();
      const prodCodeVal = (cleanRow.productCode || '').trim();
      const prodDescVal = (cleanRow.productDescription || '').trim() || prodCodeVal;

      if (true) {
        processedRowIds.add(cleanRow.id);
        tokenMatchedAny = true;

        const planCheckKey = buildOrderPlanKey(
          drVal,
          soVal,
          prodCodeVal,
          agencyVal,
          posVal,
          partyVal
        );
        const alreadyQty = planCheckKey ? alreadyPlanned.get(planCheckKey) || 0 : 0;
        let availPendingQty = 0;

        if (alreadyQty >= rawOpenQty) {
          if (planCheckKey) alreadyPlanned.set(planCheckKey, alreadyQty - rawOpenQty);
          availPendingQty = 0;
        } else {
          availPendingQty = rawOpenQty - alreadyQty;
          if (planCheckKey) alreadyPlanned.set(planCheckKey, 0);
        }

        if (availPendingQty > 0) {
          const inlineRes = inlineEvaluator.evaluateRow(
            availPendingQty,
            prodCodeVal,
            prodDescVal
          );
          if (!inlineRes.matched || inlineRes.qty <= 0) {
            continue;
          }
          const lineOverride = params.preDemandOverrides?.[cleanRow.id];
          const isDeleted = Boolean(lineOverride?.deleted);
          const isIncluded = !isDeleted && (lineOverride ? lineOverride.included : true);
          const effectiveQty = isIncluded
            ? lineOverride?.qty !== undefined
              ? Math.max(0, Math.round(Number(lineOverride.qty) || 0))
              : inlineRes.qty
            : 0;
          if (!isIncluded || effectiveQty <= 0) {
            continue;
          }

          const rowIsPos = isPosOrderRow(cleanRow);
          const isExplicitPosToken =
            /^POS[\s\-_]*[A-Z0-9]*$/i.test(kClean) && kClean.startsWith('POS');
          const cleanPosNoSpace = cleanPosInput.replace(/[\s-]+/g, '');
          const matchesCleanPosInput =
            Boolean(cleanPosNoSpace) &&
            (posVal.replace(/[\s-]+/g, '') === cleanPosNoSpace ||
              drVal.replace(/[\s-]+/g, '') === cleanPosNoSpace ||
              kClean === cleanPosNoSpace);
          const rowChannel: DispatchChannel = rowIsPos
            ? 'POS'
            : isExplicitPosToken
            ? 'POS'
            : cleanRow.channel && cleanRow.channel !== 'POS'
            ? cleanRow.channel
            : planMode !== 'ALL' && planMode !== 'POS'
            ? planMode
            : cleanRow.channel ||
              (planMode === 'POS' && matchesCleanPosInput ? 'POS' : 'STANDARD');
          const rowPos =
            rowChannel === 'POS'
              ? posVal || (matchesCleanPosInput ? cleanPosInput : '')
              : '';
          const rDistCh = (cleanRow.distributionChannel || '').trim().toUpperCase();
          const agExtracted = extractAgency(agencyVal, partyVal);
          const orderKey = drVal
            ? `${drVal}||${soVal}||${rowChannel}||${rowPos}||${rDistCh}`
            : `${agExtracted || partyVal}||${soVal}||${rowChannel}||${rowPos}||${rDistCh}`;
          const prodKey = `${prodCodeVal.toUpperCase()}||${prodDescVal.toUpperCase()}`;

          let row = rowMap.get(orderKey);
          if (!row) {
            row = {
              orderKey,
              seqIdx: seqIdx + 1,
              vehicleNo: vehNo,
              route: (cleanRow.route || '').trim(),
              agNo: extractAgency(agencyVal, partyVal),
              drCode: drVal,
              salesOrder: soVal,
              partyName: partyVal,
              quantities: {},
              lineItemNos: {},
              plantCodes: {},
              unitRates: {},
              rateUnits: {},
              originalQuantities: {},
              multiSoCount: 1,
              multiSoList: soVal ? [soVal] : [],
              channel: rowChannel,
              posCode: rowPos || undefined,
              isManual: false,
              orderDate: cleanRow.orderDate,
              distributionChannel: cleanRow.distributionChannel,
              plantCode: normalizePlantCode(cleanRow.plantCode) || undefined,
              salesman: cleanRow.salesman,
              salesManager: cleanRow.salesManager,
            };
            rowMap.set(orderKey, row);
            orderedRows.push(row);
          } else {
            if (!row.orderDate && cleanRow.orderDate) row.orderDate = cleanRow.orderDate;
            if (!row.distributionChannel && cleanRow.distributionChannel) {
              row.distributionChannel = cleanRow.distributionChannel;
            }
            if (!row.salesman && cleanRow.salesman) row.salesman = cleanRow.salesman;
            if (!row.salesManager && cleanRow.salesManager) row.salesManager = cleanRow.salesManager;
            if (!row.originalQuantities) row.originalQuantities = {};
            if (!row.lineItemNos) row.lineItemNos = {};
            if (!row.plantCodes) row.plantCodes = {};
            if (!row.unitRates) row.unitRates = {};
            if (!row.rateUnits) row.rateUnits = {};
          }

          row.quantities[prodKey] = (row.quantities[prodKey] || 0) + effectiveQty;
          if (cleanRow.unitRate && cleanRow.unitRate > 0) {
            const rMap = row.unitRates ?? (row.unitRates = {});
            const uMap = row.rateUnits ?? (row.rateUnits = {});
            if (!rMap[prodKey]) {
              rMap[prodKey] = cleanRow.unitRate;
              uMap[prodKey] = cleanRow.rateUnit || 'BAG';
            }
          }
          if (cleanRow.lineItemNo?.trim()) {
            const itemMap = row.lineItemNos ?? (row.lineItemNos = {});
            if (!itemMap[prodKey]) {
              itemMap[prodKey] = cleanRow.lineItemNo.trim();
            }
          }
          const cleanPlant = normalizePlantCode(cleanRow.plantCode);
          if (cleanPlant) {
            const pMap = row.plantCodes ?? (row.plantCodes = {});
            if (!pMap[prodKey]) {
              pMap[prodKey] = cleanPlant;
            }
            row.plantCode = summarizeRowPlants(pMap, row.quantities, row.plantCode || cleanPlant) || undefined;
          }
          const origMap = row.originalQuantities ?? (row.originalQuantities = {});
          origMap[prodKey] = (origMap[prodKey] || 0) + availPendingQty;

          if (!prodMap.has(prodKey)) {
            prodMap.set(prodKey, {
              key: prodKey,
              materialCode: prodCodeVal,
              productDescription: prodDescVal,
            });
          }
        }
      }
    }

    if (!tokenMatchedAny) {
      unmatchedTokens.push(seqTokens[seqIdx]);
    }
  }

  if (orderedRows.length === 0 || prodMap.size === 0) {
    return null;
  }

  const effectiveDt = resolveEffectiveDemandDateTime(params.demandDateIso);
  const demandId = buildUniqueDemandId(params.archive, vehNo, effectiveDt.dateObj);
  const usedCodes = new Set(
    params.archive.map((r) => (r.colorCode || '').trim().toUpperCase()).filter(Boolean)
  );
  const { code: colorCode, nextCounter } = nextUnusedColorCode(usedCodes, params.colorCounter);

  const allRowsArePos = orderedRows.length > 0 && orderedRows.every((r) => r.channel === 'POS');
  const uniqueRowChannels = Array.from(
    new Set(orderedRows.map((r) => r.channel || 'STANDARD'))
  );
  const resolvedChannel: DispatchChannel =
    uniqueRowChannels.length === 1
      ? uniqueRowChannels[0]
      : planMode !== 'ALL' && planMode !== 'POS'
      ? planMode
      : allRowsArePos
      ? 'POS'
      : 'STANDARD';
  const resolvedPos = allRowsArePos
    ? cleanPosInput || orderedRows.find((r) => r.posCode)?.posCode || ''
    : '';

  const products = Array.from(prodMap.values());
  const { rows: annotatedRows, multiSoRowCount } = annotateMultiSalesOrders(
    orderedRows.map((r) => ({ ...r, demandId, colorCode }))
  );

  const rawMatrix: DemandMatrixData = {
    demandId,
    colorCode,
    vehicleNo: vehNo,
    route: routeFilter || 'ALL',
    dateTime: effectiveDt.isoString,
    isMultiDemand: false,
    planChannel: resolvedChannel,
    posCode: resolvedPos || undefined,
    products,
    rows: annotatedRows,
  };
  const matrix = enrichMatrixOrderMetadata(rawMatrix, params.cleanedData, params.archive);

  const overMap = computeOverOpenQtyMap(matrix, params.cleanedData, params.archive);

  const archiveRecords: ArchiveRecord[] = [];
  let idx = 0;
  for (const row of matrix.rows) {
    for (const prod of products) {
      const q = Number(row.quantities[prod.key]) || 0;
      if (q > 0) {
        idx += 1;
        const origQ = Number(row.originalQuantities?.[prod.key]) || q;
        const rowChan: DispatchChannel = row.channel || 'STANDARD';
        archiveRecords.push({
          id: `${demandId}_${idx}_${Math.random().toString(36).slice(2, 7)}`,
          demandId,
          dateTime: effectiveDt.isoString,
          vehicleNo: row.vehicleNo,
          route: row.route,
          agNo: row.agNo,
          drCode: row.drCode,
          salesOrder: row.salesOrder,
          partyName: row.partyName,
          materialCode: prod.materialCode,
          productDescription: prod.productDescription,
          lineItemNo: row.lineItemNos?.[prod.key],
          plantCode: row.plantCodes?.[prod.key] || row.plantCode,
          qty: q,
          status: 'Planned',
          sapObdNo: '',
          colorCode,
          channel: rowChan,
          posCode: rowChan === 'POS' ? row.posCode || undefined : undefined,
          isManual: row.isManual || false,
          orderDate: row.orderDate,
          distributionChannel: row.distributionChannel,
          originalPendingQty: origQ,
          unitRate: row.unitRates?.[prod.key],
          rateUnit: row.rateUnits?.[prod.key],
          salesman: row.salesman,
          salesManager: row.salesManager,
        });
      }
    }
  }

  return {
    matrix,
    archiveRecords,
    multiSoRowCount,
    overQtyCount: overMap.size,
    nextColorCounter: nextCounter,
    unmatchedTokens,
  };
}

export function createManualDemand(params: {
  payload: ManualDemandEntryPayload;
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  colorCounter: number;
  demandDateIso?: string;
}): {
  matrix: DemandMatrixData;
  archiveRecords: ArchiveRecord[];
  nextColorCounter: number;
} | null {
  const vehNo = params.payload.vehicleNo.trim().toUpperCase();
  const validItems = params.payload.items.filter(
    (it) => it.productCode.trim() && (Number(it.qty) || 0) > 0
  );
  if (!vehNo || validItems.length === 0) return null;

  const drVal = params.payload.drCode.trim().toUpperCase() || 'MANUAL';
  const agVal = extractDigits(params.payload.agNo.trim()) || params.payload.agNo.trim().toUpperCase();
  const soVal = params.payload.salesOrder.trim().toUpperCase() || 'MANUAL-ORD';
  const routeVal = params.payload.route.trim() || 'ALL';
  const channel: DispatchChannel = params.payload.channel || 'STANDARD';
  const posCode =
    channel === 'POS' ? params.payload.posCode.trim().toUpperCase() : '';

  const knownParty = lookupPartyMeta(drVal, agVal, params.cleanedData, params.archive);
  const partyVal =
    params.payload.partyName.trim() ||
    knownParty?.partyName ||
    (agVal ? `Agency ${agVal}` : drVal);

  const prodMap = new Map<string, ProductColumn>();
  const quantities: Record<string, number> = {};
  const lineItemNos: Record<string, string> = {};
  const plantCodes: Record<string, string> = {};
  const defaultOrderPlant = normalizePlantCode(params.payload.plantCode);
  const distChanVal =
    params.payload.distributionChannel?.trim() ||
    (channel === 'POS'
      ? 'POS'
      : channel === 'OPEN_MARKET'
      ? 'Open Market'
      : channel === 'SELF_PICKUP'
      ? 'Self Pickup'
      : 'Trade');

  for (const item of validItems) {
    const code = item.productCode.trim();
    const lookup = lookupProductDescription(code, params.cleanedData, params.archive);
    const canonicalCode = lookup.canonicalCode || code;
    const desc = item.productDescription.trim() || lookup.productDescription || canonicalCode;
    const prodKey = `${canonicalCode.toUpperCase()}||${desc.toUpperCase()}`;
    const qty = Math.max(0, Number(item.qty) || 0);
    if (qty <= 0) continue;

    if (!prodMap.has(prodKey)) {
      prodMap.set(prodKey, {
        key: prodKey,
        materialCode: canonicalCode,
        productDescription: desc,
      });
    }
    quantities[prodKey] = (quantities[prodKey] || 0) + qty;
    if (item.lineItemNo?.trim() && !lineItemNos[prodKey]) {
      lineItemNos[prodKey] = item.lineItemNo.trim();
    }
    const itemPlant = normalizePlantCode(item.plantCode || defaultOrderPlant);
    if (itemPlant && !plantCodes[prodKey]) {
      plantCodes[prodKey] = itemPlant;
    }
  }

  if (prodMap.size === 0) return null;

  const effectiveDt = resolveEffectiveDemandDateTime(params.demandDateIso);
  const todayIso = effectiveDt.dateIso;
  const demandId = buildUniqueDemandId(params.archive, vehNo, effectiveDt.dateObj);
  const usedCodes = new Set(
    params.archive.map((r) => (r.colorCode || '').trim().toUpperCase()).filter(Boolean)
  );
  const { code: colorCode, nextCounter } = nextUnusedColorCode(usedCodes, params.colorCounter);

  const products = Array.from(prodMap.values());
  const orderKey = `${drVal}||${soVal}||${channel}||${posCode}||MANUAL`;
  const rowPlantSummary = summarizeRowPlants(plantCodes, quantities, defaultOrderPlant);
  const row: DemandMatrixRow = {
    orderKey,
    seqIdx: 1,
    demandId,
    vehicleNo: vehNo,
    route: routeVal === 'ALL' ? '' : routeVal,
    agNo: agVal,
    drCode: drVal,
    salesOrder: soVal,
    partyName: partyVal,
    colorCode,
    quantities,
    lineItemNos: Object.keys(lineItemNos).length > 0 ? lineItemNos : undefined,
    plantCode: rowPlantSummary || undefined,
    plantCodes: Object.keys(plantCodes).length > 0 ? plantCodes : undefined,
    multiSoCount: 1,
    multiSoList: soVal ? [soVal] : [],
    channel,
    posCode: posCode || undefined,
    orderDate: todayIso,
    distributionChannel: distChanVal,
    isManual: true,
  };

  const rawMatrix: DemandMatrixData = {
    demandId,
    colorCode,
    vehicleNo: vehNo,
    route: routeVal,
    dateTime: effectiveDt.isoString,
    isMultiDemand: false,
    planChannel: channel,
    posCode: posCode || undefined,
    products,
    rows: [row],
  };
  const matrix = enrichMatrixOrderMetadata(rawMatrix, params.cleanedData, params.archive);
  const enrichedRow = matrix.rows[0] || row;

  const archiveRecords: ArchiveRecord[] = [];
  let idx = 0;
  for (const prod of products) {
    const q = Number(enrichedRow.quantities[prod.key]) || 0;
    if (q > 0) {
      idx += 1;
      archiveRecords.push({
        id: `${demandId}_man_${idx}_${Math.random().toString(36).slice(2, 7)}`,
        demandId,
        dateTime: effectiveDt.isoString,
        vehicleNo: vehNo,
        route: enrichedRow.route,
        agNo: enrichedRow.agNo,
        drCode: enrichedRow.drCode,
        salesOrder: enrichedRow.salesOrder,
        partyName: enrichedRow.partyName,
        materialCode: prod.materialCode,
        productDescription: prod.productDescription,
        lineItemNo: enrichedRow.lineItemNos?.[prod.key],
        plantCode: enrichedRow.plantCodes?.[prod.key] || enrichedRow.plantCode || defaultOrderPlant || undefined,
        qty: q,
        status: 'Planned',
        sapObdNo: '',
        colorCode,
        channel,
        posCode: posCode || undefined,
        orderDate: todayIso,
        distributionChannel: enrichedRow.distributionChannel || distChanVal,
        isManual: true,
      });
    }
  }

  return {
    matrix,
    archiveRecords,
    nextColorCounter: nextCounter,
  };
}

export function appendManualLinesToMatrix(params: {
  matrix: DemandMatrixData;
  payload: ManualDemandEntryPayload;
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
}): {
  updatedMatrix: DemandMatrixData;
  addedQty: number;
  addedProducts: number;
} | null {
  if (params.matrix.isMultiDemand) return null;
  const validItems = params.payload.items.filter(
    (it) => it.productCode.trim() && (Number(it.qty) || 0) > 0
  );
  if (validItems.length === 0) return null;

  const drVal = params.payload.drCode.trim().toUpperCase() || 'MANUAL';
  const agVal = extractDigits(params.payload.agNo.trim()) || params.payload.agNo.trim().toUpperCase();
  const soVal = params.payload.salesOrder.trim().toUpperCase() || 'MANUAL-ORD';
  const routeVal = params.payload.route.trim();
  const channel: DispatchChannel = params.payload.channel || 'STANDARD';
  const posCode =
    channel === 'POS' ? (params.payload.posCode || '').trim().toUpperCase() : '';

  const knownParty = lookupPartyMeta(drVal, agVal, params.cleanedData, params.archive);
  const partyVal =
    params.payload.partyName.trim() ||
    knownParty?.partyName ||
    (agVal ? `Agency ${agVal}` : drVal);

  const nextProducts = [...params.matrix.products];
  const prodMap = new Map<string, ProductColumn>(nextProducts.map((p) => [p.key, p]));
  const nextRows: DemandMatrixRow[] = params.matrix.rows.map((r) => ({
    ...r,
    quantities: { ...r.quantities },
    lineItemNos: r.lineItemNos ? { ...r.lineItemNos } : undefined,
    plantCodes: r.plantCodes ? { ...r.plantCodes } : undefined,
  }));

  const defaultOrderPlant = normalizePlantCode(params.payload.plantCode);
  const distChanVal =
    params.payload.distributionChannel?.trim() ||
    (channel === 'POS'
      ? 'POS'
      : channel === 'OPEN_MARKET'
      ? 'Open Market'
      : channel === 'SELF_PICKUP'
      ? 'Self Pickup'
      : 'Trade');

  const orderKey = `${drVal}||${soVal}||${channel}||${posCode}||MANUAL`;
  let targetRow = nextRows.find(
    (r) =>
      r.orderKey === orderKey ||
      (r.drCode.trim().toUpperCase() === drVal &&
        r.salesOrder.trim().toUpperCase() === soVal &&
        (r.channel || 'STANDARD') === channel &&
        (r.posCode || '').trim().toUpperCase() === posCode)
  );

  if (!targetRow) {
    targetRow = {
      orderKey,
      seqIdx: nextRows.length + 1,
      demandId: params.matrix.demandId,
      vehicleNo: params.matrix.vehicleNo,
      route: routeVal || (knownParty?.route ?? ''),
      agNo: agVal,
      drCode: drVal,
      salesOrder: soVal,
      partyName: partyVal,
      colorCode: params.matrix.colorCode,
      quantities: {},
      lineItemNos: {},
      plantCode: defaultOrderPlant || undefined,
      plantCodes: {},
      multiSoCount: 1,
      multiSoList: soVal ? [soVal] : [],
      channel,
      posCode: posCode || undefined,
      distributionChannel: distChanVal,
      isManual: true,
    };
    nextRows.push(targetRow);
  } else {
    targetRow.isManual = true;
    if (agVal && !targetRow.agNo) targetRow.agNo = agVal;
    if (partyVal && !targetRow.partyName) targetRow.partyName = partyVal;
    if (routeVal && !targetRow.route) targetRow.route = routeVal;
    if (params.payload.distributionChannel?.trim()) {
      targetRow.distributionChannel = params.payload.distributionChannel.trim();
    } else if (!targetRow.distributionChannel) {
      targetRow.distributionChannel = distChanVal;
    }
    if (defaultOrderPlant && !targetRow.plantCode) targetRow.plantCode = defaultOrderPlant;
    if (!targetRow.lineItemNos) targetRow.lineItemNos = {};
    if (!targetRow.plantCodes) targetRow.plantCodes = {};
  }

  let addedQty = 0;
  let addedProducts = 0;

  for (const item of validItems) {
    const code = item.productCode.trim();
    const lookup = lookupProductDescription(code, params.cleanedData, params.archive);
    const canonicalCode = lookup.canonicalCode || code;
    const desc = item.productDescription.trim() || lookup.productDescription || canonicalCode;
    const prodKey = `${canonicalCode.toUpperCase()}||${desc.toUpperCase()}`;
    const qty = Math.max(0, Number(item.qty) || 0);
    if (qty <= 0) continue;

    if (!prodMap.has(prodKey)) {
      const col: ProductColumn = {
        key: prodKey,
        materialCode: canonicalCode,
        productDescription: desc,
      };
      prodMap.set(prodKey, col);
      nextProducts.push(col);
      addedProducts += 1;
    }

    targetRow.quantities[prodKey] = (targetRow.quantities[prodKey] || 0) + qty;
    if (item.lineItemNo?.trim()) {
      const itemMap = targetRow.lineItemNos ?? (targetRow.lineItemNos = {});
      itemMap[prodKey] = item.lineItemNo.trim();
    }
    const itemPlant = normalizePlantCode(item.plantCode || defaultOrderPlant);
    if (itemPlant) {
      const plantMap = targetRow.plantCodes ?? (targetRow.plantCodes = {});
      plantMap[prodKey] = itemPlant;
      targetRow.plantCode =
        summarizeRowPlants(plantMap, targetRow.quantities, targetRow.plantCode || itemPlant) ||
        undefined;
    }
    addedQty += qty;
  }

  if (addedQty <= 0) return null;

  const distinctRoutes = new Set(nextRows.map((r) => r.route.trim()).filter(Boolean));
  const nextRoute =
    distinctRoutes.size === 1
      ? Array.from(distinctRoutes)[0]
      : distinctRoutes.size > 1
      ? 'MULTI'
      : params.matrix.route;

  const { rows: annotatedRows } = annotateMultiSalesOrders(nextRows);
  const allRowsArePos = annotatedRows.length > 0 && annotatedRows.every((r) => r.channel === 'POS');
  const nextPlanChannel: DispatchChannel = allRowsArePos
    ? 'POS'
    : params.matrix.planChannel === 'POS'
    ? 'STANDARD'
    : params.matrix.planChannel || channel;
  const nextHeaderPos = allRowsArePos
    ? params.matrix.posCode || posCode || annotatedRows.find((r) => r.posCode)?.posCode || undefined
    : undefined;

  const enriched = enrichMatrixOrderMetadata(
    {
      ...params.matrix,
      route: nextRoute,
      planChannel: nextPlanChannel,
      posCode: nextHeaderPos,
      products: nextProducts,
      rows: annotatedRows,
    },
    params.cleanedData,
    params.archive
  );

  return {
    updatedMatrix: enriched,
    addedQty,
    addedProducts,
  };
}

/**
 * Exact parity with VBA HighlightOverOpenQtyV16, enhanced for partial multi-demand accuracy.
 * Key format returned: `${rowIndex}::${prodKey}` -> { demandQty, openAvail }
 */
export function computeOverOpenQtyMap(
  matrix: DemandMatrixData | null,
  cleanedData: CleanedOrderRow[],
  archive: ArchiveRecord[] = []
): Map<string, OverQtyInfo> {
  const result = new Map<string, OverQtyInfo>();
  if (!matrix || matrix.rows.length === 0 || cleanedData.length === 0) return result;

  const dictOpen = new Map<string, number>();
  for (const row of cleanedData) {
    const dr = (row.drCode || '').trim().toUpperCase();
    const so = (row.salesOrder || '').trim().toUpperCase();
    const mat = (row.productCode || '').trim().toUpperCase();
    const desc = ((row.productDescription || '').trim() || mat).toUpperCase();
    const open = Number(row.openQuantity) || 0;

    if (dr && open > 0) {
      const k1 = `${dr}||${so}||${mat}||${desc}`;
      const k2 = `${dr}||${mat}||${desc}`;
      dictOpen.set(k1, (dictOpen.get(k1) || 0) + open);
      dictOpen.set(k2, (dictOpen.get(k2) || 0) + open);
    }
  }

  // For single-demand view, subtract active (non-deducted) qty already committed in OTHER demands
  const otherPlanned =
    !matrix.isMultiDemand && archive.length > 0
      ? buildPlannedQtyMap(archive, matrix.demandId)
      : new Map<string, number>();

  // If this single demand was already deducted from Cleaned_Data, add back its own deducted qty
  // so editing its current qty compares against its true available ceiling.
  const selfDeducted = new Map<string, number>();
  if (!matrix.isMultiDemand && archive.length > 0) {
    const curId = matrix.demandId.trim().toUpperCase();
    for (const rec of archive) {
      if (rec.demandId.trim().toUpperCase() === curId && isArchiveDeducted(rec)) {
        const k = buildOrderPlanKey(
          rec.drCode,
          rec.salesOrder,
          rec.materialCode,
          rec.agNo,
          rec.posCode || '',
          rec.partyName
        );
        if (k) {
          selfDeducted.set(k, (selfDeducted.get(k) || 0) + (Number(rec.qty) || 0));
        }
      }
    }
  }

  const deductedDemandIds = new Set<string>();
  if (matrix.isMultiDemand && archive.length > 0) {
    for (const rec of archive) {
      if (isArchiveDeducted(rec) && rec.demandId) {
        deductedDemandIds.add(rec.demandId.trim().toUpperCase());
      }
    }
  }

  matrix.rows.forEach((row, rIdx) => {
    if (
      matrix.isMultiDemand &&
      row.demandId &&
      deductedDemandIds.has(row.demandId.trim().toUpperCase())
    ) {
      return;
    }
    const dr = (row.drCode || '').trim().toUpperCase();
    const so = (row.salesOrder || '').trim().toUpperCase();
    for (const prod of matrix.products) {
      const curQty = Number(row.quantities[prod.key]) || 0;
      if (curQty > 0) {
        const mat = prod.materialCode.trim().toUpperCase();
        const desc = prod.productDescription.trim().toUpperCase();
        const k1 = `${dr}||${so}||${mat}||${desc}`;
        const k2 = `${dr}||${mat}||${desc}`;
        const planKey = buildOrderPlanKey(
          dr,
          so,
          mat,
          row.agNo,
          row.posCode || '',
          row.partyName
        );

        const hasOpenOrderMatch = dictOpen.has(k1) || dictOpen.has(k2);
        if (row.isManual && !hasOpenOrderMatch) {
          continue;
        }

        const rawOpen = dictOpen.has(k1)
          ? dictOpen.get(k1)!
          : dictOpen.has(k2)
          ? dictOpen.get(k2)!
          : 0;
        const alreadyCommittedElsewhere = otherPlanned.get(planKey) || 0;
        const ownDeductedBack = selfDeducted.get(planKey) || 0;
        const openAvail = Math.max(0, rawOpen + ownDeductedBack - alreadyCommittedElsewhere);

        if (curQty > openAvail) {
          result.set(`${rIdx}::${prod.key}`, { demandQty: curQty, openAvail });
        }
      }
    }
  });

  return result;
}

export function buildDemandMatrixFromArchiveIds(
  archive: ArchiveRecord[],
  targetDemandIds: string[],
  labelOverride?: { vehicleNo?: string; demandId?: string; colorCode?: string }
): DemandMatrixData | null {
  const idSet = new Set(targetDemandIds.map((id) => id.trim().toUpperCase()));
  const filtered = archive.filter((r) => idSet.has(r.demandId.trim().toUpperCase()));
  if (filtered.length === 0) return null;

  const isMulti = targetDemandIds.length > 1;
  const rowMap = new Map<string, DemandMatrixRow>();
  const orderedRows: DemandMatrixRow[] = [];
  const prodMap = new Map<string, ProductColumn>();
  const vehSet = new Set<string>();
  let routeDisp = '';
  let dtSaved = filtered[filtered.length - 1].dateTime;
  let headerColorCode = '';
  let headerChannel: DispatchChannel | undefined;
  let headerPos = '';

  for (const rec of filtered) {
    if (rec.dateTime) dtSaved = rec.dateTime;
    const vNo = (rec.vehicleNo || '').trim().toUpperCase();
    if (vNo) vehSet.add(vNo);
    const rt = (rec.route || '').trim();
    if (!routeDisp && rt) {
      routeDisp = rt;
    } else if (routeDisp && rt && routeDisp.toUpperCase() !== rt.toUpperCase()) {
      routeDisp = 'MULTI';
    }
    if (!headerColorCode && rec.colorCode) {
      headerColorCode = rec.colorCode.trim().toUpperCase();
    }
    if (!headerChannel && rec.channel) {
      headerChannel = rec.channel;
    }
    if (!headerPos && rec.posCode) {
      headerPos = rec.posCode.trim().toUpperCase();
    }

    const mCode = (rec.materialCode || '').trim();
    const mDesc = (rec.productDescription || '').trim() || mCode;
    const pKey = `${mCode.toUpperCase()}||${mDesc.toUpperCase()}`;
    const rChan = rec.channel || 'STANDARD';
    const rPos = rChan === 'POS' ? (rec.posCode || '').trim().toUpperCase() : '';
    const rDistCh = (rec.distributionChannel || '').trim().toUpperCase();
    const rDr = (rec.drCode || '').trim().toUpperCase();
    const rSo = (rec.salesOrder || '').trim().toUpperCase();
    const rAg = (rec.agNo || '').trim().toUpperCase();
    const rParty = (rec.partyName || '').trim().toUpperCase();
    const rowDiscriminator =
      !rDr && !rSo && !rAg && !rParty ? rec.id : `${rDr}||${rSo}||${rAg}||${rParty}`;
    const oKey = isMulti
      ? `${rec.demandId}||${vNo}||${rt}||${rowDiscriminator}||${rChan}||${rPos}||${rDistCh}`
      : `${rowDiscriminator}||${rChan}||${rPos}||${rDistCh}`;

    let row = rowMap.get(oKey);
    if (!row) {
      row = {
        orderKey: oKey,
        seqIdx: orderedRows.length + 1,
        demandId: rec.demandId,
        vehicleNo: vNo,
        route: rt,
        agNo: rec.agNo,
        drCode: rec.drCode,
        salesOrder: rec.salesOrder,
        partyName: rec.partyName,
        colorCode: rec.colorCode,
        quantities: {},
        lineItemNos: {},
        plantCodes: {},
        unitRates: {},
        rateUnits: {},
        originalQuantities: {},
        multiSoCount: 1,
        multiSoList: rec.salesOrder ? [rec.salesOrder] : [],
        channel: rec.channel,
        posCode: rPos || undefined,
        isManual: rec.isManual,
        orderDate: rec.orderDate,
        distributionChannel: rec.distributionChannel,
        plantCode: normalizePlantCode(rec.plantCode) || undefined,
        salesman: rec.salesman,
        salesManager: rec.salesManager,
      };
      rowMap.set(oKey, row);
      orderedRows.push(row);
    } else {
      if (!row.orderDate && rec.orderDate) row.orderDate = rec.orderDate;
      if (!row.distributionChannel && rec.distributionChannel) {
        row.distributionChannel = rec.distributionChannel;
      }
      if (!row.salesman && rec.salesman) row.salesman = rec.salesman;
      if (!row.salesManager && rec.salesManager) row.salesManager = rec.salesManager;
      if (!row.originalQuantities) row.originalQuantities = {};
      if (!row.lineItemNos) row.lineItemNos = {};
      if (!row.plantCodes) row.plantCodes = {};
      if (!row.unitRates) row.unitRates = {};
      if (!row.rateUnits) row.rateUnits = {};
    }

    row.quantities[pKey] = (row.quantities[pKey] || 0) + (Number(rec.qty) || 0);
    if (rec.unitRate && rec.unitRate > 0) {
      const rMap = row.unitRates ?? (row.unitRates = {});
      const uMap = row.rateUnits ?? (row.rateUnits = {});
      if (!rMap[pKey]) {
        rMap[pKey] = rec.unitRate;
        uMap[pKey] = rec.rateUnit || 'BAG';
      }
    }
    if (rec.lineItemNo?.trim()) {
      const itemMap = row.lineItemNos ?? (row.lineItemNos = {});
      if (!itemMap[pKey]) {
        itemMap[pKey] = rec.lineItemNo.trim();
      }
    }
    const recPlant = normalizePlantCode(rec.plantCode);
    if (recPlant) {
      const pMap = row.plantCodes ?? (row.plantCodes = {});
      if (!pMap[pKey]) {
        pMap[pKey] = recPlant;
      }
      row.plantCode = summarizeRowPlants(pMap, row.quantities, row.plantCode || recPlant) || undefined;
    }
    const recOrig =
      rec.originalPendingQty !== undefined && Number(rec.originalPendingQty) > 0
        ? Number(rec.originalPendingQty)
        : Number(rec.qty) || 0;
    const origMap = row.originalQuantities ?? (row.originalQuantities = {});
    origMap[pKey] = (origMap[pKey] || 0) + recOrig;
    if (!prodMap.has(pKey)) {
      prodMap.set(pKey, {
        key: pKey,
        materialCode: mCode,
        productDescription: mDesc,
      });
    }
  }

  const { rows: annotatedRows } = annotateMultiSalesOrders(orderedRows);
  const vehList = Array.from(vehSet);
  const vehDisp = labelOverride?.vehicleNo || (vehList.length > 0 ? vehList.join(', ') : 'ALL');
  const allPosRows = annotatedRows.length > 0 && annotatedRows.every((r) => r.channel === 'POS');
  const distinctChannels = Array.from(new Set(annotatedRows.map((r) => r.channel || 'STANDARD')));
  const resolvedHeaderChannel: DispatchChannel =
    distinctChannels.length === 1
      ? distinctChannels[0]
      : allPosRows
      ? 'POS'
      : headerChannel && headerChannel !== 'POS'
      ? headerChannel
      : 'STANDARD';
  const resolvedHeaderPos = allPosRows
    ? headerPos || annotatedRows.find((r) => r.posCode)?.posCode || undefined
    : undefined;

  return enrichMatrixOrderMetadata(
    {
      demandId:
        labelOverride?.demandId ||
        (isMulti ? `ALL_${targetDemandIds.length}_DEMANDS` : targetDemandIds[0]),
      colorCode:
        labelOverride?.colorCode || (isMulti ? 'CLR-ALL' : headerColorCode || 'CLR-001'),
      vehicleNo: vehDisp,
      route: routeDisp || 'ALL',
      dateTime: dtSaved,
      isMultiDemand: isMulti,
      planChannel: resolvedHeaderChannel,
      posCode: resolvedHeaderPos,
      products: Array.from(prodMap.values()),
      rows: annotatedRows,
    },
    [],
    filtered
  );
}

function demandStatusPriority(status?: string): number {
  const s = (status || '').trim().toUpperCase();
  if (s === 'SAP PUNCHED (DEDUCTED)') return 5;
  if (s === 'SAP PUNCHED') return 4;
  if (s === 'DEDUCTED') return 3;
  if (s === 'SAP PUNCH READY') return 2;
  if (s === 'PLANNED') return 1;
  return s ? 1 : 0;
}

export function pickHigherDemandStatus(current: string, incoming?: string): string {
  const next = (incoming || '').trim();
  if (!next) return current;
  return demandStatusPriority(next) >= demandStatusPriority(current) ? next : current;
}

export function getDistinctDemandSummaries(archive: ArchiveRecord[]): DemandSummaryItem[] {
  const order: string[] = [];
  const map = new Map<string, DemandSummaryItem>();

  for (const rec of archive) {
    const did = (rec.demandId || '').trim();
    if (!did) continue;
    const existing = map.get(did);
    if (!existing) {
      order.push(did);
      map.set(did, {
        demandId: did,
        vehicleNo: (rec.vehicleNo || '').trim().toUpperCase(),
        route: (rec.route || '').trim(),
        dateTime: rec.dateTime,
        colorCode: (rec.colorCode || '').trim().toUpperCase(),
        totalQty: Number(rec.qty) || 0,
        rowCount: 1,
        status: rec.status || 'Planned',
        sapObdNo: rec.sapObdNo || '',
        planChannel: rec.channel,
        posCode: rec.posCode,
        pendingBatchId: rec.pendingBatchId,
        pendingBatchSeq: rec.pendingBatchSeq,
        pendingBatchLabel: rec.pendingBatchLabel,
      });
    } else {
      existing.totalQty += Number(rec.qty) || 0;
      existing.rowCount += 1;
      if (rec.route && existing.route && existing.route !== rec.route && existing.route !== 'MULTI') {
        existing.route = 'MULTI';
      } else if (rec.route && !existing.route) {
        existing.route = rec.route;
      }
      if (rec.sapObdNo) {
        const merged = Array.from(
          new Set([
            ...String(existing.sapObdNo || '')
              .split(/[,;\s]+/)
              .map((s) => s.trim().toUpperCase())
              .filter(Boolean),
            ...String(rec.sapObdNo || '')
              .split(/[,;\s]+/)
              .map((s) => s.trim().toUpperCase())
              .filter(Boolean),
          ])
        ).join(', ');
        existing.sapObdNo = merged;
      }
      if (rec.status) existing.status = pickHigherDemandStatus(existing.status, rec.status);
      if (!existing.planChannel && rec.channel) existing.planChannel = rec.channel;
      if (!existing.posCode && rec.posCode) existing.posCode = rec.posCode;
      if (!existing.pendingBatchId && rec.pendingBatchId) {
        existing.pendingBatchId = rec.pendingBatchId;
        existing.pendingBatchSeq = rec.pendingBatchSeq;
        existing.pendingBatchLabel = rec.pendingBatchLabel;
      }
    }
  }

  return order.map((id) => map.get(id)!);
}

export const UNBATCHED_ARCHIVE_KEY = '__UNBATCHED__';

export function buildArchiveBatchBreakdown(
  archive: ArchiveRecord[],
  pendingBatches: PendingUploadBatch[] = [],
  defaultBagWeightKg = 50
): ArchiveBatchBreakdownSummary {
  const bagFallbackKg = defaultBagWeightKg > 0 ? defaultBagWeightKg : 50;
  const batchById = new Map<string, PendingUploadBatch>();
  for (const b of pendingBatches) {
    if (b.batchId) batchById.set(b.batchId, b);
  }

  interface BucketAcc {
    batchId: string;
    batchSeq: number;
    label: string;
    fileName: string;
    uploadedAtIso: string;
    source: 'MANUAL' | 'WATCH' | 'UNBATCHED';
    pendingFileBags: number;
    demandIds: Set<string>;
    archivedBags: number;
    archivedKg: number;
    punchedBags: number;
    unpunchedBags: number;
  }

  const buckets = new Map<string, BucketAcc>();

  const ensureBucket = (
    batchId: string,
    seqHint?: number,
    labelHint?: string
  ): BucketAcc => {
    const existing = buckets.get(batchId);
    if (existing) return existing;

    if (batchId === UNBATCHED_ARCHIVE_KEY) {
      const acc: BucketAcc = {
        batchId: UNBATCHED_ARCHIVE_KEY,
        batchSeq: 0,
        label: 'Earlier / Manual (No Upload Batch)',
        fileName: 'Pre-Batch / Manual Entry',
        uploadedAtIso: '',
        source: 'UNBATCHED',
        pendingFileBags: 0,
        demandIds: new Set<string>(),
        archivedBags: 0,
        archivedKg: 0,
        punchedBags: 0,
        unpunchedBags: 0,
      };
      buckets.set(batchId, acc);
      return acc;
    }

    const registered = batchById.get(batchId);
    const seq = registered?.batchSeq ?? seqHint ?? 0;
    const fileName = registered?.fileName || labelHint || batchId;
    const label = registered
      ? `Upload #${registered.batchSeq}`
      : seq > 0
      ? `Upload #${seq}`
      : labelHint || 'Pending Upload';

    const acc: BucketAcc = {
      batchId,
      batchSeq: seq,
      label,
      fileName,
      uploadedAtIso: registered?.uploadedAtIso || '',
      source: registered?.source || 'MANUAL',
      pendingFileBags: registered?.pendingTotalBags || 0,
      demandIds: new Set<string>(),
      archivedBags: 0,
      archivedKg: 0,
      punchedBags: 0,
      unpunchedBags: 0,
    };
    buckets.set(batchId, acc);
    return acc;
  };

  for (const rec of archive) {
    const bId = (rec.pendingBatchId || '').trim() || UNBATCHED_ARCHIVE_KEY;
    const acc = ensureBucket(bId, rec.pendingBatchSeq, rec.pendingBatchLabel);
    const qty = Math.max(0, Number(rec.qty) || 0);
    const did = (rec.demandId || '').trim().toUpperCase();
    if (did) acc.demandIds.add(did);
    acc.archivedBags += qty;
    acc.archivedKg += qty * parseUnitWeightKg(rec.productDescription || '', bagFallbackKg).kg;

    const st = (rec.status || '').toLowerCase();
    const isPunched = st.includes('punched') || Boolean((rec.sapObdNo || '').trim());
    if (isPunched) {
      acc.punchedBags += qty;
    } else {
      acc.unpunchedBags += qty;
    }
  }

  // Also include any registered pending upload batch that has 0 archived qty yet
  // only if at least one batch exists so operator sees Upload #1 -> 3,000, Upload #2 -> 0
  for (const b of pendingBatches) {
    if (!buckets.has(b.batchId)) {
      ensureBucket(b.batchId, b.batchSeq, b.fileName);
    }
  }

  const items: ArchiveBatchBreakdownItem[] = Array.from(buckets.values())
    .sort((a, b) => {
      if (a.batchId === UNBATCHED_ARCHIVE_KEY && b.batchId !== UNBATCHED_ARCHIVE_KEY) return -1;
      if (b.batchId === UNBATCHED_ARCHIVE_KEY && a.batchId !== UNBATCHED_ARCHIVE_KEY) return 1;
      return a.batchSeq - b.batchSeq;
    })
    .map((b) => ({
      batchId: b.batchId,
      batchSeq: b.batchSeq,
      label: b.label,
      fileName: b.fileName,
      uploadedAtIso: b.uploadedAtIso,
      source: b.source,
      pendingFileBags: b.pendingFileBags,
      demandsCount: b.demandIds.size,
      archivedBags: b.archivedBags,
      archivedMt: b.archivedKg / 1000,
      punchedBags: b.punchedBags,
      unpunchedBags: b.unpunchedBags,
    }));

  let totalDemandsCount = 0;
  let totalArchivedBags = 0;
  let totalArchivedMt = 0;
  let totalPunchedBags = 0;
  let totalUnpunchedBags = 0;
  for (const it of items) {
    totalDemandsCount += it.demandsCount;
    totalArchivedBags += it.archivedBags;
    totalArchivedMt += it.archivedMt;
    totalPunchedBags += it.punchedBags;
    totalUnpunchedBags += it.unpunchedBags;
  }

  return {
    items,
    totalDemandsCount,
    totalArchivedBags,
    totalArchivedMt,
    totalPunchedBags,
    totalUnpunchedBags,
  };
}

export function buildAllIndividualMatrices(archive: ArchiveRecord[]): DemandMatrixData[] {
  const order: string[] = [];
  const grouped = new Map<string, ArchiveRecord[]>();
  for (const rec of archive) {
    const key = (rec.demandId || '').trim().toUpperCase();
    if (!key) continue;
    let bucket = grouped.get(key);
    if (!bucket) {
      bucket = [];
      grouped.set(key, bucket);
      order.push(key);
    }
    bucket.push(rec);
  }

  const blocks: DemandMatrixData[] = [];
  for (const idUp of order) {
    const bucket = grouped.get(idUp);
    if (!bucket || bucket.length === 0) continue;
    const mat = buildDemandMatrixFromArchiveIds(bucket, [bucket[0].demandId]);
    if (mat) blocks.push(mat);
  }
  return blocks;
}

export function buildAllMergedMatrix(archive: ArchiveRecord[]): DemandMatrixData | null {
  const summaries = getDistinctDemandSummaries(archive);
  if (summaries.length === 0) return null;
  return buildDemandMatrixFromArchiveIds(
    archive,
    summaries.map((s) => s.demandId),
    {
      demandId: `ALL_${summaries.length}_DEMANDS`,
      colorCode: 'CLR-ALL',
    }
  );
}

export function buildSapPunchList(rawMatrix: DemandMatrixData | null): SapPunchLine[] {
  if (!rawMatrix) return [];
  const matrix = enrichMatrixOrderMetadata(rawMatrix);
  const lines: SapPunchLine[] = [];
  let sr = 0;

  for (const row of matrix.rows) {
    for (const prod of matrix.products) {
      const qty = Number(row.quantities[prod.key]) || 0;
      if (qty > 0) {
        sr += 1;
        const effChan =
          row.channel || (matrix.planChannel && matrix.planChannel !== 'POS' ? matrix.planChannel : 'STANDARD');
        lines.push({
          sr,
          vehicleNo: row.vehicleNo || matrix.vehicleNo,
          route: row.route,
          agNo: row.agNo,
          drCode: row.drCode,
          salesOrder: row.salesOrder,
          lineItemNo: row.lineItemNos?.[prod.key],
          distributionChannel: row.distributionChannel,
          plantCode: row.plantCodes?.[prod.key] || row.plantCode,
          materialCode: prod.materialCode,
          productDescription: prod.productDescription,
          dispatchQty: qty,
          channel: effChan,
          posCode: effChan === 'POS' ? row.posCode : undefined,
        });
      }
    }
  }

  return lines;
}

const UNIT_WEIGHT_CACHE = new Map<string, { kg: number; detected: boolean }>();

export function parseUnitWeightKg(
  productDescription: string,
  fallbackKg = 50
): { kg: number; detected: boolean } {
  const safeFallback = Number(fallbackKg) > 0 ? Number(fallbackKg) : 50;
  const text = (productDescription || '').toUpperCase();
  const cacheKey = `${text}||${safeFallback}`;
  const cached = UNIT_WEIGHT_CACHE.get(cacheKey);
  if (cached) return cached;

  let res: { kg: number; detected: boolean } = { kg: safeFallback, detected: false };
  // Match common pack sizes like 50KG, 25 KG, 40.5 KGS, 500GM, 500G, 1000ML, 20LTR, 1L, 1QTL
  const match = text.match(
    /(?:^|[\s\-_/(*x])(\d+(?:\.\d+)?)\s*(KGS?|GMS?|GRAMS?|G|ML|LTRS?|LITRES?|L|MT|TONS?|QTLS?|QUINTAL)(?=$|[\s\-_/,)x*])/i
  );
  if (match) {
    const val = parseFloat(match[1]);
    const unit = match[2].toUpperCase();
    if (!Number.isNaN(val) && val > 0) {
      if (unit.startsWith('KG')) res = { kg: val, detected: true };
      else if (unit === 'G' || unit.startsWith('GM') || unit.startsWith('GRAM')) {
        res = { kg: val / 1000, detected: true };
      } else if (unit === 'ML') res = { kg: val / 1000, detected: true };
      else if (unit === 'L' || unit.startsWith('LT') || unit.startsWith('LIT')) {
        res = { kg: val, detected: true };
      } else if (unit === 'MT' || unit.startsWith('TON')) {
        res = { kg: val * 1000, detected: true };
      } else if (unit.startsWith('QTL') || unit.startsWith('QUINTAL')) {
        res = { kg: val * 100, detected: true };
      }
    }
  }
  if (UNIT_WEIGHT_CACHE.size > 2500) UNIT_WEIGHT_CACHE.clear();
  UNIT_WEIGHT_CACHE.set(cacheKey, res);
  return res;
}

export function computeMatrixWeightSummary(
  matrix: DemandMatrixData | null,
  defaultBagWeightKg = 50,
  capacityMt = 0
): MatrixWeightSummary {
  if (!matrix) {
    return {
      totalBags: 0,
      totalKg: 0,
      totalMt: 0,
      capacityMt,
      isOverloaded: false,
      overloadMt: 0,
      utilizationPct: 0,
      detectedProductCount: 0,
      fallbackProductCount: 0,
    };
  }

  let totalBags = 0;
  let totalKg = 0;
  let detectedProductCount = 0;
  let fallbackProductCount = 0;

  const prodWeights = matrix.products.map((p) => {
    const parsed = parseUnitWeightKg(p.productDescription, defaultBagWeightKg);
    if (parsed.detected) detectedProductCount += 1;
    else fallbackProductCount += 1;
    return { key: p.key, kg: parsed.kg };
  });

  for (const row of matrix.rows) {
    for (const pw of prodWeights) {
      const q = Number(row.quantities[pw.key]) || 0;
      if (q > 0) {
        totalBags += q;
        totalKg += q * pw.kg;
      }
    }
  }

  const totalMt = Math.round((totalKg / 1000) * 1000) / 1000;
  const safeCap = Number(capacityMt) > 0 ? Number(capacityMt) : 0;
  const isOverloaded = safeCap > 0 && totalMt > safeCap;
  const overloadMt = isOverloaded ? Math.round((totalMt - safeCap) * 1000) / 1000 : 0;
  const utilizationPct = safeCap > 0 ? Math.round((totalMt / safeCap) * 100) : 0;

  return {
    totalBags,
    totalKg: Math.round(totalKg * 100) / 100,
    totalMt,
    capacityMt: safeCap,
    isOverloaded,
    overloadMt,
    utilizationPct,
    detectedProductCount,
    fallbackProductCount,
  };
}

export function buildProductTally(
  archive: ArchiveRecord[],
  defaultBagWeightKg = 50
): ProductTallyRow[] {
  const map = new Map<
    string,
    {
      materialCode: string;
      productDescription: string;
      unitWeightKg: number;
      weightDetected: boolean;
      totalQty: number;
      vehMap: Map<string, number>;
    }
  >();

  for (const rec of archive) {
    const qty = Number(rec.qty) || 0;
    if (qty <= 0) continue;
    const matCode = (rec.materialCode || '').trim();
    const desc = (rec.productDescription || '').trim() || matCode;
    const key = `${matCode.toUpperCase()}||${desc.toUpperCase()}`;
    const vehNo = (rec.vehicleNo || 'UNASSIGNED').trim().toUpperCase();

    let entry = map.get(key);
    if (!entry) {
      const parsed = parseUnitWeightKg(desc, defaultBagWeightKg);
      entry = {
        materialCode: matCode,
        productDescription: desc,
        unitWeightKg: parsed.kg,
        weightDetected: parsed.detected,
        totalQty: 0,
        vehMap: new Map(),
      };
      map.set(key, entry);
    }
    entry.totalQty += qty;
    entry.vehMap.set(vehNo, (entry.vehMap.get(vehNo) || 0) + qty);
  }

  const list = Array.from(map.values()).sort((a, b) => b.totalQty - a.totalQty);
  return list.map((item, idx) => {
    const totalMt = Math.round(((item.totalQty * item.unitWeightKg) / 1000) * 1000) / 1000;
    const vehicleBreakdown = Array.from(item.vehMap.entries())
      .map(([vehicleNo, qty]) => ({ vehicleNo, qty }))
      .sort((a, b) => b.qty - a.qty);
    return {
      sr: idx + 1,
      materialCode: item.materialCode,
      productDescription: item.productDescription,
      unitWeightKg: item.unitWeightKg,
      weightDetected: item.weightDetected,
      totalQty: item.totalQty,
      totalMt,
      vehicleCount: vehicleBreakdown.length,
      vehicleBreakdown,
    };
  });
}

export function buildDailyVehicleSummary(
  archive: ArchiveRecord[],
  defaultBagWeightKg = 50
): VehicleSummaryRow[] {
  const map = new Map<
    string,
    {
      demands: Set<string>;
      routes: Set<string>;
      colors: Set<string>;
      totalQty: number;
      totalKg: number;
      status: string;
      sapObdNo: string;
    }
  >();

  for (const rec of archive) {
    const vNo = (rec.vehicleNo || '').trim().toUpperCase();
    if (!vNo) continue;
    let entry = map.get(vNo);
    if (!entry) {
      entry = {
        demands: new Set(),
        routes: new Set(),
        colors: new Set(),
        totalQty: 0,
        totalKg: 0,
        status: rec.status || 'Planned',
        sapObdNo: rec.sapObdNo || '',
      };
      map.set(vNo, entry);
    }
    if (rec.demandId) entry.demands.add(rec.demandId);
    if (rec.route) entry.routes.add(rec.route);
    if (rec.colorCode) entry.colors.add(rec.colorCode);
    const q = Number(rec.qty) || 0;
    entry.totalQty += q;
    const { kg } = parseUnitWeightKg(rec.productDescription || rec.materialCode, defaultBagWeightKg);
    entry.totalKg += q * kg;
    if (rec.status) entry.status = pickHigherDemandStatus(entry.status, rec.status);
    if (rec.sapObdNo) {
      const merged = Array.from(
        new Set([
          ...String(entry.sapObdNo || '')
            .split(/[,;\s]+/)
            .map((s) => s.trim().toUpperCase())
            .filter(Boolean),
          ...String(rec.sapObdNo || '')
            .split(/[,;\s]+/)
            .map((s) => s.trim().toUpperCase())
            .filter(Boolean),
        ])
      ).join(', ');
      entry.sapObdNo = merged;
    }
  }

  const rows: VehicleSummaryRow[] = [];
  let sr = 0;
  map.forEach((info, vehicleNo) => {
    sr += 1;
    rows.push({
      sr,
      vehicleNo,
      colorCodes: Array.from(info.colors),
      demandsCount: info.demands.size,
      routes: info.routes.size > 0 ? Array.from(info.routes) : ['ALL'],
      totalQty: info.totalQty,
      totalMt: Math.round((info.totalKg / 1000) * 1000) / 1000,
      status: info.status,
      sapObdNo: info.sapObdNo,
    });
  });

  return rows;
}

export function buildRemainingOpenBalance(
  cleanedData: CleanedOrderRow[],
  archive: ArchiveRecord[]
): RemainingBalanceRow[] {
  const cleanOpen = new Map<string, number>();
  const cleanMeta = new Map<
    string,
    {
      route: string;
      drCode: string;
      salesOrder: string;
      partyName: string;
      materialCode: string;
      productDescription: string;
    }
  >();

  for (const row of cleanedData) {
    const dr = (row.drCode || '').trim().toUpperCase();
    const so = (row.salesOrder || '').trim().toUpperCase();
    const mat = (row.productCode || '').trim().toUpperCase();
    const open = Number(row.openQuantity) || 0;
    const k = buildOrderPlanKey(
      dr,
      so,
      mat,
      row.agency,
      row.posCode || '',
      row.partyName
    );

    if (k) {
      cleanOpen.set(k, (cleanOpen.get(k) || 0) + open);
      if (!cleanMeta.has(k)) {
        cleanMeta.set(k, {
          route: (row.route || '').trim(),
          drCode: dr,
          salesOrder: so,
          partyName: (row.partyName || '').trim(),
          materialCode: (row.productCode || '').trim(),
          productDescription: (row.productDescription || '').trim(),
        });
      }
    }
  }

  const archPlan = buildPlannedQtyMap(archive);

  const rows: RemainingBalanceRow[] = [];
  let sr = 0;
  cleanMeta.forEach((meta, key) => {
    const openVal = cleanOpen.get(key) || 0;
    const planVal = archPlan.get(key) || 0;
    if (openVal > 0 || planVal > 0) {
      sr += 1;
      const remVal = openVal - planVal;
      const alert: RemainingBalanceRow['alert'] =
        remVal < 0
          ? 'OVER PLANNED!'
          : remVal === 0 && planVal > 0
          ? 'FULLY PLANNED'
          : 'BALANCE AVAILABLE';
      rows.push({
        sr,
        route: meta.route,
        drCode: meta.drCode,
        salesOrder: meta.salesOrder,
        partyName: meta.partyName,
        materialCode: meta.materialCode,
        productDescription: meta.productDescription,
        sapOpenQty: openVal,
        archivedPlannedQty: planVal,
        remainingBalance: remVal,
        alert,
      });
    }
  });

  return rows;
}

export function adjustCleanedAgainstArchive(
  cleanedData: CleanedOrderRow[],
  archive: ArchiveRecord[]
): { updated: CleanedOrderRow[]; updatedArchive: ArchiveRecord[]; adjustedCount: number } {
  const dictPlan = buildPlannedQtyMap(archive);
  if (dictPlan.size === 0) {
    return { updated: cleanedData, updatedArchive: archive, adjustedCount: 0 };
  }

  let adjustedCount = 0;
  const updated = cleanedData.map((row) => {
    const curOpen = Number(row.openQuantity) || 0;
    if (curOpen <= 0) return row;

    const k = buildOrderPlanKey(
      row.drCode,
      row.salesOrder,
      row.productCode,
      row.agency,
      row.posCode || '',
      row.partyName
    );
    const planRem = k ? dictPlan.get(k) || 0 : 0;
    if (k && planRem > 0) {
      const deductAmt = Math.min(planRem, curOpen);
      const newOpen = curOpen - deductAmt;
      dictPlan.set(k, planRem - deductAmt);
      adjustedCount += 1;
      return { ...row, openQuantity: newOpen };
    }
    return row;
  });

  // Mark those adjusted archive rows as deducted so they are never subtracted a second time
  const updatedArchive = archive.map((rec) =>
    isArchiveDeducted(rec)
      ? rec
      : {
          ...rec,
          deducted: true,
          status:
            (rec.status || '').trim() === 'SAP Punched' ? 'SAP Punched (Deducted)' : 'DEDUCTED',
        }
  );

  return { updated, updatedArchive, adjustedCount };
}

export function deductArchivedFromCleaned(
  cleanedData: CleanedOrderRow[],
  archive: ArchiveRecord[]
): {
  updatedCleaned: CleanedOrderRow[];
  updatedArchive: ArchiveRecord[];
  adjustedCount: number;
  hadNewToDeduct: boolean;
} {
  const dictArch = buildPlannedQtyMap(archive);

  if (dictArch.size === 0) {
    return {
      updatedCleaned: cleanedData,
      updatedArchive: archive,
      adjustedCount: 0,
      hadNewToDeduct: false,
    };
  }

  let adjustedCount = 0;
  const updatedCleaned = cleanedData.map((row) => {
    const curOpen = Number(row.openQuantity) || 0;
    if (curOpen <= 0) return row;
    const k = buildOrderPlanKey(
      row.drCode,
      row.salesOrder,
      row.productCode,
      row.agency,
      row.posCode || '',
      row.partyName
    );
    const deductVal = k ? dictArch.get(k) || 0 : 0;
    if (k && deductVal > 0) {
      const newOpen = Math.max(0, curOpen - deductVal);
      dictArch.set(k, deductVal - (curOpen - newOpen));
      adjustedCount += 1;
      return { ...row, openQuantity: newOpen };
    }
    return row;
  });

  const updatedArchive = archive.map((rec) =>
    !isArchiveDeducted(rec)
      ? {
          ...rec,
          deducted: true,
          status:
            (rec.status || '').trim() === 'SAP Punched' ? 'SAP Punched (Deducted)' : 'DEDUCTED',
        }
      : rec
  );

  return {
    updatedCleaned,
    updatedArchive,
    adjustedCount,
    hadNewToDeduct: true,
  };
}

/**
 * Selective per-demand reconciliation when a fresh Pending Orders Excel is uploaded.
 * Only demands checked in `selectedDemandIds` (i.e. NOT yet billed in SAP when Pending was exported)
 * are subtracted from the new Cleaned_Data; ALL un-deducted demands are marked reconciled/DEDUCTED
 * so they never double-deduct on later uploads.
 */
export function adjustCleanedAgainstSelectedArchive(
  cleanedData: CleanedOrderRow[],
  archive: ArchiveRecord[],
  selectedDemandIds: string[]
): {
  updatedCleaned: CleanedOrderRow[];
  updatedArchive: ArchiveRecord[];
  adjustedCount: number;
  deductedDemandsCount: number;
} {
  const selectedSet = new Set(selectedDemandIds.map((id) => id.trim().toUpperCase()).filter(Boolean));
  const selectedArchive = archive.filter(
    (rec) => !isArchiveDeducted(rec) && selectedSet.has(rec.demandId.trim().toUpperCase())
  );
  const dictArch = buildPlannedQtyMap(selectedArchive);

  let adjustedCount = 0;
  const updatedCleaned =
    dictArch.size === 0
      ? cleanedData
      : cleanedData.map((row) => {
          const curOpen = Number(row.openQuantity) || 0;
          if (curOpen <= 0) return row;
          const k = buildOrderPlanKey(
            row.drCode,
            row.salesOrder,
            row.productCode,
            row.agency,
            row.posCode || '',
            row.partyName
          );
          const deductVal = k ? dictArch.get(k) || 0 : 0;
          if (k && deductVal > 0) {
            const newOpen = Math.max(0, curOpen - deductVal);
            dictArch.set(k, deductVal - (curOpen - newOpen));
            adjustedCount += 1;
            return { ...row, openQuantity: newOpen };
          }
          return row;
        });

  const settledDemandIds = new Set<string>();
  const updatedArchive = archive.map((rec) => {
    if (isArchiveDeducted(rec)) return rec;
    const isSelected = selectedSet.has(rec.demandId.trim().toUpperCase());
    if (isSelected) settledDemandIds.add(rec.demandId.trim().toUpperCase());
    return {
      ...rec,
      deducted: true,
      status:
        (rec.status || '').trim() === 'SAP Punched'
          ? 'SAP Punched (Deducted)'
          : isSelected
          ? 'DEDUCTED'
          : 'DEDUCTED',
    };
  });

  return {
    updatedCleaned,
    updatedArchive,
    adjustedCount,
    deductedDemandsCount: settledDemandIds.size,
  };
}

export interface SmartAutoReconcileDemandAnalysis {
  demandId: string;
  isSapPunched: boolean;
  alreadyReducedInSap: boolean;
  shouldDeductByDefault: boolean;
  sapBaselineQty: number;
  newSapQty: number;
  plannedQty: number;
}

export interface SmartAutoReconcilePlan {
  demandAnalysis: SmartAutoReconcileDemandAnalysis[];
  autoDeductDemandIds: string[];
  alreadyBilledDemandIds: string[];
}

/**
 * Analyzes un-deducted Archive demands against the newly uploaded Pending Orders file
 * and previous SAP baseline snapshot so automatic sync NEVER double-deducts orders
 * that SAP has already closed or subtracted (e.g. billed OBDs), while safely
 * deducting genuinely open, un-punched truck demands.
 */
export function analyzeSmartPendingReconcile(params: {
  newRows: CleanedOrderRow[];
  archive: ArchiveRecord[];
  prevBaseline: PendingOrderBaselineItem[];
}): SmartAutoReconcilePlan {
  const { newRows, archive, prevBaseline } = params;

  const newKeyQty = new Map<string, number>();
  const newTripleQty = new Map<string, number>();
  for (const r of newRows) {
    const qty = Math.max(0, Number(r.openQuantity) || 0);
    if (qty <= 0) continue;
    const planKey = buildOrderPlanKey(
      r.drCode,
      r.salesOrder,
      r.productCode,
      r.agency,
      r.posCode || '',
      r.partyName
    );
    if (planKey) newKeyQty.set(planKey, (newKeyQty.get(planKey) || 0) + qty);
    const triple = `${(r.salesOrder || '').trim().toUpperCase()}||${(r.drCode || '')
      .trim()
      .toUpperCase()}||${(r.productCode || '').trim().toUpperCase()}`;
    newTripleQty.set(triple, (newTripleQty.get(triple) || 0) + qty);
  }

  const prevKeyQty = new Map<string, number>();
  const prevTripleQty = new Map<string, number>();
  for (const b of prevBaseline) {
    const qty = Math.max(0, Number(b.openQuantity) || 0);
    if (qty <= 0) continue;
    const planKey = buildOrderPlanKey(b.drCode, b.salesOrder, b.materialCode, '', '', b.partyName);
    if (planKey) prevKeyQty.set(planKey, (prevKeyQty.get(planKey) || 0) + qty);
    const triple = `${(b.salesOrder || '').trim().toUpperCase()}||${(b.drCode || '')
      .trim()
      .toUpperCase()}||${(b.materialCode || '').trim().toUpperCase()}`;
    prevTripleQty.set(triple, (prevTripleQty.get(triple) || 0) + qty);
  }

  const byDemand = new Map<
    string,
    {
      demandId: string;
      isSapPunched: boolean;
      plannedQty: number;
      planKeys: Set<string>;
      triples: Set<string>;
    }
  >();

  for (const rec of archive) {
    if (isArchiveDeducted(rec)) continue;
    const dId = (rec.demandId || '').trim();
    if (!dId) continue;
    const dKey = dId.toUpperCase();
    let bucket = byDemand.get(dKey);
    if (!bucket) {
      bucket = {
        demandId: dId,
        isSapPunched: false,
        plannedQty: 0,
        planKeys: new Set(),
        triples: new Set(),
      };
      byDemand.set(dKey, bucket);
    }
    const isPunched =
      Boolean(rec.sapObdNo?.trim()) ||
      (rec.status || '').trim().toUpperCase().startsWith('SAP PUNCHED');
    if (isPunched) bucket.isSapPunched = true;
    bucket.plannedQty += Math.max(0, Number(rec.qty) || 0);
    const pk = buildOrderPlanKey(
      rec.drCode,
      rec.salesOrder,
      rec.materialCode,
      rec.agNo,
      rec.posCode || '',
      rec.partyName
    );
    if (pk) bucket.planKeys.add(pk);
    const triple = `${(rec.salesOrder || '').trim().toUpperCase()}||${(rec.drCode || '')
      .trim()
      .toUpperCase()}||${(rec.materialCode || '').trim().toUpperCase()}`;
    bucket.triples.add(triple);
  }

  const demandAnalysis: SmartAutoReconcileDemandAnalysis[] = [];
  const autoDeductDemandIds: string[] = [];
  const alreadyBilledDemandIds: string[] = [];

  byDemand.forEach((b) => {
    let sapBaselineQty = 0;
    let newSapQty = 0;

    if (b.planKeys.size > 0) {
      b.planKeys.forEach((pk) => {
        sapBaselineQty += prevKeyQty.get(pk) || 0;
        newSapQty += newKeyQty.get(pk) || 0;
      });
    } else {
      b.triples.forEach((tr) => {
        sapBaselineQty += prevTripleQty.get(tr) || 0;
        newSapQty += newTripleQty.get(tr) || 0;
      });
    }

    const droppedInSap = sapBaselineQty > 0 ? Math.max(0, sapBaselineQty - newSapQty) : 0;
    const alreadyReducedInSap =
      newSapQty === 0 ||
      (sapBaselineQty > 0 && droppedInSap >= Math.max(1, Math.round(b.plannedQty * 0.8)));

    const shouldDeductByDefault = !b.isSapPunched && !alreadyReducedInSap && newSapQty > 0;

    demandAnalysis.push({
      demandId: b.demandId,
      isSapPunched: b.isSapPunched,
      alreadyReducedInSap,
      shouldDeductByDefault,
      sapBaselineQty,
      newSapQty,
      plannedQty: b.plannedQty,
    });

    if (shouldDeductByDefault) {
      autoDeductDemandIds.push(b.demandId);
    } else {
      alreadyBilledDemandIds.push(b.demandId);
    }
  });

  return {
    demandAnalysis,
    autoDeductDemandIds,
    alreadyBilledDemandIds,
  };
}

/**
 * Reconciles Cleaned_Data openQuantity when an already-deducted demand is edited or deleted.
 * delta = newQty - oldQty:
 *  - If newQty < oldQty (reduced or deleted), restores (oldQty - newQty) back to Cleaned_Data.
 *  - If newQty > oldQty (increased), deducts (newQty - oldQty) from Cleaned_Data (clamped >= 0).
 */
export function reconcileCleanedDataForDeductedChange(
  cleanedData: CleanedOrderRow[],
  oldDeductedRecords: ArchiveRecord[],
  newRecords: ArchiveRecord[]
): CleanedOrderRow[] {
  const deltaMap = new Map<string, number>();

  for (const rec of oldDeductedRecords) {
    if (!isArchiveDeducted(rec)) continue;
    const k = buildOrderPlanKey(
      rec.drCode,
      rec.salesOrder,
      rec.materialCode,
      rec.agNo,
      rec.posCode || '',
      rec.partyName
    );
    if (k) deltaMap.set(k, (deltaMap.get(k) || 0) - (Number(rec.qty) || 0));
  }

  for (const rec of newRecords) {
    if (!isArchiveDeducted(rec)) continue;
    const k = buildOrderPlanKey(
      rec.drCode,
      rec.salesOrder,
      rec.materialCode,
      rec.agNo,
      rec.posCode || '',
      rec.partyName
    );
    if (k) deltaMap.set(k, (deltaMap.get(k) || 0) + (Number(rec.qty) || 0));
  }

  // Remove zero deltas
  Array.from(deltaMap.entries()).forEach(([k, v]) => {
    if (v === 0) deltaMap.delete(k);
  });

  if (deltaMap.size === 0) return cleanedData;

  return cleanedData.map((row) => {
    const k = buildOrderPlanKey(
      row.drCode,
      row.salesOrder,
      row.productCode,
      row.agency,
      row.posCode || '',
      row.partyName
    );
    const delta = k ? deltaMap.get(k) : undefined;
    if (!k || !delta) return row;

    const curOpen = Number(row.openQuantity) || 0;
    if (delta < 0) {
      // Restore quantity back to Cleaned_Data
      const restored = curOpen + Math.abs(delta);
      deltaMap.delete(k);
      return { ...row, openQuantity: restored };
    }
    // Deduct additional quantity from Cleaned_Data
    const deductAmt = Math.min(delta, curOpen);
    const remainingDelta = delta - deductAmt;
    if (remainingDelta <= 0) {
      deltaMap.delete(k);
    } else {
      deltaMap.set(k, remainingDelta);
    }
    return { ...row, openQuantity: curOpen - deductAmt };
  });
}

export function normalizeArchiveRecords(
  archive: ArchiveRecord[],
  storedColorCounter: number
): {
  normalized: ArchiveRecord[];
  updatedDemandCount: number;
  nextColorCounter: number;
} {
  const idColorMap = new Map<string, string>();
  const usedColors = new Set<string>();
  let updatedDemandCount = 0;
  let counter = storedColorCounter;

  for (const rec of archive) {
    const did = (rec.demandId || '').trim();
    if (!did) continue;
    if (!idColorMap.has(did)) {
      let cCode = (rec.colorCode || '').trim().toUpperCase();
      if (!cCode || usedColors.has(cCode)) {
        const next = nextUnusedColorCode(usedColors, counter);
        cCode = next.code;
        counter = next.nextCounter;
        updatedDemandCount += 1;
      } else {
        const seq = parseInt(extractDigits(cCode), 10);
        if (!Number.isNaN(seq) && seq > counter) counter = seq;
      }
      idColorMap.set(did, cCode);
      usedColors.add(cCode);
    }
  }

  const normalized = archive.map((rec) => {
    const did = (rec.demandId || '').trim();
    return {
      ...rec,
      vehicleNo: (rec.vehicleNo || '').trim().toUpperCase(),
      status: (rec.status || '').trim() || 'Planned',
      colorCode: (did && idColorMap.get(did)) || rec.colorCode,
    };
  });

  return {
    normalized,
    updatedDemandCount,
    nextColorCounter: counter,
  };
}

export function formatDisplayDate(iso: string): string {
  const s = (iso || '').trim();
  if (!s) return '';
  const mIso = s.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (mIso) {
    return `${mIso[3]}.${mIso[2]}.${mIso[1]}`;
  }
  const d = new Date(s);
  if (Number.isNaN(d.getTime())) {
    const norm = normalizeDateIso(s);
    if (norm && /^\d{4}-\d{2}-\d{2}$/.test(norm)) {
      const [y, m, day] = norm.split('-');
      return `${day}.${m}.${y}`;
    }
    return s;
  }
  const pad = (n: number) => String(n).padStart(2, '0');
  return `${pad(d.getDate())}.${pad(d.getMonth() + 1)}.${d.getFullYear()}`;
}

export function formatDisplayDateTime(iso: string): string {
  const d = new Date(iso);
  if (Number.isNaN(d.getTime())) return iso;
  const pad = (n: number) => String(n).padStart(2, '0');
  return `${pad(d.getDate())}.${pad(d.getMonth() + 1)}.${d.getFullYear()} ${pad(
    d.getHours()
  )}:${pad(d.getMinutes())}`;
}

/**
 * Flattens the currently loaded Demand_View matrix into Row-Wise lines
 * (1 row per Party × Sales Order × Material with Qty > 0).
 */
export function buildRowWiseLinesFromMatrix(
  rawMatrix: DemandMatrixData | null,
  archive: ArchiveRecord[]
): RowWiseDemandLine[] {
  if (!rawMatrix) return [];
  const matrix = enrichMatrixOrderMetadata(rawMatrix, [], archive);

  const metaByDemandId = new Map<string, { status: string; sapObdNo: string; sapBillNo: string; dateTime: string }>();
  for (const rec of archive) {
    const did = (rec.demandId || '').trim().toUpperCase();
    if (!did) continue;
    const prev = metaByDemandId.get(did);
    metaByDemandId.set(did, {
      status: rec.status || prev?.status || 'Planned',
      sapObdNo: rec.sapObdNo || prev?.sapObdNo || '',
      sapBillNo: rec.sapBillNo || prev?.sapBillNo || '',
      dateTime: rec.dateTime || prev?.dateTime || matrix.dateTime,
    });
  }

  const lines: RowWiseDemandLine[] = [];
  let sr = 0;

  for (const row of matrix.rows) {
    const rowDemandId = row.demandId || matrix.demandId;
    const meta = metaByDemandId.get(rowDemandId.trim().toUpperCase());
    for (const prod of matrix.products) {
      const qty = Number(row.quantities[prod.key]) || 0;
      if (qty > 0) {
        sr += 1;
        const effChan =
          row.channel || (matrix.planChannel && matrix.planChannel !== 'POS' ? matrix.planChannel : 'STANDARD');
        lines.push({
          sr,
          demandId: rowDemandId,
          colorCode: row.colorCode || matrix.colorCode,
          dateTime: meta?.dateTime || matrix.dateTime,
          vehicleNo: row.vehicleNo || matrix.vehicleNo,
          route: row.route,
          agNo: row.agNo,
          drCode: row.drCode,
          salesOrder: row.salesOrder,
          orderDate: row.orderDate,
          lineItemNo: row.lineItemNos?.[prod.key],
          distributionChannel: row.distributionChannel,
          plantCode: row.plantCodes?.[prod.key] || row.plantCode,
          partyName: row.partyName,
          materialCode: prod.materialCode,
          productDescription: prod.productDescription,
          qty,
          status: meta?.status || 'Planned',
          sapObdNo: meta?.sapObdNo || '',
          sapBillNo: meta?.sapBillNo || '',
          channel: effChan,
          posCode: effChan === 'POS' ? row.posCode : undefined,
          isManual: row.isManual,
          salesman: row.salesman,
          salesManager: row.salesManager,
        });
      }
    }
  }

  return lines;
}

/**
 * Flattens all Demand_Archive records into a clean Row-Wise Demand sheet.
 */
export function buildRowWiseLinesFromArchive(archive: ArchiveRecord[]): RowWiseDemandLine[] {
  const enrichedArchive = assignSalesOrderLineItems(archive);
  const lines: RowWiseDemandLine[] = [];
  let sr = 0;
  for (const rec of enrichedArchive) {
    const qty = Number(rec.qty) || 0;
    if (qty <= 0) continue;
    sr += 1;
    lines.push({
      sr,
      demandId: rec.demandId,
      colorCode: rec.colorCode,
      dateTime: rec.dateTime,
      vehicleNo: rec.vehicleNo,
      route: rec.route,
      agNo: rec.agNo,
      drCode: rec.drCode,
      salesOrder: rec.salesOrder,
      orderDate: rec.orderDate,
      lineItemNo: rec.lineItemNo,
      distributionChannel: rec.distributionChannel,
      plantCode: rec.plantCode,
      partyName: rec.partyName,
      materialCode: rec.materialCode,
      productDescription: rec.productDescription,
      qty,
      status: rec.status || 'Planned',
      sapObdNo: rec.sapObdNo || '',
      sapBillNo: rec.sapBillNo || '',
      channel: rec.channel,
      posCode: rec.posCode,
      isManual: rec.isManual,
      salesman: rec.salesman,
      salesManager: rec.salesManager,
    });
  }
  return lines;
}

/**
 * Appends additional parties (AG No / DR Code / Sales Order) directly into an
 * existing editable Demand_View matrix using their remaining unplanned Open Qty.
 */
export function appendPartiesToMatrix(params: {
  matrix: DemandMatrixData;
  rawParties: string;
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
}): {
  updatedMatrix: DemandMatrixData;
  addedRowCount: number;
  addedQty: number;
  unmatchedTokens: string[];
} | null {
  const seqTokens = tokenizeInSequence(params.rawParties);
  if (seqTokens.length === 0 || params.matrix.isMultiDemand) return null;

  const targetIdUp = params.matrix.demandId.trim().toUpperCase();
  const isMatrixDeducted = params.archive.some(
    (r) => r.demandId.trim().toUpperCase() === targetIdUp && isArchiveDeducted(r)
  );

  // Start with active non-deducted qty committed in OTHER demands
  const alreadyPlanned = buildPlannedQtyMap(params.archive, params.matrix.demandId);

  // If current matrix is NOT yet deducted from Cleaned_Data, include its current quantities
  if (!isMatrixDeducted) {
    for (const row of params.matrix.rows) {
      for (const prod of params.matrix.products) {
        const q = Number(row.quantities[prod.key]) || 0;
        if (prod.materialCode && q > 0) {
          const k = buildOrderPlanKey(
            row.drCode,
            row.salesOrder,
            prod.materialCode,
            row.agNo,
            row.posCode || '',
            row.partyName
          );
          if (k) {
            alreadyPlanned.set(k, (alreadyPlanned.get(k) || 0) + q);
          }
        }
      }
    }
  }

  const nextProducts = [...params.matrix.products];
  const prodMap = new Map<string, ProductColumn>(nextProducts.map((p) => [p.key, p]));
  const nextRows: DemandMatrixRow[] = params.matrix.rows.map((r) => ({
    ...r,
    quantities: { ...r.quantities },
    lineItemNos: r.lineItemNos ? { ...r.lineItemNos } : undefined,
    plantCodes: r.plantCodes ? { ...r.plantCodes } : undefined,
    unitRates: r.unitRates ? { ...r.unitRates } : undefined,
    rateUnits: r.rateUnits ? { ...r.rateUnits } : undefined,
    originalQuantities: r.originalQuantities ? { ...r.originalQuantities } : undefined,
  }));
  const rowMap = new Map<string, DemandMatrixRow>(nextRows.map((r) => [r.orderKey, r]));

  const processedCleanIds = new Set<string>();
  const unmatchedTokens: string[] = [];
  let addedRowCount = 0;
  let addedQty = 0;

  for (let seqIdx = 0; seqIdx < seqTokens.length; seqIdx++) {
    const kRaw = seqTokens[seqIdx].trim().toUpperCase();
    const kClean = kRaw.replace(/[\s-]+/g, '');
    const kDigits = extractDigits(kRaw);
    let tokenMatched = false;

    for (const cleanRow of params.cleanedData) {
      if (processedCleanIds.has(cleanRow.id)) continue;
      const rawOpenQty = Number(cleanRow.openQuantity) || 0;
      if (rawOpenQty <= 0) continue;

      const drVal = (cleanRow.drCode || '').trim().toUpperCase();
      const agencyVal = (cleanRow.agency || '').trim().toUpperCase();
      const soVal = (cleanRow.salesOrder || '').trim().toUpperCase();
      const posVal = (cleanRow.posCode || '').trim().toUpperCase();
      const partyVal = (cleanRow.partyName || '').trim();
      const prodCodeVal = (cleanRow.productCode || '').trim();
      const prodDescVal = (cleanRow.productDescription || '').trim() || prodCodeVal;

      if (matchesPartyTokenForPlanMode(cleanRow, kRaw, kClean, kDigits, 'ALL')) {
        processedCleanIds.add(cleanRow.id);
        tokenMatched = true;

        const planCheckKey = buildOrderPlanKey(
          drVal,
          soVal,
          prodCodeVal,
          agencyVal,
          posVal,
          partyVal
        );
        const alreadyQty = planCheckKey ? alreadyPlanned.get(planCheckKey) || 0 : 0;
        let availPendingQty = 0;

        if (alreadyQty >= rawOpenQty) {
          if (planCheckKey) alreadyPlanned.set(planCheckKey, alreadyQty - rawOpenQty);
          availPendingQty = 0;
        } else {
          availPendingQty = rawOpenQty - alreadyQty;
          if (planCheckKey) alreadyPlanned.set(planCheckKey, 0);
        }

        if (availPendingQty > 0) {
          const rowIsPos = isPosOrderRow(cleanRow);
          const isExplicitPosToken =
            /^POS[\s\-_]*[A-Z0-9]*$/i.test(kClean) && kClean.startsWith('POS');
          const rowChannel: DispatchChannel = rowIsPos
            ? 'POS'
            : isExplicitPosToken
            ? 'POS'
            : cleanRow.channel && cleanRow.channel !== 'POS'
            ? cleanRow.channel
            : 'STANDARD';
          const rowPos = rowChannel === 'POS' ? posVal : '';
          const rDistCh = (cleanRow.distributionChannel || '').trim().toUpperCase();
          const agExtracted = extractAgency(agencyVal, partyVal);
          const orderKey = drVal
            ? `${drVal}||${soVal}||${rowChannel}||${rowPos}||${rDistCh}`
            : `${agExtracted || partyVal}||${soVal}||${rowChannel}||${rowPos}||${rDistCh}`;
          const prodKey = `${prodCodeVal.toUpperCase()}||${prodDescVal.toUpperCase()}`;

          let row = rowMap.get(orderKey);
          if (!row) {
            row = {
              orderKey,
              seqIdx: nextRows.length + 1,
              demandId: params.matrix.demandId,
              vehicleNo: params.matrix.vehicleNo,
              route: (cleanRow.route || '').trim(),
              agNo: agExtracted,
              drCode: drVal,
              salesOrder: soVal,
              partyName: partyVal,
              colorCode: params.matrix.colorCode,
              quantities: {},
              lineItemNos: {},
              plantCodes: {},
              unitRates: {},
              rateUnits: {},
              originalQuantities: {},
              multiSoCount: 1,
              multiSoList: soVal ? [soVal] : [],
              channel: rowChannel,
              posCode: rowPos || undefined,
              isManual: false,
              orderDate: cleanRow.orderDate,
              distributionChannel: cleanRow.distributionChannel,
              plantCode: normalizePlantCode(cleanRow.plantCode) || undefined,
              salesman: cleanRow.salesman,
              salesManager: cleanRow.salesManager,
            };
            rowMap.set(orderKey, row);
            nextRows.push(row);
            addedRowCount += 1;
          } else {
            if (!row.orderDate && cleanRow.orderDate) row.orderDate = cleanRow.orderDate;
            if (!row.distributionChannel && cleanRow.distributionChannel) {
              row.distributionChannel = cleanRow.distributionChannel;
            }
            if (!row.salesman && cleanRow.salesman) row.salesman = cleanRow.salesman;
            if (!row.salesManager && cleanRow.salesManager) row.salesManager = cleanRow.salesManager;
            if (!row.originalQuantities) row.originalQuantities = {};
            if (!row.lineItemNos) row.lineItemNos = {};
            if (!row.plantCodes) row.plantCodes = {};
            if (!row.unitRates) row.unitRates = {};
            if (!row.rateUnits) row.rateUnits = {};
          }

          row.quantities[prodKey] = (row.quantities[prodKey] || 0) + availPendingQty;
          if (cleanRow.unitRate && cleanRow.unitRate > 0) {
            const rMap = row.unitRates ?? (row.unitRates = {});
            const uMap = row.rateUnits ?? (row.rateUnits = {});
            if (!rMap[prodKey]) {
              rMap[prodKey] = cleanRow.unitRate;
              uMap[prodKey] = cleanRow.rateUnit || 'BAG';
            }
          }
          if (cleanRow.lineItemNo?.trim()) {
            const itemMap = row.lineItemNos ?? (row.lineItemNos = {});
            if (!itemMap[prodKey]) {
              itemMap[prodKey] = cleanRow.lineItemNo.trim();
            }
          }
          const cleanPlant = normalizePlantCode(cleanRow.plantCode);
          if (cleanPlant) {
            const pMap = row.plantCodes ?? (row.plantCodes = {});
            if (!pMap[prodKey]) {
              pMap[prodKey] = cleanPlant;
            }
            row.plantCode = summarizeRowPlants(pMap, row.quantities, row.plantCode || cleanPlant) || undefined;
          }
          const origMap = row.originalQuantities ?? (row.originalQuantities = {});
          origMap[prodKey] = (origMap[prodKey] || 0) + availPendingQty;
          addedQty += availPendingQty;

          if (!prodMap.has(prodKey)) {
            const newProd: ProductColumn = {
              key: prodKey,
              materialCode: prodCodeVal,
              productDescription: prodDescVal,
            };
            prodMap.set(prodKey, newProd);
            nextProducts.push(newProd);
          }
        }
      }
    }

    if (!tokenMatched) {
      unmatchedTokens.push(seqTokens[seqIdx]);
    }
  }

  if (addedQty <= 0) {
    return null;
  }

  // Recompute route display if a new route was added
  const distinctRoutes = new Set(nextRows.map((r) => r.route.trim()).filter(Boolean));
  const nextRoute =
    distinctRoutes.size === 1
      ? Array.from(distinctRoutes)[0]
      : distinctRoutes.size > 1
      ? 'MULTI'
      : params.matrix.route;

  const { rows: annotatedRows } = annotateMultiSalesOrders(nextRows);
  const allRowsArePos = annotatedRows.length > 0 && annotatedRows.every((r) => r.channel === 'POS');
  const nextPlanChannel: DispatchChannel = allRowsArePos
    ? 'POS'
    : params.matrix.planChannel === 'POS'
    ? 'STANDARD'
    : params.matrix.planChannel || 'STANDARD';
  const nextHeaderPos = allRowsArePos
    ? params.matrix.posCode || annotatedRows.find((r) => r.posCode)?.posCode || undefined
    : undefined;

  const updatedMatrix = enrichMatrixOrderMetadata(
    {
      ...params.matrix,
      route: nextRoute,
      planChannel: nextPlanChannel,
      posCode: nextHeaderPos,
      products: nextProducts,
      rows: annotatedRows,
    },
    params.cleanedData,
    params.archive
  );

  return {
    updatedMatrix,
    addedRowCount,
    addedQty,
    unmatchedTokens,
  };
}

/**
 * Generates a clean, WhatsApp/Driver-ready loading slip & Gate Pass from a DemandMatrixData.
 */
export function buildLoadingSlipText(
  matrix: DemandMatrixData,
  meta?: DemandLogisticsMeta,
  defaultBagWeightKg = 50
): string {
  const weight = computeMatrixWeightSummary(
    matrix,
    defaultBagWeightKg,
    meta?.truckCapacityMt || 0
  );
  const lines: string[] = [];
  lines.push(`*GAADI DISPATCH / GATE PASS — ${matrix.vehicleNo}*`);
  const planLabel =
    matrix.planChannel && (matrix.planChannel !== 'STANDARD' || matrix.posCode)
      ? ` | Plan: ${formatDispatchChannelLabel(matrix.planChannel, matrix.posCode)}`
      : '';
  lines.push(
    `Demand ID: ${matrix.demandId} | Colour: ${matrix.colorCode} | Route: ${
      matrix.route || 'ALL'
    }${planLabel} | Date: ${formatDisplayDate(matrix.dateTime)}`
  );

  const logisticsParts: string[] = [];
  if (meta?.driverName) {
    logisticsParts.push(
      `Driver: ${meta.driverName}${meta.driverMobile ? ` (${meta.driverMobile})` : ''}`
    );
  } else if (meta?.driverMobile) {
    logisticsParts.push(`Driver Mob: ${meta.driverMobile}`);
  }
  if (meta?.transporterName) logisticsParts.push(`Transporter: ${meta.transporterName}`);
  if (meta?.lrChallanNo) logisticsParts.push(`LR / Gate Pass: ${meta.lrChallanNo}`);
  if (logisticsParts.length > 0) {
    lines.push(logisticsParts.join(' | '));
  }

  lines.push('----------------------------------------');

  const matTotals = new Map<string, { code: string; desc: string; qty: number }>();
  let grandTotal = 0;

  matrix.rows.forEach((row, idx) => {
    const items: string[] = [];
    let rowSum = 0;
    matrix.products.forEach((p) => {
      const q = Number(row.quantities[p.key]) || 0;
      if (q > 0) {
        rowSum += q;
        items.push(`${p.productDescription}: ${q}`);
        const prev = matTotals.get(p.key);
        if (prev) prev.qty += q;
        else matTotals.set(p.key, { code: p.materialCode, desc: p.productDescription, qty: q });
      }
    });
    if (rowSum > 0) {
      grandTotal += rowSum;
      const agTag = row.agNo ? `AG ${row.agNo}` : row.drCode;
      const chanTag =
        row.channel && (row.channel !== 'STANDARD' || row.posCode)
          ? ` [${formatDispatchChannelLabel(row.channel, row.posCode)}]`
          : '';
      lines.push(`${idx + 1}. ${agTag} | ${row.partyName} (SO: ${row.salesOrder})${chanTag}`);
      lines.push(`   ${items.join(' | ')}  [Total: ${rowSum}]`);
    }
  });

  lines.push('----------------------------------------');
  lines.push('*MATERIAL-WISE GODOWN LOAD TOTAL:*');
  matTotals.forEach((m) => {
    lines.push(`• ${m.desc} (${m.code}): ${m.qty}`);
  });
  lines.push(
    `*GRAND TOTAL: ${grandTotal} Units | Est. Weight: ${weight.totalMt.toFixed(2)} MT${
      weight.capacityMt > 0 ? ` / ${weight.capacityMt} MT Cap` : ''
    }${weight.isOverloaded ? ` (OVERLOAD +${weight.overloadMt.toFixed(2)} MT!)` : ''}*`
  );

  return lines.join('\n');
}

/* =========================================================
   ROUTE-WISE DEMAND PLANNER + CURRENT FG STOCK ALLOCATION
   ========================================================= */

export function normalizeSkuKey(code: string): string {
  const up = (code || '').trim().toUpperCase();
  if (!up) return '';
  const compact = up.replace(/[\s._-]+/g, '');
  if (/^\d+$/.test(compact)) {
    return compact.replace(/^0+/, '') || '0';
  }
  return compact.replace(/^0+(?=[A-Z0-9])/, '') || compact;
}

export function buildFgStockMaps(fgStock: FgStockItem[]): {
  byExactCode: Map<string, number>;
  byNormalizedCode: Map<string, number>;
  hasFgMaster: boolean;
} {
  const byExactCode = new Map<string, number>();
  const byNormalizedCode = new Map<string, number>();
  for (const item of fgStock) {
    const code = (item.materialCode || '').trim().toUpperCase();
    if (!code) continue;
    const qty = Math.max(0, Number(item.stockQty) || 0);
    byExactCode.set(code, (byExactCode.get(code) || 0) + qty);
    const norm = normalizeSkuKey(code);
    byNormalizedCode.set(norm, (byNormalizedCode.get(norm) || 0) + qty);
  }
  return {
    byExactCode,
    byNormalizedCode,
    hasFgMaster: fgStock.length > 0,
  };
}

export function parseFlexibleDateTimeMs(raw?: string): number | null {
  const s = (raw || '').trim();
  if (!s) return null;
  if (/^\d{5}(?:\.\d+)?$/.test(s)) {
    const serial = Number(s);
    if (serial >= 35000 && serial <= 65000) {
      return Math.round((serial - 25569) * 86400 * 1000);
    }
  }
  const isoDateOnly = s.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (isoDateOnly) {
    const d = new Date(
      Number(isoDateOnly[1]),
      Number(isoDateOnly[2]) - 1,
      Number(isoDateOnly[3]),
      0,
      0,
      0,
      0
    );
    return Number.isNaN(d.getTime()) ? null : d.getTime();
  }
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) {
    const ms = Date.parse(s);
    return Number.isNaN(ms) ? null : ms;
  }
  const dmyTime = s.match(
    /^(\d{1,2})[./-](\d{1,2})[./-](\d{2,4})(?:\s*,?\s*(\d{1,2}):(\d{2})(?::(\d{2}))?(?:\s*(AM|PM))?)?/i
  );
  if (dmyTime) {
    const day = Number(dmyTime[1]);
    const month = Number(dmyTime[2]);
    let year = Number(dmyTime[3]);
    if (year < 100) year += 2000;
    let hh = dmyTime[4] ? Number(dmyTime[4]) : 0;
    const mm = dmyTime[5] ? Number(dmyTime[5]) : 0;
    const ss = dmyTime[6] ? Number(dmyTime[6]) : 0;
    const ampm = (dmyTime[7] || '').toUpperCase();
    if (ampm === 'PM' && hh < 12) hh += 12;
    if (ampm === 'AM' && hh === 12) hh = 0;
    if (month >= 1 && month <= 12 && day >= 1 && day <= 31) {
      const d = new Date(year, month - 1, day, hh, mm, ss, 0);
      if (!Number.isNaN(d.getTime())) return d.getTime();
    }
  }
  const ms = Date.parse(s);
  return Number.isNaN(ms) ? null : ms;
}

export interface BuildCommittedFgOptions {
  fgStock?: FgStockItem[];
  fgBaselineAt?: string;
}

export function buildCommittedFgBySku(
  archive: ArchiveRecord[],
  mode: FgDeductionMode,
  excludeDemandId?: string | Set<string>,
  options?: BuildCommittedFgOptions
): Map<string, number> {
  const map = new Map<string, number>();
  if (mode === 'NONE') return map;
  const skipIds = new Set<string>();
  if (typeof excludeDemandId === 'string') {
    const up = excludeDemandId.trim().toUpperCase();
    if (up) skipIds.add(up);
  } else if (excludeDemandId) {
    excludeDemandId.forEach((id) => {
      const up = id.trim().toUpperCase();
      if (up) skipIds.add(up);
    });
  }

  const globalBaselineMs = parseFlexibleDateTimeMs(options?.fgBaselineAt);
  const skuCutoffMs = new Map<string, number>();
  const openingPhysicalBySku = new Map<string, number>();
  const hasFgStockSnapshot = Boolean(options?.fgStock && options.fgStock.length > 0);
  if (options?.fgStock) {
    for (const item of options.fgStock) {
      const norm = normalizeSkuKey(item.materialCode || '');
      if (!norm) continue;
      const stockQty = Math.max(0, Number(item.stockQty) || 0);
      openingPhysicalBySku.set(norm, (openingPhysicalBySku.get(norm) || 0) + stockQty);
      // Synthetic daytime mill production entries are additions, not SAP MB52 stock snapshots.
      if (item.id && item.id.startsWith('prod_live_')) continue;
      const itemMs = parseFlexibleDateTimeMs(item.updatedAt);
      if (itemMs !== null) {
        const prev = skuCutoffMs.get(norm);
        if (prev === undefined || itemMs > prev) {
          skuCutoffMs.set(norm, itemMs);
        }
      }
    }
  }

  const todayIso = localDateIso();
  const unpunchedBySku = new Map<string, number>();
  const punchedBySku = new Map<string, number>();

  for (const rec of archive) {
    if (skipIds.size > 0 && skipIds.has((rec.demandId || '').trim().toUpperCase())) continue;
    const qty = Math.max(0, Number(rec.qty) || 0);
    if (qty <= 0) continue;
    const norm = normalizeSkuKey(rec.materialCode || '');
    if (!norm) continue;

    // Resolve the latest physical FG Stock snapshot cutoff for this SKU BEFORE
    // deciding whether ANY demand (unpunched or punched) should still deduct.
    const itemBaselineMs = skuCutoffMs.get(norm);
    const effectiveCutoffMs =
      globalBaselineMs !== null && itemBaselineMs !== undefined
        ? Math.max(globalBaselineMs, itemBaselineMs)
        : itemBaselineMs !== undefined
        ? itemBaselineMs
        : globalBaselineMs;
    const cutoffDateIso =
      effectiveCutoffMs !== null ? localDateIso(new Date(effectiveCutoffMs)) : '';

    const recMs = parseFlexibleDateTimeMs(rec.dateTime);
    const recDateIso = normalizeDateIso(rec.dateTime);

    const st = (rec.status || '').trim().toUpperCase();
    const isPunched = st.includes('PUNCHED') || Boolean(rec.sapObdNo?.trim());

    if (!isPunched) {
      // Any demand planned AT or BEFORE the latest fresh FG Stock snapshot (or on an
      // earlier calendar date) is already accounted for in that fresh FG stock — never
      // subtract stale pre-upload / previous-day archive demands from current FG stock.
      if (effectiveCutoffMs !== null) {
        if (recMs !== null && recMs <= effectiveCutoffMs) {
          continue;
        }
        if (recDateIso && cutoffDateIso && recDateIso < cutoffDateIso) {
          continue;
        }
      } else if (mode === 'UNPUNCHED') {
        // Without a stock snapshot timestamp, ignore previous days' unpunched archive.
        if (recDateIso && recDateIso < todayIso) {
          continue;
        }
      }
      unpunchedBySku.set(norm, (unpunchedBySku.get(norm) || 0) + qty);
      continue;
    }

    // Demand IS SAP Punched (billed in SAP).
    // Compare its billing timestamp against the latest real SAP FG snapshot cutoff:
    // - If billed AFTER the current FG snapshot, SAP's FG stock file does NOT yet
    //   subtract this billing -> keep deducting up to opening physical FG (never minus!).
    // - Once a newer FG snapshot (cutoff >= punchedMs) is imported, release it so it
    //   never double-deducts.
    const resolvePunchedMs = (): number | null => {
      const explicit = parseFlexibleDateTimeMs(rec.obdPunchedAt);
      if (explicit !== null) return explicit;
      const obdDate = normalizeDateIso(rec.obdDateIso);
      if (obdDate && cutoffDateIso && obdDate < cutoffDateIso) {
        return parseFlexibleDateTimeMs(`${obdDate}T23:59:59`);
      }
      return recMs;
    };

    if (mode === 'UNPUNCHED') {
      if (effectiveCutoffMs === null) {
        continue;
      }
      const punchedMs = resolvePunchedMs();
      if (punchedMs !== null && punchedMs > effectiveCutoffMs) {
        punchedBySku.set(norm, (punchedBySku.get(norm) || 0) + qty);
      }
      continue;
    }

    // mode === 'ALL_ARCHIVE'
    if (effectiveCutoffMs !== null) {
      const punchedMs = resolvePunchedMs();
      if (punchedMs !== null && punchedMs <= effectiveCutoffMs) {
        continue;
      }
      if (punchedMs === null && recDateIso && cutoffDateIso && recDateIso < cutoffDateIso) {
        continue;
      }
    }

    punchedBySku.set(norm, (punchedBySku.get(norm) || 0) + qty);
  }

  // Combine unpunched + OBD-punched commitments.
  // Once a demand created in minus gets OBD punched in SAP, SAP only bills physically
  // available/produced stock — so cap OBD-punched deduction at opening physical FG
  // so it NEVER leaves a stale negative (minus) balance after OBD!
  const allSkus = new Set<string>([...unpunchedBySku.keys(), ...punchedBySku.keys()]);
  allSkus.forEach((norm) => {
    const unpunchedQty = unpunchedBySku.get(norm) || 0;
    const rawPunchedQty = punchedBySku.get(norm) || 0;
    const effectivePunchedQty = hasFgStockSnapshot
      ? Math.min(rawPunchedQty, openingPhysicalBySku.get(norm) || 0)
      : rawPunchedQty;
    const total = unpunchedQty + effectivePunchedQty;
    if (total > 0) {
      map.set(norm, total);
    }
  });

  return map;
}

export interface ComputeRoutePlanResult {
  lines: RoutePlanLine[];
  materialSummaries: RouteMaterialSummary[];
  totalPendingQty: number;
  totalAllocatedQty: number;
  totalShortageQty: number;
  totalAllocatedMt: number;
  totalPendingMt: number;
  coveragePct: number;
}

export function computeRoutePlanAllocation(params: {
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  fgStock: FgStockItem[];
  selectedRoute: string;
  priorityOrderIds?: string[];
  excludedRowIds?: Set<string>;
  manualAllocOverrides?: Record<string, number>;
  fgDeductionMode?: FgDeductionMode;
  fgBaselineAt?: string;
  defaultBagWeightKg?: number;
}): ComputeRoutePlanResult {
  const selectedRoute = (params.selectedRoute || 'ALL').trim();
  const bagWeightKg = params.defaultBagWeightKg || 50;
  const fgMode: FgDeductionMode = params.fgDeductionMode || 'UNPUNCHED';
  const excluded = params.excludedRowIds || new Set<string>();
  const overrides = params.manualAllocOverrides || {};

  const { byExactCode, byNormalizedCode, hasFgMaster } = buildFgStockMaps(params.fgStock);
  const committedBySku = buildCommittedFgBySku(params.archive, fgMode, undefined, {
    fgStock: params.fgStock,
    fgBaselineAt: params.fgBaselineAt,
  });
  const alreadyPlannedMap = buildPlannedQtyMap(params.archive);

  // Build initial remaining FG pool per canonical normalized SKU
  const fgPool = new Map<string, number>();
  const fgGrossByNorm = new Map<string, number>();
  byNormalizedCode.forEach((gross, normKey) => {
    fgGrossByNorm.set(normKey, gross);
    const committed = committedBySku.get(normKey) || 0;
    fgPool.set(normKey, Math.max(0, gross - committed));
  });

  // Compute remaining net pending per CleanedOrderRow across whole cleanedData first
  // so partial archive deduction matches Quick Input / Remaining Balance strictly
  interface NetRowEntry {
    row: CleanedOrderRow;
    alreadyArchivedQty: number;
    netPendingQty: number;
  }
  const eligibleEntries: NetRowEntry[] = [];
  for (const row of params.cleanedData) {
    const rawOpen = Math.max(0, Number(row.openQuantity) || 0);
    if (rawOpen <= 0) continue;

    const pKey = buildOrderPlanKey(
      row.drCode,
      row.salesOrder,
      row.productCode,
      row.agency,
      row.posCode || '',
      row.partyName
    );
    const already = pKey ? alreadyPlannedMap.get(pKey) || 0 : 0;
    let netPending = 0;
    let usedArchived = 0;
    if (already >= rawOpen) {
      if (pKey) alreadyPlannedMap.set(pKey, already - rawOpen);
      usedArchived = rawOpen;
      netPending = 0;
    } else {
      usedArchived = already;
      netPending = rawOpen - already;
      if (pKey) alreadyPlannedMap.set(pKey, 0);
    }

    if (netPending <= 0) continue;
    if (selectedRoute.toUpperCase() === 'UNASSIGNED') {
      if ((row.route || '').trim() !== '') continue;
    } else if (!routeMatches(row.route, selectedRoute)) {
      continue;
    }

    eligibleEntries.push({
      row,
      alreadyArchivedQty: usedArchived,
      netPendingQty: netPending,
    });
  }

  // Sort by user priorityOrderIds if provided
  if (params.priorityOrderIds && params.priorityOrderIds.length > 0) {
    const rank = new Map<string, number>();
    params.priorityOrderIds.forEach((id, idx) => rank.set(id, idx));
    eligibleEntries.sort((a, b) => {
      const ra = rank.has(a.row.id) ? rank.get(a.row.id)! : Number.MAX_SAFE_INTEGER;
      const rb = rank.has(b.row.id) ? rank.get(b.row.id)! : Number.MAX_SAFE_INTEGER;
      return ra - rb;
    });
  }

  const lines: RoutePlanLine[] = [];
  const matAgg = new Map<
    string,
    {
      materialCode: string;
      productDescription: string;
      unitWeightKg: number;
      routeDemandQty: number;
      fgTotalStock: number | null;
      fgCommittedOther: number;
      fgAvailableStart: number | null;
      allocatedQty: number;
      shortageQty: number;
    }
  >();

  let totalPendingQty = 0;
  let totalAllocatedQty = 0;
  let totalShortageQty = 0;
  let totalAllocatedMt = 0;
  let totalPendingMt = 0;

  eligibleEntries.forEach((entry, idx) => {
    const { row, alreadyArchivedQty, netPendingQty } = entry;
    const matCode = (row.productCode || '').trim();
    const matUp = matCode.toUpperCase();
    const normSku = normalizeSkuKey(matUp);
    const desc = (row.productDescription || '').trim() || matCode;
    const { kg: unitWeightKg } = parseUnitWeightKg(desc, bagWeightKg);
    const included = !excluded.has(row.id);

    const desiredQty =
      row.id in overrides
        ? Math.min(netPendingQty, Math.max(0, Math.round(Number(overrides[row.id]) || 0)))
        : netPendingQty;

    const skuFoundInFg =
      hasFgMaster && (byExactCode.has(matUp) || byNormalizedCode.has(normSku));
    const fgTotalStock = hasFgMaster
      ? skuFoundInFg
        ? fgGrossByNorm.get(normSku) ?? 0
        : 0
      : null;

    const committedOther = committedBySku.get(normSku) || 0;
    const fgStartAvail =
      fgTotalStock === null ? null : Math.max(0, fgTotalStock - committedOther);

    const fgAvailBefore = hasFgMaster ? fgPool.get(normSku) ?? 0 : null;

    let allocatedQty = 0;
    if (included) {
      if (fgAvailBefore === null) {
        allocatedQty = desiredQty;
      } else {
        allocatedQty = Math.min(desiredQty, fgAvailBefore);
        fgPool.set(normSku, Math.max(0, fgAvailBefore - allocatedQty));
      }
    }

    const fgRemainingAfter =
      fgAvailBefore === null ? null : Math.max(0, fgAvailBefore - allocatedQty);
    const shortageQty = included ? Math.max(0, netPendingQty - allocatedQty) : 0;

    let stockStatus: RouteStockStatus = 'NO_FG_MASTER';
    if (hasFgMaster) {
      if (!included) {
        stockStatus =
          (fgAvailBefore ?? 0) >= netPendingQty
            ? 'FULL_STOCK'
            : (fgAvailBefore ?? 0) > 0
            ? 'PARTIAL_STOCK'
            : 'NO_STOCK';
      } else if (allocatedQty >= netPendingQty) {
        stockStatus = 'FULL_STOCK';
      } else if (allocatedQty > 0) {
        stockStatus = 'PARTIAL_STOCK';
      } else {
        stockStatus = 'NO_STOCK';
      }
    }

    const lineAllocMt = Math.round(((allocatedQty * unitWeightKg) / 1000) * 1000) / 1000;
    const linePendingMt = (netPendingQty * unitWeightKg) / 1000;

    totalPendingQty += netPendingQty;
    totalAllocatedQty += allocatedQty;
    totalShortageQty += shortageQty;
    totalAllocatedMt += lineAllocMt;
    totalPendingMt += linePendingMt;

    lines.push({
      sr: idx + 1,
      rowId: row.id,
      route: (row.route || '').trim() || 'UNASSIGNED',
      prioritySeq: idx + 1,
      salesOrder: (row.salesOrder || '').trim().toUpperCase(),
      drCode: (row.drCode || '').trim().toUpperCase(),
      agNo: extractAgency(row.agency, row.partyName),
      partyName: (row.partyName || '').trim(),
      materialCode: matCode,
      productDescription: desc,
      sapOpenQty: Number(row.openQuantity) || 0,
      alreadyArchivedQty,
      netPendingQty,
      fgTotalStock,
      fgAvailableBeforeLine: fgAvailBefore,
      allocatedQty,
      shortageQty,
      fgRemainingAfterLine: fgRemainingAfter,
      unitWeightKg,
      allocatedMt: lineAllocMt,
      stockStatus,
      included,
      channel: row.channel,
      posCode: row.posCode,
    });

    const mPrev = matAgg.get(normSku);
    if (!mPrev) {
      matAgg.set(normSku, {
        materialCode: matCode,
        productDescription: desc,
        unitWeightKg,
        routeDemandQty: netPendingQty,
        fgTotalStock,
        fgCommittedOther: committedOther,
        fgAvailableStart: fgStartAvail,
        allocatedQty,
        shortageQty,
      });
    } else {
      mPrev.routeDemandQty += netPendingQty;
      mPrev.allocatedQty += allocatedQty;
      mPrev.shortageQty += shortageQty;
    }
  });

  const materialSummaries: RouteMaterialSummary[] = Array.from(matAgg.entries())
    .map(([normSku, m]) => ({
      ...m,
      fgEndingBalance:
        m.fgTotalStock === null ? null : Math.max(0, fgPool.get(normSku) ?? 0),
    }))
    .sort((a, b) => b.shortageQty - a.shortageQty || b.routeDemandQty - a.routeDemandQty);

  const coveragePct =
    totalPendingQty > 0 ? Math.round((totalAllocatedQty / totalPendingQty) * 100) : 0;

  return {
    lines,
    materialSummaries,
    totalPendingQty,
    totalAllocatedQty,
    totalShortageQty,
    totalAllocatedMt: Math.round(totalAllocatedMt * 1000) / 1000,
    totalPendingMt: Math.round(totalPendingMt * 1000) / 1000,
    coveragePct,
  };
}

export function computeAllRoutesOverview(params: {
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  fgStock: FgStockItem[];
  fgDeductionMode?: FgDeductionMode;
  fgBaselineAt?: string;
  defaultBagWeightKg?: number;
}): RouteOverviewSummary[] {
  const bagWeightKg = params.defaultBagWeightKg && params.defaultBagWeightKg > 0 ? params.defaultBagWeightKg : 50;
  const fgDeductionMode = params.fgDeductionMode || 'UNPUNCHED';
  const plannedMap = buildPlannedQtyMap(params.archive);
  const { byNormalizedCode, byExactCode, hasFgMaster } = buildFgStockMaps(params.fgStock);
  const committedBySku = buildCommittedFgBySku(params.archive, fgDeductionMode, undefined, {
    fgStock: params.fgStock,
    fgBaselineAt: params.fgBaselineAt,
  });

  interface RouteBucket {
    route: string;
    orderLineCount: number;
    parties: Set<string>;
    totalPending: number;
    allocQty: number;
    shortQty: number;
    allocKg: number;
    fgPool: Map<string, number>;
  }
  const byRoute = new Map<string, RouteBucket>();

  for (const row of params.cleanedData) {
    const sapOpen = Number(row.openQuantity) || 0;
    if (sapOpen <= 0) continue;

    const dr = (row.drCode || '').trim().toUpperCase();
    const so = (row.salesOrder || '').trim().toUpperCase();
    const matCode = (row.productCode || '').trim();
    const matUp = matCode.toUpperCase();
    const pos = (row.posCode || '').trim().toUpperCase();
    const planKey = buildOrderPlanKey(dr, so, matUp, row.agency, pos, row.partyName);

    const already = planKey ? plannedMap.get(planKey) || 0 : 0;
    let netPending = 0;
    if (already >= sapOpen) {
      if (planKey) plannedMap.set(planKey, already - sapOpen);
    } else {
      netPending = sapOpen - already;
      if (planKey) plannedMap.set(planKey, 0);
    }
    if (netPending <= 0) continue;

    const rt = (row.route || '').trim() || 'UNASSIGNED';
    let bucket = byRoute.get(rt);
    if (!bucket) {
      const fgPool = new Map<string, number>();
      if (hasFgMaster) {
        for (const item of params.fgStock) {
          const norm = normalizeSkuKey(item.materialCode);
          if (!norm) continue;
          const cur = fgPool.get(norm);
          if (cur === undefined) {
            const gross = byNormalizedCode.get(norm) ?? (Number(item.stockQty) || 0);
            const committed = committedBySku.get(norm) || 0;
            fgPool.set(norm, Math.max(0, gross - committed));
          }
        }
      }
      bucket = {
        route: rt,
        orderLineCount: 0,
        parties: new Set<string>(),
        totalPending: 0,
        allocQty: 0,
        shortQty: 0,
        allocKg: 0,
        fgPool,
      };
      byRoute.set(rt, bucket);
    }

    const normSku = normalizeSkuKey(matUp);
    const skuFoundInFg = hasFgMaster && (byExactCode.has(matUp) || byNormalizedCode.has(normSku));
    const avail = hasFgMaster ? (skuFoundInFg ? bucket.fgPool.get(normSku) ?? 0 : 0) : null;
    const alloc = avail === null ? netPending : Math.min(netPending, avail);
    if (avail !== null) {
      bucket.fgPool.set(normSku, Math.max(0, avail - alloc));
    }

    const { kg } = parseUnitWeightKg((row.productDescription || '').trim() || matCode, bagWeightKg);
    bucket.orderLineCount += 1;
    bucket.parties.add(extractAgency(row.agency, row.partyName) || dr || row.partyName);
    bucket.totalPending += netPending;
    bucket.allocQty += alloc;
    bucket.shortQty += Math.max(0, netPending - alloc);
    bucket.allocKg += alloc * kg;
  }

  return Array.from(byRoute.values())
    .sort((a, b) => a.route.localeCompare(b.route))
    .map((b) => ({
      route: b.route,
      orderLineCount: b.orderLineCount,
      partyCount: b.parties.size,
      totalPendingQty: b.totalPending,
      allocatedQty: b.allocQty,
      shortageQty: b.shortQty,
      allocatedMt: Math.round((b.allocKg / 1000) * 1000) / 1000,
      coveragePct: b.totalPending > 0 ? Math.round((b.allocQty / b.totalPending) * 100) : 0,
    }));
}

export function computeRouteTruckSplitPlan(
  lines: RoutePlanLine[],
  truckCapacityMt: number
): RouteTruckTrip[] {
  const cap = Number(truckCapacityMt) > 0 ? Number(truckCapacityMt) : 15;
  const activeLines = lines.filter((l) => l.included && l.allocatedQty > 0);
  if (activeLines.length === 0) return [];

  // Group into cohesive party stops preserving exact route priority sequence
  interface PartyStop {
    agNo: string;
    drCode: string;
    partyName: string;
    qty: number;
    mt: number;
    lineIds: string[];
  }
  const stops: PartyStop[] = [];
  const stopMap = new Map<string, PartyStop>();

  for (const line of activeLines) {
    const pKey = `${line.drCode}||${line.agNo}`;
    let stop = stopMap.get(pKey);
    if (!stop) {
      stop = {
        agNo: line.agNo,
        drCode: line.drCode,
        partyName: line.partyName,
        qty: 0,
        mt: 0,
        lineIds: [],
      };
      stopMap.set(pKey, stop);
      stops.push(stop);
    }
    stop.qty += line.allocatedQty;
    stop.mt += line.allocatedMt;
    stop.lineIds.push(line.rowId);
  }

  const trips: RouteTruckTrip[] = [];
  let curTrip: RouteTruckTrip = {
    tripNo: 1,
    parties: [],
    totalQty: 0,
    totalMt: 0,
    utilizationPct: 0,
  };

  for (const stop of stops) {
    if (curTrip.parties.length > 0 && curTrip.totalMt + stop.mt > cap * 1.02) {
      curTrip.totalMt = Math.round(curTrip.totalMt * 1000) / 1000;
      curTrip.utilizationPct = Math.round((curTrip.totalMt / cap) * 100);
      trips.push(curTrip);
      curTrip = {
        tripNo: trips.length + 1,
        parties: [],
        totalQty: 0,
        totalMt: 0,
        utilizationPct: 0,
      };
    }
    curTrip.parties.push({
      ...stop,
      mt: Math.round(stop.mt * 1000) / 1000,
    });
    curTrip.totalQty += stop.qty;
    curTrip.totalMt += stop.mt;
  }

  if (curTrip.parties.length > 0) {
    curTrip.totalMt = Math.round(curTrip.totalMt * 1000) / 1000;
    curTrip.utilizationPct = Math.round((curTrip.totalMt / cap) * 100);
    trips.push(curTrip);
  }

  return trips;
}

export function createDemandFromRouteLines(params: {
  vehicleNo: string;
  routeLabel: string;
  lines: RoutePlanLine[];
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  colorCounter: number;
  demandDateIso?: string;
}): {
  matrix: DemandMatrixData;
  archiveRecords: ArchiveRecord[];
  multiSoRowCount: number;
  overQtyCount: number;
  nextColorCounter: number;
} | null {
  const vehNo = params.vehicleNo.trim().toUpperCase();
  const activeLines = params.lines.filter((l) => l.included && l.allocatedQty > 0);
  if (!vehNo || activeLines.length === 0) return null;

  const rowMap = new Map<string, DemandMatrixRow>();
  const orderedRows: DemandMatrixRow[] = [];
  const prodMap = new Map<string, ProductColumn>();

  const cleanMetaById = new Map(params.cleanedData.map((c) => [c.id, c]));

  activeLines.forEach((line, idx) => {
    const cleanRef = cleanMetaById.get(line.rowId);
    const rChan: DispatchChannel = line.channel || 'STANDARD';
    const rPos = (line.posCode || '').trim().toUpperCase();
    const orderKey = line.drCode
      ? `${line.drCode}||${line.salesOrder}||${rChan}||${rPos}`
      : `${line.agNo || line.partyName || idx}||${line.salesOrder}||${rChan}||${rPos}`;
    const prodKey = `${line.materialCode.toUpperCase()}||${line.productDescription.toUpperCase()}`;

    let row = rowMap.get(orderKey);
    if (!row) {
      row = {
        orderKey,
        seqIdx: idx + 1,
        vehicleNo: vehNo,
        route: line.route,
        agNo: line.agNo,
        drCode: line.drCode,
        salesOrder: line.salesOrder,
        partyName: line.partyName,
        quantities: {},
        lineItemNos: {},
        plantCodes: {},
        originalQuantities: {},
        multiSoCount: 1,
        multiSoList: line.salesOrder ? [line.salesOrder] : [],
        channel: rChan,
        posCode: rPos || undefined,
        isManual: false,
        orderDate: cleanRef?.orderDate,
        distributionChannel: cleanRef?.distributionChannel,
        plantCode: normalizePlantCode(cleanRef?.plantCode) || undefined,
        salesman: cleanRef?.salesman,
        salesManager: cleanRef?.salesManager,
      };
      rowMap.set(orderKey, row);
      orderedRows.push(row);
    } else {
      if (!row.originalQuantities) row.originalQuantities = {};
      if (!row.lineItemNos) row.lineItemNos = {};
      if (!row.plantCodes) row.plantCodes = {};
    }

    row.quantities[prodKey] = (row.quantities[prodKey] || 0) + line.allocatedQty;
    if (cleanRef?.lineItemNo?.trim()) {
      const itemMap = row.lineItemNos ?? (row.lineItemNos = {});
      if (!itemMap[prodKey]) {
        itemMap[prodKey] = cleanRef.lineItemNo.trim();
      }
    }
    const cleanPlant = normalizePlantCode(cleanRef?.plantCode);
    if (cleanPlant) {
      const pMap = row.plantCodes ?? (row.plantCodes = {});
      if (!pMap[prodKey]) {
        pMap[prodKey] = cleanPlant;
      }
      row.plantCode = summarizeRowPlants(pMap, row.quantities, row.plantCode || cleanPlant) || undefined;
    }
    const origMap = row.originalQuantities ?? (row.originalQuantities = {});
    origMap[prodKey] = (origMap[prodKey] || 0) + line.netPendingQty;
    if (!prodMap.has(prodKey)) {
      prodMap.set(prodKey, {
        key: prodKey,
        materialCode: line.materialCode,
        productDescription: line.productDescription,
      });
    }
  });

  if (orderedRows.length === 0 || prodMap.size === 0) return null;

  const { dateObj: now, isoString: effectiveDateIso } = resolveEffectiveDemandDateTime(
    params.demandDateIso
  );
  const demandId = buildUniqueDemandId(params.archive, vehNo, now);
  const usedCodes = new Set(
    params.archive.map((r) => (r.colorCode || '').trim().toUpperCase()).filter(Boolean)
  );
  const { code: colorCode, nextCounter } = nextUnusedColorCode(usedCodes, params.colorCounter);

  const products = Array.from(prodMap.values());
  const { rows: annotatedRows, multiSoRowCount } = annotateMultiSalesOrders(
    orderedRows.map((r) => ({ ...r, demandId, colorCode }))
  );

  const rawMatrix: DemandMatrixData = {
    demandId,
    colorCode,
    vehicleNo: vehNo,
    route: params.routeLabel || 'ALL',
    dateTime: effectiveDateIso,
    isMultiDemand: false,
    planChannel: orderedRows[0]?.channel || 'STANDARD',
    posCode: orderedRows.find((r) => r.posCode)?.posCode,
    products,
    rows: annotatedRows,
  };
  const matrix = enrichMatrixOrderMetadata(rawMatrix, params.cleanedData, params.archive);

  const overMap = computeOverOpenQtyMap(matrix, params.cleanedData, params.archive);

  const archiveRecords: ArchiveRecord[] = [];
  let idx = 0;
  for (const row of matrix.rows) {
    for (const prod of products) {
      const q = Number(row.quantities[prod.key]) || 0;
      if (q > 0) {
        idx += 1;
        const origPending = Number(row.originalQuantities?.[prod.key]) || q;
        archiveRecords.push({
          id: `${demandId}_rt_${idx}_${Math.random().toString(36).slice(2, 7)}`,
          demandId,
          dateTime: effectiveDateIso,
          vehicleNo: row.vehicleNo,
          route: row.route,
          agNo: row.agNo,
          drCode: row.drCode,
          salesOrder: row.salesOrder,
          partyName: row.partyName,
          materialCode: prod.materialCode,
          productDescription: prod.productDescription,
          lineItemNo: row.lineItemNos?.[prod.key],
          plantCode: row.plantCodes?.[prod.key] || row.plantCode,
          qty: q,
          status: 'Planned',
          sapObdNo: '',
          colorCode,
          channel: row.channel || 'STANDARD',
          posCode: row.posCode,
          isManual: false,
          orderDate: row.orderDate,
          distributionChannel: row.distributionChannel,
          originalPendingQty: origPending,
          shortageReason: origPending > q ? 'Route Plan FG Shortage / Cap' : undefined,
          unitRate: row.unitRates?.[prod.key],
          rateUnit: row.rateUnits?.[prod.key],
          salesman: row.salesman,
          salesManager: row.salesManager,
        });
      }
    }
  }

  return {
    matrix,
    archiveRecords,
    multiSoRowCount,
    overQtyCount: overMap.size,
    nextColorCounter: nextCounter,
  };
}

export function buildSampleFgStockFromPending(
  cleanedData: CleanedOrderRow[],
  mode: 'realistic' | 'full' = 'realistic'
): FgStockItem[] {
  const map = new Map<string, { code: string; desc: string; pendingQty: number }>();
  for (const row of cleanedData) {
    const code = (row.productCode || '').trim();
    if (!code) continue;
    const desc = (row.productDescription || '').trim() || code;
    const norm = normalizeSkuKey(code);
    const qty = Math.max(0, Number(row.openQuantity) || 0);
    const prev = map.get(norm);
    if (!prev) {
      map.set(norm, { code, desc, pendingQty: qty });
    } else {
      prev.pendingQty += qty;
    }
  }

  const nowIso = new Date().toISOString();
  const list: FgStockItem[] = [];
  let idx = 0;
  map.forEach((v) => {
    idx += 1;
    // In realistic mode, simulate real-world godown availability (~75% on some SKUs, 100% on others, 0 on last SKU if >=4 SKUs)
    let stockQty = v.pendingQty;
    if (mode === 'realistic') {
      if (idx % 5 === 0) stockQty = 0;
      else if (idx % 2 === 1) stockQty = Math.max(10, Math.round(v.pendingQty * 0.72));
      else stockQty = Math.round(v.pendingQty * 1.15);
    }
    list.push({
      id: `fg_${idx}_${Math.random().toString(36).slice(2, 6)}`,
      materialCode: v.code,
      productDescription: v.desc,
      stockQty,
      batchOrLocation: 'FG-MAIN',
      updatedAt: nowIso,
    });
  });
  return list;
}

/* =========================================================
   MANUAL DEMAND EXCEL PLANNING BUILDERS
   (Supports missing DR Code / Party Name & FG500014 mapping)
   ========================================================= */

export function createDemandFromManualExcel(params: {
  vehicleNo: string;
  route: string;
  channel: DispatchChannel;
  posCode: string;
  productColumns: ManualExcelProductCol[];
  rows: ManualExcelParsedRow[];
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  colorCounter: number;
  demandDateIso?: string;
}): {
  matrix: DemandMatrixData;
  archiveRecords: ArchiveRecord[];
  nextColorCounter: number;
} | null {
  const vehNo = params.vehicleNo.trim().toUpperCase();
  const activeRows = params.rows.filter((r) => r.included);
  if (!vehNo || activeRows.length === 0) return null;

  const prodMap = new Map<string, ProductColumn>();
  for (const col of params.productColumns) {
    const rawCode = (col.materialCode || '').trim() || 'FG500014';
    const lk = lookupProductDescription(rawCode, params.cleanedData, params.archive);
    const code = lk.canonicalCode || rawCode.toUpperCase();
    const desc =
      (col.productDescription || '').trim() ||
      lk.productDescription ||
      (code === 'FG500014' ? 'CUSTOM FEED (FG500014)' : code);
    const pKey = `${code.toUpperCase()}||${desc.toUpperCase()}`;
    if (!prodMap.has(pKey)) {
      prodMap.set(pKey, {
        key: pKey,
        materialCode: code,
        productDescription: desc,
      });
    }
  }

  const { dateObj: now, isoString: effectiveDateIso } = resolveEffectiveDemandDateTime(
    params.demandDateIso
  );
  const demandId = buildUniqueDemandId(params.archive, vehNo, now);
  const usedCodes = new Set(
    params.archive.map((r) => (r.colorCode || '').trim().toUpperCase()).filter(Boolean)
  );
  const { code: colorCode, nextCounter } = nextUnusedColorCode(usedCodes, params.colorCounter);

  const defaultRoute = params.route.trim();
  const globalPos = params.posCode.trim().toUpperCase();
  const orderedRows: DemandMatrixRow[] = [];
  const usedProdKeys = new Set<string>();

  activeRows.forEach((srcRow, idx) => {
    const quantities: Record<string, number> = {};
    let rowSum = 0;

    Object.entries(srcRow.quantities).forEach(([origKey, val]) => {
      const q = Math.max(0, Number(val) || 0);
      if (q <= 0) return;
      // Match origKey or fallback by materialCode if product column was renamed
      let targetProd = prodMap.get(origKey);
      if (!targetProd) {
        const origMat = origKey.split('||')[0] || '';
        for (const cand of prodMap.values()) {
          if (cand.materialCode.toUpperCase() === origMat.toUpperCase()) {
            targetProd = cand;
            break;
          }
        }
      }
      const finalKey = targetProd ? targetProd.key : origKey;
      if (!prodMap.has(finalKey)) {
        const [m = 'FG500014', d = 'CUSTOM FEED (FG500014)'] = finalKey.split('||');
        prodMap.set(finalKey, { key: finalKey, materialCode: m, productDescription: d });
      }
      quantities[finalKey] = (quantities[finalKey] || 0) + q;
      usedProdKeys.add(finalKey);
      rowSum += q;
    });

    if (rowSum <= 0) return;

    const agVal = srcRow.agNo.trim();
    const drVal = srcRow.drCode.trim().toUpperCase();
    const soVal = srcRow.salesOrder.trim().toUpperCase();
    const rPos = srcRow.posCode.trim().toUpperCase() || globalPos;
    const rowRoute = srcRow.route.trim() || defaultRoute;
    const partyVal =
      srcRow.partyName.trim() || (agVal ? `Agency ${agVal}` : drVal ? drVal : `Row ${srcRow.sr || idx + 1}`);

    const orderKey = `${drVal || 'NO_DR'}||${soVal || 'NO_SO'}||${agVal || idx + 1}||${partyVal}||${params.channel}||${rPos}||MANXLS_${idx + 1}`;
    const rowPlant = normalizePlantCode(srcRow.plantCode);
    const rowPlantCodes: Record<string, string> = {};
    if (rowPlant) {
      Object.keys(quantities).forEach((pk) => {
        if ((quantities[pk] || 0) > 0) rowPlantCodes[pk] = rowPlant;
      });
    }

    orderedRows.push({
      orderKey,
      seqIdx: orderedRows.length + 1,
      demandId,
      vehicleNo: (srcRow.vehicleNo || vehNo).trim().toUpperCase(),
      route: rowRoute,
      agNo: agVal,
      drCode: drVal,
      salesOrder: soVal,
      partyName: partyVal,
      colorCode,
      quantities,
      plantCode: rowPlant || undefined,
      plantCodes: Object.keys(rowPlantCodes).length > 0 ? rowPlantCodes : undefined,
      multiSoCount: 1,
      multiSoList: soVal ? [soVal] : [],
      channel: params.channel,
      posCode: rPos || undefined,
      isManual: true,
    });
  });

  const products = Array.from(prodMap.values()).filter((p) => usedProdKeys.has(p.key));
  if (orderedRows.length === 0 || products.length === 0) return null;

  const { rows: annotatedRows } = annotateMultiSalesOrders(orderedRows);
  const distinctRoutes = new Set(annotatedRows.map((r) => r.route.trim()).filter(Boolean));
  const resolvedRoute =
    defaultRoute ||
    (distinctRoutes.size === 1
      ? Array.from(distinctRoutes)[0]
      : distinctRoutes.size > 1
      ? 'MULTI'
      : 'ALL');

  const matrix: DemandMatrixData = {
    demandId,
    colorCode,
    vehicleNo: vehNo,
    route: resolvedRoute,
    dateTime: effectiveDateIso,
    isMultiDemand: false,
    planChannel: params.channel,
    posCode: globalPos || undefined,
    products,
    rows: annotatedRows,
  };

  const archiveRecords: ArchiveRecord[] = [];
  let seq = 0;
  for (const row of annotatedRows) {
    for (const prod of products) {
      const q = Number(row.quantities[prod.key]) || 0;
      if (q > 0) {
        seq += 1;
        archiveRecords.push({
          id: `${demandId}_mx_${seq}_${Math.random().toString(36).slice(2, 7)}`,
          demandId,
          dateTime: effectiveDateIso,
          vehicleNo: row.vehicleNo || vehNo,
          route: row.route,
          agNo: row.agNo,
          drCode: row.drCode,
          salesOrder: row.salesOrder,
          partyName: row.partyName,
          materialCode: prod.materialCode,
          productDescription: prod.productDescription,
          plantCode: row.plantCodes?.[prod.key] || row.plantCode,
          qty: q,
          status: 'Planned',
          sapObdNo: '',
          colorCode,
          channel: params.channel,
          posCode: params.channel === 'POS' ? row.posCode || globalPos || undefined : undefined,
          isManual: true,
        });
      }
    }
  }

  return {
    matrix,
    archiveRecords,
    nextColorCounter: nextCounter,
  };
}

export function appendManualExcelToMatrix(params: {
  matrix: DemandMatrixData;
  route: string;
  channel: DispatchChannel;
  posCode: string;
  productColumns: ManualExcelProductCol[];
  rows: ManualExcelParsedRow[];
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
}): {
  updatedMatrix: DemandMatrixData;
  addedRows: number;
  addedQty: number;
} | null {
  if (params.matrix.isMultiDemand) return null;
  const activeRows = params.rows.filter((r) => r.included);
  if (activeRows.length === 0) return null;

  const nextProducts = [...params.matrix.products];
  const prodMap = new Map<string, ProductColumn>(nextProducts.map((p) => [p.key, p]));

  for (const col of params.productColumns) {
    const rawCode = (col.materialCode || '').trim() || 'FG500014';
    const lk = lookupProductDescription(rawCode, params.cleanedData, params.archive);
    const code = lk.canonicalCode || rawCode.toUpperCase();
    const desc =
      (col.productDescription || '').trim() ||
      lk.productDescription ||
      (code === 'FG500014' ? 'CUSTOM FEED (FG500014)' : code);
    const pKey = `${code.toUpperCase()}||${desc.toUpperCase()}`;
    if (!prodMap.has(pKey)) {
      const pCol: ProductColumn = { key: pKey, materialCode: code, productDescription: desc };
      prodMap.set(pKey, pCol);
      nextProducts.push(pCol);
    }
  }

  const nextRows: DemandMatrixRow[] = params.matrix.rows.map((r) => ({
    ...r,
    quantities: { ...r.quantities },
  }));

  const defaultRoute = params.route.trim();
  const globalPos =
    params.channel === 'POS' ? (params.posCode || '').trim().toUpperCase() : '';
  let addedRows = 0;
  let addedQty = 0;

  activeRows.forEach((srcRow, idx) => {
    const quantities: Record<string, number> = {};
    let rowSum = 0;
    Object.entries(srcRow.quantities).forEach(([origKey, val]) => {
      const q = Math.max(0, Number(val) || 0);
      if (q <= 0) return;
      let targetProd = prodMap.get(origKey);
      if (!targetProd) {
        const origMat = origKey.split('||')[0] || '';
        for (const cand of prodMap.values()) {
          if (cand.materialCode.toUpperCase() === origMat.toUpperCase()) {
            targetProd = cand;
            break;
          }
        }
      }
      const finalKey = targetProd ? targetProd.key : origKey;
      if (!prodMap.has(finalKey)) {
        const [m = 'FG500014', d = 'CUSTOM FEED (FG500014)'] = finalKey.split('||');
        const pCol: ProductColumn = { key: finalKey, materialCode: m, productDescription: d };
        prodMap.set(finalKey, pCol);
        nextProducts.push(pCol);
      }
      quantities[finalKey] = (quantities[finalKey] || 0) + q;
      rowSum += q;
    });

    if (rowSum <= 0) return;

    const agVal = srcRow.agNo.trim();
    const drVal = srcRow.drCode.trim().toUpperCase();
    const soVal = srcRow.salesOrder.trim().toUpperCase();
    const rPos =
      params.channel === 'POS' ? srcRow.posCode.trim().toUpperCase() || globalPos : '';
    const partyVal =
      srcRow.partyName.trim() ||
      (agVal ? `Agency ${agVal}` : drVal ? drVal : `Row ${srcRow.sr || nextRows.length + 1}`);

    const rowPlant = normalizePlantCode(srcRow.plantCode);
    const rowPlantCodes: Record<string, string> = {};
    if (rowPlant) {
      Object.keys(quantities).forEach((pk) => {
        if ((quantities[pk] || 0) > 0) rowPlantCodes[pk] = rowPlant;
      });
    }

    nextRows.push({
      orderKey: `${drVal || 'NO_DR'}||${soVal || 'NO_SO'}||${agVal || nextRows.length + 1}||${partyVal}||${params.channel}||${rPos}||MANXLS_${idx + 1}`,
      seqIdx: nextRows.length + 1,
      demandId: params.matrix.demandId,
      vehicleNo: params.matrix.vehicleNo,
      route: srcRow.route.trim() || defaultRoute,
      agNo: agVal,
      drCode: drVal,
      salesOrder: soVal,
      partyName: partyVal,
      colorCode: params.matrix.colorCode,
      quantities,
      plantCode: rowPlant || undefined,
      plantCodes: Object.keys(rowPlantCodes).length > 0 ? rowPlantCodes : undefined,
      multiSoCount: 1,
      multiSoList: soVal ? [soVal] : [],
      channel: params.channel,
      posCode: rPos || undefined,
      isManual: true,
    });
    addedRows += 1;
    addedQty += rowSum;
  });

  if (addedQty <= 0) return null;

  const { rows: annotatedRows } = annotateMultiSalesOrders(nextRows);
  const distinctRoutes = new Set(annotatedRows.map((r) => r.route.trim()).filter(Boolean));
  const nextRoute =
    distinctRoutes.size === 1
      ? Array.from(distinctRoutes)[0]
      : distinctRoutes.size > 1
      ? 'MULTI'
      : params.matrix.route;

  return {
    updatedMatrix: {
      ...params.matrix,
      route: nextRoute,
      products: nextProducts,
      rows: annotatedRows,
    },
    addedRows,
    addedQty,
  };
}

export function syncManualEntryIntoPendingList(params: {
  cleanedData: CleanedOrderRow[];
  payload: ManualDemandEntryPayload;
  projectedArchive: ArchiveRecord[];
  isDeductedTarget?: boolean;
}): {
  nextCleanedData: CleanedOrderRow[];
  addedLines: number;
  updatedLines: number;
} {
  const prevIsDemo =
    params.cleanedData.length > 0 && params.cleanedData.every((r) => r.id.startsWith('smp_'));
  const nextCleaned: CleanedOrderRow[] = prevIsDemo
    ? []
    : params.cleanedData.map((r) => ({ ...r }));

  const drVal = params.payload.drCode.trim().toUpperCase();
  const agVal = extractAgency(params.payload.agNo, params.payload.partyName);
  const soVal = params.payload.salesOrder.trim().toUpperCase() || 'MANUAL';
  const posVal = params.payload.channel === 'POS' ? params.payload.posCode.trim().toUpperCase() : '';
  const partyVal =
    params.payload.partyName.trim() ||
    (posVal ? `POS ${posVal}` : drVal || (agVal ? `Agency ${agVal}` : 'Manual Party'));
  const routeVal = params.payload.route.trim().toUpperCase();
  const todayIso = localDateIso();

  // Compute non-deducted planned quantities across projectedArchive by planKey
  const plannedMap = buildPlannedQtyMap(params.projectedArchive);

  let addedLines = 0;
  let updatedLines = 0;

  params.payload.items.forEach((item, idx) => {
    const rawCode = (item.productCode || '').trim();
    const itemQty = Math.max(0, Number(item.qty) || 0);
    if (!rawCode || itemQty <= 0) return;

    const lookup = lookupProductDescription(rawCode, nextCleaned, params.projectedArchive);
    const canonicalCode = (lookup.canonicalCode || rawCode).toUpperCase();
    const resolvedDesc = (item.productDescription || lookup.productDescription || rawCode).trim();

    const planKey = buildOrderPlanKey(drVal, soVal, canonicalCode, agVal, posVal, partyVal);
    const totalPlanned = planKey ? plannedMap.get(planKey) || 0 : 0;

    // Locate matching rows already in cleanedData
    const matchingIndices: number[] = [];
    let existingOpenSum = 0;
    nextCleaned.forEach((row, rIdx) => {
      const rKey = buildOrderPlanKey(
        row.drCode,
        row.salesOrder,
        row.productCode,
        row.agency,
        row.posCode || '',
        row.partyName
      );
      if (planKey && rKey === planKey) {
        matchingIndices.push(rIdx);
        existingOpenSum += Math.max(0, Number(row.openQuantity) || 0);
      }
    });

    const targetOpenQty = params.isDeductedTarget ? 0 : Math.max(itemQty, totalPlanned);
    const distChanVal =
      params.payload.distributionChannel?.trim() ||
      (params.payload.channel === 'POS'
        ? 'POS'
        : params.payload.channel === 'OPEN_MARKET'
        ? 'Open Market'
        : params.payload.channel === 'SELF_PICKUP'
        ? 'Self Pickup'
        : 'Trade');

    const itemPlantVal = normalizePlantCode(item.plantCode || params.payload.plantCode);

    if (matchingIndices.length === 0) {
      nextCleaned.push({
        id: `manpend_${Date.now()}_${idx}_${Math.random().toString(36).slice(2, 6)}`,
        salesOrder: soVal,
        lineItemNo: item.lineItemNo?.trim() || undefined,
        drCode: drVal,
        partyName: partyVal,
        route: routeVal,
        agency: agVal,
        productCode: canonicalCode,
        productDescription: resolvedDesc,
        openQuantity: targetOpenQty,
        channel: params.payload.channel,
        posCode: posVal || undefined,
        distributionChannel: distChanVal,
        plantCode: itemPlantVal || undefined,
        orderDate: todayIso,
      });
      addedLines += 1;
    } else if (!params.isDeductedTarget && totalPlanned > existingOpenSum) {
      const deficit = totalPlanned - existingOpenSum;
      const firstIdx = matchingIndices[0];
      nextCleaned[firstIdx] = {
        ...nextCleaned[firstIdx],
        openQuantity: (Number(nextCleaned[firstIdx].openQuantity) || 0) + deficit,
        route: nextCleaned[firstIdx].route || routeVal,
        agency: nextCleaned[firstIdx].agency || agVal,
        partyName: nextCleaned[firstIdx].partyName || partyVal,
        lineItemNo: nextCleaned[firstIdx].lineItemNo || item.lineItemNo?.trim() || undefined,
        distributionChannel: nextCleaned[firstIdx].distributionChannel || distChanVal,
        plantCode: nextCleaned[firstIdx].plantCode || itemPlantVal || undefined,
      };
      updatedLines += 1;
    }
  });

  return {
    nextCleanedData: nextCleaned,
    addedLines,
    updatedLines,
  };
}

export function convertManualExcelToPendingRows(params: {
  route: string;
  channel: DispatchChannel;
  posCode: string;
  productColumns: ManualExcelProductCol[];
  rows: ManualExcelParsedRow[];
}): CleanedOrderRow[] {
  const prodLookup = new Map<string, ManualExcelProductCol>();
  for (const col of params.productColumns) {
    const key = `${col.materialCode.toUpperCase()}||${col.productDescription.toUpperCase()}`;
    if (!prodLookup.has(key)) prodLookup.set(key, col);
  }

  const out: CleanedOrderRow[] = [];
  const defaultRoute = params.route.trim();
  const globalPos = params.posCode.trim().toUpperCase();

  params.rows
    .filter((r) => r.included)
    .forEach((srcRow, rIdx) => {
      const agVal = srcRow.agNo.trim();
      const drVal = srcRow.drCode.trim().toUpperCase();
      const soVal = srcRow.salesOrder.trim().toUpperCase();
      const rPos = srcRow.posCode.trim().toUpperCase() || globalPos;
      const partyVal =
        srcRow.partyName.trim() ||
        (agVal ? `Agency ${agVal}` : drVal ? drVal : `Row ${srcRow.sr || rIdx + 1}`);
      const rowRoute = srcRow.route.trim() || defaultRoute;

      let lineIdx = 0;
      Object.entries(srcRow.quantities).forEach(([pKey, qtyVal]) => {
        const q = Math.max(0, Number(qtyVal) || 0);
        if (q <= 0) return;
        lineIdx += 1;
        const colMeta = prodLookup.get(pKey);
        const [fallbackMat = 'FG500014', fallbackDesc = 'CUSTOM FEED (FG500014)'] =
          pKey.split('||');
        out.push({
          id: `manxls_${Date.now()}_${rIdx}_${lineIdx}_${Math.random().toString(36).slice(2, 6)}`,
          salesOrder: soVal,
          drCode: drVal,
          partyName: partyVal,
          route: rowRoute,
          agency: agVal,
          productCode: colMeta?.materialCode || fallbackMat,
          productDescription: colMeta?.productDescription || fallbackDesc,
          openQuantity: q,
          channel: params.channel,
          posCode: rPos || undefined,
          plantCode: normalizePlantCode(srcRow.plantCode) || undefined,
        });
      });
    });

  return out;
}

/* =========================================================
   DATE NORMALIZATION HELPERS
   ========================================================= */

export function normalizeDateIso(raw?: string): string {
  const s = (raw || '').trim();
  if (!s) return '';
  if (/^\d{5}(?:\.\d+)?$/.test(s)) {
    const serial = Number(s);
    if (serial >= 35000 && serial <= 65000) {
      const utcMs = Math.round((serial - 25569) * 86400 * 1000);
      return new Date(utcMs).toISOString().slice(0, 10);
    }
  }
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) {
    return s.slice(0, 10);
  }
  const dmy = s.match(/^(\d{1,2})[./-](\d{1,2})[./-](\d{2,4})/);
  if (dmy) {
    const day = Number(dmy[1]);
    const month = Number(dmy[2]);
    let year = Number(dmy[3]);
    if (year < 100) year += 2000;
    if (month >= 1 && month <= 12 && day >= 1 && day <= 31) {
      return `${year}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
    }
  }
  const parsed = new Date(s);
  if (!Number.isNaN(parsed.getTime())) {
    return localDateIso(parsed);
  }
  return '';
}

export function computeDateDiffDays(startIso: string, endIso: string): number | null {
  const s = normalizeDateIso(startIso);
  const e = normalizeDateIso(endIso);
  if (!s || !e) return null;
  const ds = new Date(`${s}T00:00:00Z`);
  const de = new Date(`${e}T00:00:00Z`);
  if (Number.isNaN(ds.getTime()) || Number.isNaN(de.getTime())) return null;
  return Math.round((de.getTime() - ds.getTime()) / (1000 * 60 * 60 * 24));
}

export function computeOrderAgeDays(orderDate?: string): number | null {
  const iso = normalizeDateIso(orderDate);
  if (!iso) return null;
  const diff = computeDateDiffDays(iso, localDateIso());
  return diff !== null && diff >= 0 ? diff : null;
}

/* =========================================================
   FEATURE 1 & 6: LIVE QUICK INPUT PREVIEW + FG STOCK SHORTAGE
   ========================================================= */

export function collectAvailableOrderDatesForInput(params: {
  rawParties: string;
  routeFilter: string;
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  planMode?: QuickPlanMode;
  posCodeInput?: string;
  defaultBagWeightKg?: number;
  preDemandOverrides?: Record<string, PreDemandLineOverride>;
}): OrderDateOption[] {
  const routeFilter = (params.routeFilter || '').trim();
  const planMode: QuickPlanMode = params.planMode || 'ALL';
  const cleanPosInput = (params.posCodeInput || '').trim().toUpperCase();
  const rawSeqTokens = tokenizeInSequence(params.rawParties);
  const seqTokens =
    rawSeqTokens.length > 0 ? rawSeqTokens : cleanPosInput ? [cleanPosInput] : [];
  if (seqTokens.length === 0) return [];

  const bagKg = params.defaultBagWeightKg || 50;
  const alreadyPlanned = buildPlannedQtyMap(params.archive);
  const processedRowIds = new Set<string>();
  const dateMap = new Map<
    string,
    {
      dateIso: string;
      orders: Set<string>;
      totalBags: number;
      rawTotalBags: number;
      totalKg: number;
      partyMap: Map<
        string,
        {
          drCode: string;
          posCode?: string;
          partyName: string;
          orders: Set<string>;
          totalBags: number;
          totalKg: number;
        }
      >;
    }
  >();

  for (let seqIdx = 0; seqIdx < seqTokens.length; seqIdx++) {
    const tokenSpec = parseInlinePartyTokenSpec(seqTokens[seqIdx]);
    const kRaw = tokenSpec.baseToken.trim().toUpperCase();
    const kClean = kRaw.replace(/[\s-]+/g, '');
    const kDigits = extractDigits(kRaw);
    const inlineEvaluator = createInlineTokenEvaluator(tokenSpec);

    const tokenCandidates = params.cleanedData.filter((cleanRow) => {
      if (processedRowIds.has(cleanRow.id)) return false;
      const rawOpenQty = Number(cleanRow.openQuantity) || 0;
      if (rawOpenQty <= 0) return false;
      if (!routeMatches(cleanRow.route, routeFilter)) return false;
      return matchesPartyTokenForPlanMode(cleanRow, kRaw, kClean, kDigits, planMode);
    });
    const posModeOnlyPos =
      planMode === 'POS' &&
      !cleanPosInput &&
      tokenCandidates.some((r) => isPosOrderRow(r));
    const filteredCandidates = posModeOnlyPos
      ? tokenCandidates.filter((r) => isPosOrderRow(r))
      : tokenCandidates;

    for (const cleanRow of filteredCandidates) {
      if (processedRowIds.has(cleanRow.id)) continue;
      processedRowIds.add(cleanRow.id);
      const rawOpenQty = Number(cleanRow.openQuantity) || 0;
      if (rawOpenQty <= 0) continue;

      const drVal = (cleanRow.drCode || '').trim().toUpperCase();
      const agencyVal = (cleanRow.agency || '').trim().toUpperCase();
      const soVal = (cleanRow.salesOrder || '').trim().toUpperCase();
      const posVal = (cleanRow.posCode || '').trim().toUpperCase();
      const partyVal = (cleanRow.partyName || '').trim();
      const prodCodeVal = (cleanRow.productCode || '').trim();
      const prodDescVal = (cleanRow.productDescription || '').trim() || prodCodeVal;

      const planCheckKey = buildOrderPlanKey(
        drVal,
        soVal,
        prodCodeVal,
        agencyVal,
        posVal,
        partyVal
      );
      const alreadyQty = planCheckKey ? alreadyPlanned.get(planCheckKey) || 0 : 0;
      let availPendingQty = 0;
      if (alreadyQty >= rawOpenQty) {
        if (planCheckKey) alreadyPlanned.set(planCheckKey, alreadyQty - rawOpenQty);
      } else {
        availPendingQty = rawOpenQty - alreadyQty;
        if (planCheckKey) alreadyPlanned.set(planCheckKey, 0);
      }
      if (availPendingQty <= 0) continue;

      const inlineRes = inlineEvaluator.evaluateRow(
        availPendingQty,
        prodCodeVal,
        prodDescVal
      );
      if (!inlineRes.matched) continue;

      const lineOverride = params.preDemandOverrides?.[cleanRow.id];
      const isDeleted = Boolean(lineOverride?.deleted);
      const isIncluded = !isDeleted && (lineOverride ? lineOverride.included : true);
      const effectiveQty = isIncluded
        ? lineOverride?.qty !== undefined
          ? Math.max(0, Math.round(Number(lineOverride.qty) || 0))
          : inlineRes.qty
        : 0;

      const dateIso = normalizeDateIso(cleanRow.orderDate) || '__NO_DATE__';
      const { kg } = parseUnitWeightKg(prodDescVal, bagKg);
      let bucket = dateMap.get(dateIso);
      if (!bucket) {
        bucket = {
          dateIso,
          orders: new Set<string>(),
          totalBags: 0,
          rawTotalBags: 0,
          totalKg: 0,
          partyMap: new Map(),
        };
        dateMap.set(dateIso, bucket);
      }
      if (effectiveQty > 0) {
        if (soVal) bucket.orders.add(soVal);
        else bucket.orders.add(cleanRow.id);
      }
      bucket.rawTotalBags += inlineRes.qty;
      bucket.totalBags += effectiveQty;
      bucket.totalKg += effectiveQty * kg;

      const pKey = `${drVal}|${posVal}|${partyVal}`;
      let pBucket = bucket.partyMap.get(pKey);
      if (!pBucket) {
        pBucket = {
          drCode: drVal || agencyVal || '-',
          posCode: posVal || undefined,
          partyName: partyVal || drVal || 'Party',
          orders: new Set<string>(),
          totalBags: 0,
          totalKg: 0,
        };
        bucket.partyMap.set(pKey, pBucket);
      }
      if (effectiveQty > 0) {
        if (soVal) pBucket.orders.add(soVal);
        else pBucket.orders.add(cleanRow.id);
      }
      pBucket.totalBags += effectiveQty;
      pBucket.totalKg += effectiveQty * kg;
    }
  }

  return Array.from(dateMap.values())
    .sort((a, b) => {
      if (a.dateIso === '__NO_DATE__') return 1;
      if (b.dateIso === '__NO_DATE__') return -1;
      return a.dateIso.localeCompare(b.dateIso);
    })
    .map((b) => ({
      dateIso: b.dateIso,
      label: b.dateIso === '__NO_DATE__' ? 'No Order Date' : formatDisplayDate(b.dateIso),
      orderCount: b.orders.size,
      totalBags: b.totalBags,
      rawTotalBags: b.rawTotalBags,
      totalMt: Math.round((b.totalKg / 1000) * 100) / 100,
      partiesSummary: Array.from(b.partyMap.values()).map((p) => ({
        drCode: p.drCode,
        posCode: p.posCode,
        partyName: p.partyName,
        orderCount: p.orders.size,
        totalBags: p.totalBags,
        totalMt: Math.round((p.totalKg / 1000) * 100) / 100,
      })),
    }));
}

export function collectTokenOrderDateGroups(params: {
  rawParties: string;
  routeFilter: string;
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  planMode?: QuickPlanMode;
  posCodeInput?: string;
  defaultBagWeightKg?: number;
  preDemandOverrides?: Record<string, PreDemandLineOverride>;
}): QuickInputTokenOrderDateGroup[] {
  const routeFilter = (params.routeFilter || '').trim();
  const planMode: QuickPlanMode = params.planMode || 'ALL';
  const cleanPosInput = (params.posCodeInput || '').trim().toUpperCase();
  const rawSeqTokens = tokenizeInSequence(params.rawParties);
  const seqTokens =
    rawSeqTokens.length > 0 ? rawSeqTokens : cleanPosInput ? [cleanPosInput] : [];
  if (seqTokens.length === 0) return [];

  const bagKg = params.defaultBagWeightKg || 50;
  const alreadyPlanned = buildPlannedQtyMap(params.archive);
  const processedRowIds = new Set<string>();
  const groups: QuickInputTokenOrderDateGroup[] = [];
  const seenKeys = new Set<string>();

  for (let seqIdx = 0; seqIdx < seqTokens.length; seqIdx++) {
    const tokenSpec = parseInlinePartyTokenSpec(seqTokens[seqIdx]);
    const kRaw = tokenSpec.baseToken.trim().toUpperCase();
    const kClean = kRaw.replace(/[\s-]+/g, '');
    if (!kClean || seenKeys.has(kClean)) continue;
    const kDigits = extractDigits(kRaw);
    const inlineEvaluator = createInlineTokenEvaluator(tokenSpec);

    const tokenCandidates = params.cleanedData.filter((cleanRow) => {
      if (processedRowIds.has(cleanRow.id)) return false;
      const rawOpenQty = Number(cleanRow.openQuantity) || 0;
      if (rawOpenQty <= 0) return false;
      if (!routeMatches(cleanRow.route, routeFilter)) return false;
      return matchesPartyTokenForPlanMode(cleanRow, kRaw, kClean, kDigits, planMode);
    });
    const posModeOnlyPos =
      planMode === 'POS' &&
      !cleanPosInput &&
      tokenCandidates.some((r) => isPosOrderRow(r));
    const filteredCandidates = posModeOnlyPos
      ? tokenCandidates.filter((r) => isPosOrderRow(r))
      : tokenCandidates;

    const dateMap = new Map<
      string,
      {
        dateIso: string;
        orders: Set<string>;
        totalBags: number;
        rawTotalBags: number;
        totalKg: number;
        partyMap: Map<
          string,
          {
            drCode: string;
            posCode?: string;
            partyName: string;
            orders: Set<string>;
            totalBags: number;
            totalKg: number;
          }
        >;
      }
    >();
    let firstPartyName = '';
    let groupTotalBags = 0;
    let groupRawTotalBags = 0;
    let groupHasPos = kClean.startsWith('POS');

    for (const cleanRow of filteredCandidates) {
      if (processedRowIds.has(cleanRow.id)) continue;
      processedRowIds.add(cleanRow.id);
      const rawOpenQty = Number(cleanRow.openQuantity) || 0;
      if (rawOpenQty <= 0) continue;

      const drVal = (cleanRow.drCode || '').trim().toUpperCase();
      const agencyVal = (cleanRow.agency || '').trim().toUpperCase();
      const soVal = (cleanRow.salesOrder || '').trim().toUpperCase();
      const posVal = (cleanRow.posCode || '').trim().toUpperCase();
      const partyVal = (cleanRow.partyName || '').trim();
      const prodCodeVal = (cleanRow.productCode || '').trim();
      const prodDescVal = (cleanRow.productDescription || '').trim() || prodCodeVal;

      const planCheckKey = buildOrderPlanKey(
        drVal,
        soVal,
        prodCodeVal,
        agencyVal,
        posVal,
        partyVal
      );
      const alreadyQty = planCheckKey ? alreadyPlanned.get(planCheckKey) || 0 : 0;
      let availPendingQty = 0;
      if (alreadyQty >= rawOpenQty) {
        if (planCheckKey) alreadyPlanned.set(planCheckKey, alreadyQty - rawOpenQty);
      } else {
        availPendingQty = rawOpenQty - alreadyQty;
        if (planCheckKey) alreadyPlanned.set(planCheckKey, 0);
      }
      if (availPendingQty <= 0) continue;

      const inlineRes = inlineEvaluator.evaluateRow(
        availPendingQty,
        prodCodeVal,
        prodDescVal
      );
      if (!inlineRes.matched) continue;

      const lineOverride = params.preDemandOverrides?.[cleanRow.id];
      const isDeleted = Boolean(lineOverride?.deleted);
      const isIncluded = !isDeleted && (lineOverride ? lineOverride.included : true);
      const effectiveQty = isIncluded
        ? lineOverride?.qty !== undefined
          ? Math.max(0, Math.round(Number(lineOverride.qty) || 0))
          : inlineRes.qty
        : 0;

      if (!firstPartyName && partyVal) firstPartyName = partyVal;
      if (isPosOrderRow(cleanRow)) groupHasPos = true;
      groupRawTotalBags += inlineRes.qty;
      groupTotalBags += effectiveQty;

      const dateIso = normalizeDateIso(cleanRow.orderDate) || '__NO_DATE__';
      const { kg } = parseUnitWeightKg(prodDescVal, bagKg);
      let bucket = dateMap.get(dateIso);
      if (!bucket) {
        bucket = {
          dateIso,
          orders: new Set<string>(),
          totalBags: 0,
          rawTotalBags: 0,
          totalKg: 0,
          partyMap: new Map(),
        };
        dateMap.set(dateIso, bucket);
      }
      if (effectiveQty > 0) {
        if (soVal) bucket.orders.add(soVal);
        else bucket.orders.add(cleanRow.id);
      }
      bucket.rawTotalBags += inlineRes.qty;
      bucket.totalBags += effectiveQty;
      bucket.totalKg += effectiveQty * kg;

      const pKey = `${drVal}|${posVal}|${partyVal}`;
      let pBucket = bucket.partyMap.get(pKey);
      if (!pBucket) {
        pBucket = {
          drCode: drVal || agencyVal || '-',
          posCode: posVal || undefined,
          partyName: partyVal || drVal || 'Party',
          orders: new Set<string>(),
          totalBags: 0,
          totalKg: 0,
        };
        bucket.partyMap.set(pKey, pBucket);
      }
      if (effectiveQty > 0) {
        if (soVal) pBucket.orders.add(soVal);
        else pBucket.orders.add(cleanRow.id);
      }
      pBucket.totalBags += effectiveQty;
      pBucket.totalKg += effectiveQty * kg;
    }

    if (dateMap.size === 0) continue;
    seenKeys.add(kClean);

    const dates: OrderDateOption[] = Array.from(dateMap.values())
      .sort((a, b) => {
        if (a.dateIso === '__NO_DATE__') return 1;
        if (b.dateIso === '__NO_DATE__') return -1;
        return a.dateIso.localeCompare(b.dateIso);
      })
      .map((b) => ({
        dateIso: b.dateIso,
        label: b.dateIso === '__NO_DATE__' ? 'No Order Date' : formatDisplayDate(b.dateIso),
        orderCount: b.orders.size,
        totalBags: b.totalBags,
        rawTotalBags: b.rawTotalBags,
        totalMt: Math.round((b.totalKg / 1000) * 100) / 100,
        partiesSummary: Array.from(b.partyMap.values()).map((p) => ({
          drCode: p.drCode,
          posCode: p.posCode,
          partyName: p.partyName,
          orderCount: p.orders.size,
          totalBags: p.totalBags,
          totalMt: Math.round((p.totalKg / 1000) * 100) / 100,
        })),
      }));

    groups.push({
      tokenKey: kClean,
      rawToken: kRaw,
      displayLabel: firstPartyName ? `${kRaw} · ${firstPartyName}` : kRaw,
      isPos: groupHasPos,
      dates,
      totalBags: groupTotalBags,
      rawTotalBags: groupRawTotalBags,
    });
  }

  return groups;
}

export function previewQuickInputDemand(params: {
  rawParties: string;
  routeFilter: string;
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  fgStock: FgStockItem[];
  fgDeductionMode?: FgDeductionMode;
  fgBaselineAt?: string;
  planMode?: QuickPlanMode;
  posCodeInput?: string;
  orderDateFilter?: string[];
  tokenOrderDates?: Record<string, string[]>;
  defaultBagWeightKg?: number;
  preDemandOverrides?: Record<string, PreDemandLineOverride>;
}): QuickInputPreviewResult {
  const routeFilter = (params.routeFilter || '').trim();
  const planMode: QuickPlanMode = params.planMode || 'ALL';
  const cleanPosInput = (params.posCodeInput || '').trim().toUpperCase();
  const rawSeqTokens = tokenizeInSequence(params.rawParties);
  const seqTokens =
    rawSeqTokens.length > 0 ? rawSeqTokens : cleanPosInput ? [cleanPosInput] : [];

  if (seqTokens.length === 0) {
    return {
      tokenCount: 0,
      matchedPartiesCount: 0,
      matchedOrderLines: 0,
      totalQty: 0,
      totalMt: 0,
      unmatchedTokens: [],
      variantBreakdown: [],
      shortVariantCount: 0,
      totalShortQty: 0,
      orderLines: [],
    };
  }

  const dateFilterSet =
    params.orderDateFilter && params.orderDateFilter.length > 0
      ? new Set(params.orderDateFilter.map((d) => d.trim()).filter(Boolean))
      : null;

  const tokenDateSets = new Map<string, Set<string>>();
  if (params.tokenOrderDates) {
    for (const [tk, list] of Object.entries(params.tokenOrderDates)) {
      const normK = tk.trim().toUpperCase().replace(/[\s-]+/g, '');
      const cleanList = Array.isArray(list) ? list.map((x) => x.trim()).filter(Boolean) : [];
      if (normK && cleanList.length > 0) {
        tokenDateSets.set(normK, new Set(cleanList));
      }
    }
  }

  const bagWeightKg = params.defaultBagWeightKg || 50;
  const fgMode: FgDeductionMode = params.fgDeductionMode || 'UNPUNCHED';
  const alreadyPlanned = buildPlannedQtyMap(params.archive);
  const processedRowIds = new Set<string>();
  const partyKeys = new Set<string>();
  const unmatchedTokens: string[] = [];
  const orderLines: QuickInputPreviewOrderLine[] = [];

  const variantAgg = new Map<
    string,
    { materialCode: string; productDescription: string; unitWeightKg: number; demandQty: number }
  >();
  const plantQtyMap = new Map<string, number>();
  const distQtyMap = new Map<string, number>();

  let matchedOrderLines = 0;
  let totalQty = 0;
  let totalKg = 0;

  for (let seqIdx = 0; seqIdx < seqTokens.length; seqIdx++) {
    const tokenSpec = parseInlinePartyTokenSpec(seqTokens[seqIdx]);
    const kRaw = tokenSpec.baseToken.trim().toUpperCase();
    const kClean = kRaw.replace(/[\s-]+/g, '');
    const kDigits = extractDigits(kRaw);
    const inlineEvaluator = createInlineTokenEvaluator(tokenSpec);
    let tokenMatchedAny = false;

    const tokenBaseCandidates = params.cleanedData.filter((cleanRow) => {
      if (processedRowIds.has(cleanRow.id)) return false;
      const rawOpenQty = Number(cleanRow.openQuantity) || 0;
      if (rawOpenQty <= 0) return false;
      if (!routeMatches(cleanRow.route, routeFilter)) return false;
      return matchesPartyTokenForPlanMode(cleanRow, kRaw, kClean, kDigits, planMode);
    });
    const perTokenDateSet = tokenDateSets.get(kClean);
    const effectiveTokenDateSet = perTokenDateSet
      ? perTokenDateSet
      : dateFilterSet &&
        tokenBaseCandidates.some((cleanRow) => {
          const rowDateKey = normalizeDateIso(cleanRow.orderDate) || '__NO_DATE__';
          return dateFilterSet.has(rowDateKey);
        })
      ? dateFilterSet
      : null;
    const tokenCandidates = effectiveTokenDateSet
      ? tokenBaseCandidates.filter((cleanRow) => {
          const rowDateKey = normalizeDateIso(cleanRow.orderDate) || '__NO_DATE__';
          return effectiveTokenDateSet.has(rowDateKey);
        })
      : tokenBaseCandidates;
    const posModeOnlyPos =
      planMode === 'POS' &&
      !cleanPosInput &&
      tokenCandidates.some((r) => isPosOrderRow(r));
    const filteredCandidates = posModeOnlyPos
      ? tokenCandidates.filter((r) => isPosOrderRow(r))
      : tokenCandidates;

    for (const cleanRow of filteredCandidates) {
      if (processedRowIds.has(cleanRow.id)) continue;
      const rawOpenQty = Number(cleanRow.openQuantity) || 0;
      if (rawOpenQty <= 0) continue;

      const drVal = (cleanRow.drCode || '').trim().toUpperCase();
      const agencyVal = (cleanRow.agency || '').trim().toUpperCase();
      const soVal = (cleanRow.salesOrder || '').trim().toUpperCase();
      const posVal = (cleanRow.posCode || '').trim().toUpperCase();
      const partyVal = (cleanRow.partyName || '').trim();
      const prodCodeVal = (cleanRow.productCode || '').trim();
      const prodDescVal = (cleanRow.productDescription || '').trim() || prodCodeVal;

      if (true) {
        processedRowIds.add(cleanRow.id);
        tokenMatchedAny = true;

        const planCheckKey = buildOrderPlanKey(
          drVal,
          soVal,
          prodCodeVal,
          agencyVal,
          posVal,
          partyVal
        );
        const alreadyQty = planCheckKey ? alreadyPlanned.get(planCheckKey) || 0 : 0;
        let availPendingQty = 0;
        if (alreadyQty >= rawOpenQty) {
          if (planCheckKey) alreadyPlanned.set(planCheckKey, alreadyQty - rawOpenQty);
          availPendingQty = 0;
        } else {
          availPendingQty = rawOpenQty - alreadyQty;
          if (planCheckKey) alreadyPlanned.set(planCheckKey, 0);
        }

        if (availPendingQty > 0) {
          const inlineRes = inlineEvaluator.evaluateRow(
            availPendingQty,
            prodCodeVal,
            prodDescVal
          );
          if (!inlineRes.matched) {
            continue;
          }
          const lineOverride = params.preDemandOverrides?.[cleanRow.id];
          const isDeleted = Boolean(lineOverride?.deleted);
          const isIncluded = !isDeleted && (lineOverride ? lineOverride.included : true);
          const effectiveQty = isIncluded
            ? lineOverride?.qty !== undefined
              ? Math.max(0, Math.round(Number(lineOverride.qty) || 0))
              : inlineRes.qty
            : 0;
          const ag = extractAgency(agencyVal, partyVal);
          const { kg } = parseUnitWeightKg(prodDescVal, bagWeightKg);
          const cleanPlant = normalizePlantCode(cleanRow.plantCode);
          const cleanDist = (cleanRow.distributionChannel || '').trim().toUpperCase();
          const rowIsPos = isPosOrderRow(cleanRow);
          const isExplicitPosToken =
            /^POS[\s\-_]*[A-Z0-9]*$/i.test(kClean) && kClean.startsWith('POS');
          const cleanPosNoSpace = cleanPosInput.replace(/[\s-]+/g, '');
          const matchesCleanPosInput =
            Boolean(cleanPosNoSpace) &&
            (posVal.replace(/[\s-]+/g, '') === cleanPosNoSpace ||
              drVal.replace(/[\s-]+/g, '') === cleanPosNoSpace ||
              kClean === cleanPosNoSpace);
          const rowChannel: DispatchChannel = rowIsPos
            ? 'POS'
            : isExplicitPosToken
            ? 'POS'
            : cleanRow.channel && cleanRow.channel !== 'POS'
            ? cleanRow.channel
            : planMode !== 'ALL' && planMode !== 'POS'
            ? planMode
            : cleanRow.channel ||
              (planMode === 'POS' && matchesCleanPosInput ? 'POS' : 'STANDARD');
          const rowPos =
            rowChannel === 'POS'
              ? posVal || (matchesCleanPosInput ? cleanPosInput : '')
              : '';

          orderLines.push({
            lineId: cleanRow.id,
            seqIdx: seqIdx + 1,
            token: seqTokens[seqIdx],
            drCode: drVal,
            agNo: ag,
            posCode: rowPos || undefined,
            partyName: partyVal,
            route: (cleanRow.route || '').trim(),
            salesOrder: soVal,
            lineItemNo: cleanRow.lineItemNo?.trim() || undefined,
            orderDate: cleanRow.orderDate,
            plantCode: cleanPlant || undefined,
            distributionChannel: cleanDist || undefined,
            materialCode: prodCodeVal,
            productDescription: prodDescVal,
            unitWeightKg: kg,
            maxAvailQty: availPendingQty,
            effectiveQty,
            included: isIncluded && effectiveQty > 0,
            deleted: isDeleted,
            channel: rowChannel,
          });

          if (isIncluded && effectiveQty > 0) {
            matchedOrderLines += 1;
            totalQty += effectiveQty;
            partyKeys.add(drVal || ag || partyVal);
            totalKg += effectiveQty * kg;

            const normSku = normalizeSkuKey(prodCodeVal);
            const prev = variantAgg.get(normSku);
            if (!prev) {
              variantAgg.set(normSku, {
                materialCode: prodCodeVal,
                productDescription: prodDescVal,
                unitWeightKg: kg,
                demandQty: effectiveQty,
              });
            } else {
              prev.demandQty += effectiveQty;
            }
            if (cleanPlant) {
              plantQtyMap.set(cleanPlant, (plantQtyMap.get(cleanPlant) || 0) + effectiveQty);
            }
            if (cleanDist) {
              distQtyMap.set(cleanDist, (distQtyMap.get(cleanDist) || 0) + effectiveQty);
            }
          }
        }
      }
    }

    if (!tokenMatchedAny) {
      unmatchedTokens.push(seqTokens[seqIdx]);
    }
  }

  const { byExactCode, byNormalizedCode, hasFgMaster } = buildFgStockMaps(params.fgStock);
  const committedBySku = buildCommittedFgBySku(params.archive, fgMode, undefined, {
    fgStock: params.fgStock,
    fgBaselineAt: params.fgBaselineAt,
  });

  const variantBreakdown: VariantShortageInfo[] = Array.from(variantAgg.entries())
    .map(([normSku, v]) => {
      const codeUp = v.materialCode.trim().toUpperCase();
      const skuFound = hasFgMaster && (byExactCode.has(codeUp) || byNormalizedCode.has(normSku));
      const fgTotalStock = hasFgMaster ? (skuFound ? byNormalizedCode.get(normSku) ?? 0 : 0) : null;
      const fgCommittedOther = committedBySku.get(normSku) || 0;
      const fgNetBalance = fgTotalStock === null ? null : fgTotalStock - fgCommittedOther;
      const fgAvailableForDemand =
        fgNetBalance === null ? null : Math.max(0, fgNetBalance);
      const shortageQty =
        fgAvailableForDemand === null ? 0 : Math.max(0, v.demandQty - fgAvailableForDemand);

      return {
        materialCode: v.materialCode,
        productDescription: v.productDescription,
        unitWeightKg: v.unitWeightKg,
        demandQty: v.demandQty,
        fgTotalStock,
        fgCommittedOther,
        fgAvailableForDemand,
        fgNetBalance,
        shortageQty,
        isShort: fgAvailableForDemand !== null && shortageQty > 0,
      };
    })
    .sort((a, b) => b.shortageQty - a.shortageQty || b.demandQty - a.demandQty);

  const shortVariants = variantBreakdown.filter((v) => v.isShort);
  const totalShortQty = shortVariants.reduce((s, v) => s + v.shortageQty, 0);

  const plantBreakdown = Array.from(plantQtyMap.entries())
    .sort((a, b) => a[0].localeCompare(b[0], undefined, { numeric: true }))
    .map(([plantCode, qty]) => ({ plantCode, qty }));
  const distChannelBreakdown = Array.from(distQtyMap.entries())
    .sort((a, b) => a[0].localeCompare(b[0], undefined, { numeric: true }))
    .map(([distChannel, qty]) => ({ distChannel, qty }));

  return {
    tokenCount: seqTokens.length,
    matchedPartiesCount: partyKeys.size,
    matchedOrderLines,
    totalQty,
    totalMt: Math.round((totalKg / 1000) * 1000) / 1000,
    unmatchedTokens,
    variantBreakdown,
    shortVariantCount: shortVariants.length,
    totalShortQty,
    plantBreakdown,
    distChannelBreakdown,
    orderLines,
  };
}

export function computeMatrixVariantShortages(params: {
  matrix: DemandMatrixData | null;
  fgStock: FgStockItem[];
  archive: ArchiveRecord[];
  fgDeductionMode?: FgDeductionMode;
  fgBaselineAt?: string;
  defaultBagWeightKg?: number;
}): VariantShortageInfo[] {
  if (!params.matrix || params.matrix.rows.length === 0 || params.fgStock.length === 0) {
    return [];
  }
  const bagWeightKg = params.defaultBagWeightKg || 50;
  const fgMode: FgDeductionMode = params.fgDeductionMode || 'UNPUNCHED';
  const { byExactCode, byNormalizedCode } = buildFgStockMaps(params.fgStock);
  const excludedDemandIds: string | Set<string> = params.matrix.isMultiDemand
    ? new Set(
        params.matrix.rows
          .map((r) => (r.demandId || '').trim().toUpperCase())
          .filter(Boolean)
      )
    : params.matrix.demandId;
  const committedOther = buildCommittedFgBySku(
    params.archive,
    fgMode,
    excludedDemandIds,
    {
      fgStock: params.fgStock,
      fgBaselineAt: params.fgBaselineAt,
    }
  );

  const prodTotals = new Map<
    string,
    { materialCode: string; productDescription: string; demandQty: number }
  >();

  for (const prod of params.matrix.products) {
    let sum = 0;
    for (const row of params.matrix.rows) {
      sum += Number(row.quantities[prod.key]) || 0;
    }
    if (sum <= 0) continue;
    const norm = normalizeSkuKey(prod.materialCode);
    const prev = prodTotals.get(norm);
    if (!prev) {
      prodTotals.set(norm, {
        materialCode: prod.materialCode,
        productDescription: prod.productDescription,
        demandQty: sum,
      });
    } else {
      prev.demandQty += sum;
    }
  }

  const isMatrixPunched =
    !params.matrix.isMultiDemand &&
    params.archive.some(
      (r) =>
        r.demandId.trim().toUpperCase() === params.matrix!.demandId.trim().toUpperCase() &&
        (Boolean((r.sapObdNo || '').trim()) ||
          (r.status || '').trim().toUpperCase().includes('PUNCHED'))
    );

  return Array.from(prodTotals.entries())
    .map(([normSku, v]) => {
      const codeUp = v.materialCode.trim().toUpperCase();
      const found = byExactCode.has(codeUp) || byNormalizedCode.has(normSku);
      const fgTotalStock = found ? byNormalizedCode.get(normSku) ?? 0 : 0;
      const otherCommitted = committedOther.get(normSku) || 0;
      const fgNetBalance = fgTotalStock - otherCommitted;
      const fgAvailableForDemand = Math.max(0, fgNetBalance);
      // Once OBD is punched for this demand, active minus/shortage is cleared;
      // historical creation-time shortage identity is displayed from demandMeta.createdShortVariants.
      const shortageQty = isMatrixPunched ? 0 : Math.max(0, v.demandQty - fgAvailableForDemand);
      const { kg } = parseUnitWeightKg(v.productDescription, bagWeightKg);
      return {
        materialCode: v.materialCode,
        productDescription: v.productDescription,
        unitWeightKg: kg,
        demandQty: v.demandQty,
        fgTotalStock,
        fgCommittedOther: otherCommitted,
        fgAvailableForDemand,
        fgNetBalance,
        shortageQty,
        isShort: !isMatrixPunched && shortageQty > 0,
      };
    })
    .sort((a, b) => b.shortageQty - a.shortageQty || b.demandQty - a.demandQty);
}

/**
 * Captures the permanent identity of variants that were SHORT (minus) at the time
 * a demand was created (or right before OBD is punched), so even after OBD clears
 * the active minus balance, the demand retains which variants were originally short.
 */
export function computeCreatedShortVariantsSnapshot(params: {
  records: ArchiveRecord[];
  fgStock: FgStockItem[];
  archive: ArchiveRecord[];
  excludeDemandId?: string;
  fgDeductionMode?: FgDeductionMode;
  fgBaselineAt?: string;
}): CreatedShortVariantSnapshot[] {
  if (!params.records.length || !params.fgStock.length) return [];
  const fgMode: FgDeductionMode = params.fgDeductionMode || 'UNPUNCHED';
  const { byExactCode, byNormalizedCode } = buildFgStockMaps(params.fgStock);
  const committedOther = buildCommittedFgBySku(
    params.archive,
    fgMode,
    params.excludeDemandId,
    {
      fgStock: params.fgStock,
      fgBaselineAt: params.fgBaselineAt,
    }
  );

  const bySku = new Map<
    string,
    { materialCode: string; productDescription: string; demandQty: number }
  >();
  for (const r of params.records) {
    const qty = Math.max(0, Number(r.qty) || 0);
    if (qty <= 0) continue;
    const norm = normalizeSkuKey(r.materialCode || '');
    if (!norm) continue;
    const prev = bySku.get(norm);
    if (!prev) {
      bySku.set(norm, {
        materialCode: r.materialCode,
        productDescription: r.productDescription || r.materialCode,
        demandQty: qty,
      });
    } else {
      prev.demandQty += qty;
    }
  }

  const nowIso = new Date().toISOString();
  const shortList: CreatedShortVariantSnapshot[] = [];
  bySku.forEach((v, normSku) => {
    const codeUp = v.materialCode.trim().toUpperCase();
    const found = byExactCode.has(codeUp) || byNormalizedCode.has(normSku);
    const fgTotalStock = found ? byNormalizedCode.get(normSku) ?? 0 : 0;
    const otherCommitted = committedOther.get(normSku) || 0;
    const availQty = Math.max(0, fgTotalStock - otherCommitted);
    const shortQty = Math.max(0, v.demandQty - availQty);
    if (shortQty > 0) {
      shortList.push({
        materialCode: v.materialCode,
        productDescription: v.productDescription,
        demandQty: v.demandQty,
        availQty,
        shortQty,
        recordedAt: nowIso,
      });
    }
  });
  return shortList.sort((a, b) => b.shortQty - a.shortQty || b.demandQty - a.demandQty);
}

/* =========================================================
   FEATURE 3: PARTIAL / REDUCED MATERIAL DETAILS BUILDER
   ========================================================= */

export function buildPartialReducedMaterialRows(
  cleanedData: CleanedOrderRow[],
  archive: ArchiveRecord[]
): {
  rows: PartialMaterialRow[];
  materialSummaries: PartialMaterialSummary[];
  totalOriginalQty: number;
  totalPlannedQty: number;
  totalReducedQty: number;
} {
  // Build lookup of current Cleaned_Data open qty per orderPlanKey
  const cleanOpenMap = new Map<string, number>();
  for (const row of cleanedData) {
    const k = buildOrderPlanKey(
      row.drCode,
      row.salesOrder,
      row.productCode,
      row.agency,
      row.posCode || '',
      row.partyName
    );
    if (k) {
      cleanOpenMap.set(k, (cleanOpenMap.get(k) || 0) + (Number(row.openQuantity) || 0));
    }
  }

  // Group archive records by orderPlanKey so we know total planned across all demands for each order line
  const totalPlannedByKey = new Map<string, number>();
  for (const rec of archive) {
    if (isArchiveDeducted(rec)) continue;
    const k = buildOrderPlanKey(
      rec.drCode,
      rec.salesOrder,
      rec.materialCode,
      rec.agNo,
      rec.posCode || '',
      rec.partyName
    );
    if (k) {
      totalPlannedByKey.set(k, (totalPlannedByKey.get(k) || 0) + (Number(rec.qty) || 0));
    }
  }

  const rows: PartialMaterialRow[] = [];
  const matAgg = new Map<string, PartialMaterialSummary>();
  let sr = 0;

  for (const rec of archive) {
    const plannedQty = Number(rec.qty) || 0;
    const k = buildOrderPlanKey(
      rec.drCode,
      rec.salesOrder,
      rec.materialCode,
      rec.agNo,
      rec.posCode || '',
      rec.partyName
    );

    const explicitOrig = Number(rec.originalPendingQty) || 0;
    let baselineOrig = explicitOrig > plannedQty ? explicitOrig : 0;
    let reason = rec.shortageReason || '';

    // Also inspect active Cleaned_Data pending qty if line was partially allocated vs SAP open qty
    if (!baselineOrig && k && !isArchiveDeducted(rec)) {
      const sapOpen = cleanOpenMap.get(k) || 0;
      const totalPlannedForLine = totalPlannedByKey.get(k) || plannedQty;
      if (sapOpen > totalPlannedForLine && sapOpen > 0) {
        baselineOrig = sapOpen;
        if (!reason) reason = 'Partial Allocation vs SAP Open';
      }
    }

    if (baselineOrig > plannedQty) {
      const reducedQty = baselineOrig - plannedQty;
      const shortagePct = Math.round((reducedQty / baselineOrig) * 100);
      sr += 1;
      rows.push({
        sr,
        recordId: rec.id,
        demandId: rec.demandId,
        colorCode: rec.colorCode,
        dateTime: rec.dateTime,
        vehicleNo: rec.vehicleNo,
        route: rec.route,
        agNo: rec.agNo,
        drCode: rec.drCode,
        salesOrder: rec.salesOrder,
        partyName: rec.partyName,
        materialCode: rec.materialCode,
        productDescription: rec.productDescription,
        originalPendingQty: baselineOrig,
        plannedQty,
        reducedQty,
        shortagePct,
        reason: reason || (plannedQty === 0 ? 'Removed / Zeroed in Demand' : 'Manual Qty Reduction'),
        status: rec.status || 'Planned',
        channel: rec.channel,
      });

      const mKey = `${rec.materialCode.toUpperCase()}||${rec.productDescription.toUpperCase()}`;
      const prev = matAgg.get(mKey);
      if (!prev) {
        matAgg.set(mKey, {
          materialCode: rec.materialCode,
          productDescription: rec.productDescription,
          affectedLines: 1,
          totalOriginalQty: baselineOrig,
          totalPlannedQty: plannedQty,
          totalReducedQty: reducedQty,
        });
      } else {
        prev.affectedLines += 1;
        prev.totalOriginalQty += baselineOrig;
        prev.totalPlannedQty += plannedQty;
        prev.totalReducedQty += reducedQty;
      }
    }
  }

  const materialSummaries = Array.from(matAgg.values()).sort(
    (a, b) => b.totalReducedQty - a.totalReducedQty
  );
  const totalOriginalQty = rows.reduce((s, r) => s + r.originalPendingQty, 0);
  const totalPlannedQty = rows.reduce((s, r) => s + r.plannedQty, 0);
  const totalReducedQty = rows.reduce((s, r) => s + r.reducedQty, 0);

  return {
    rows,
    materialSummaries,
    totalOriginalQty,
    totalPlannedQty,
    totalReducedQty,
  };
}

/* =========================================================
   FEATURE 7: DAILY DISPATCH REGISTER (DASHBOARD, SUMMARY, DETAILS)
   ========================================================= */

function resolveDistributionLabel(
  distChannel?: string,
  channel?: DispatchChannel,
  posCode?: string
): { label: string; normalizedChannel: DispatchChannel } {
  const raw = (distChannel || '').trim();
  const chan: DispatchChannel = channel || 'STANDARD';
  if (raw) {
    return { label: raw, normalizedChannel: chan };
  }
  if (chan === 'POS') {
    return { label: posCode ? `POS (${posCode})` : 'POS Counter', normalizedChannel: 'POS' };
  }
  if (chan === 'OPEN_MARKET') {
    return { label: 'Open Market', normalizedChannel: 'OPEN_MARKET' };
  }
  if (chan === 'SELF_PICKUP') {
    return { label: 'Self Pickup (Ex-Factory)', normalizedChannel: 'SELF_PICKUP' };
  }
  return { label: 'Dealer / Standard', normalizedChannel: 'STANDARD' };
}

export function buildDailyDispatchRegister(
  cleanedData: CleanedOrderRow[],
  archive: ArchiveRecord[],
  defaultBagWeightKg = 50
): DispatchRegisterResult {
  // Index Cleaned_Data metadata by orderPlanKey for orderDate / distributionChannel lookup
  const cleanOrderMetaMap = new Map<
    string,
    { orderDate: string; distributionChannel: string; route: string }
  >();
  const cleanOpenByKey = new Map<
    string,
    {
      row: CleanedOrderRow;
      totalOpen: number;
    }
  >();

  for (const row of cleanedData) {
    const k = buildOrderPlanKey(
      row.drCode,
      row.salesOrder,
      row.productCode,
      row.agency,
      row.posCode || '',
      row.partyName
    );
    if (!k) continue;
    const oDate = normalizeDateIso(row.orderDate);
    if (!cleanOrderMetaMap.has(k)) {
      cleanOrderMetaMap.set(k, {
        orderDate: oDate,
        distributionChannel: (row.distributionChannel || '').trim(),
        route: (row.route || '').trim(),
      });
    }
    const curOpen = Math.max(0, Number(row.openQuantity) || 0);
    if (curOpen > 0) {
      const existing = cleanOpenByKey.get(k);
      if (!existing) {
        cleanOpenByKey.set(k, { row, totalOpen: curOpen });
      } else {
        existing.totalOpen += curOpen;
      }
    }
  }

  const activePlannedByKey = buildPlannedQtyMap(archive);
  const details: DispatchRegisterDetailRow[] = [];

  // 1. Add every planned / dispatched archive record
  for (const rec of archive) {
    const qty = Math.max(0, Number(rec.qty) || 0);
    if (qty <= 0) continue;

    const k = buildOrderPlanKey(
      rec.drCode,
      rec.salesOrder,
      rec.materialCode,
      rec.agNo,
      rec.posCode || '',
      rec.partyName
    );
    const cleanMeta = k ? cleanOrderMetaMap.get(k) : undefined;
    const orderDate = normalizeDateIso(rec.orderDate || cleanMeta?.orderDate || '');
    const dispatchDate = normalizeDateIso(rec.dateTime);
    const tatDays = orderDate && dispatchDate ? computeDateDiffDays(orderDate, dispatchDate) : null;

    const { kg } = parseUnitWeightKg(
      rec.productDescription || rec.materialCode,
      defaultBagWeightKg
    );
    const mt = Math.round(((qty * kg) / 1000) * 1000) / 1000;

    const isDispatched =
      Boolean((rec.sapObdNo || '').trim()) ||
      (rec.status || '').toUpperCase().includes('PUNCHED') ||
      isArchiveDeducted(rec);
    const registerStatus: RegisterLineStatus = isDispatched ? 'DISPATCHED' : 'PLANNED';

    const dist = resolveDistributionLabel(
      rec.distributionChannel || cleanMeta?.distributionChannel,
      rec.channel,
      rec.posCode
    );

    const origQty = Math.max(qty, Number(rec.originalPendingQty) || qty);
    const origMt = Math.round(((origQty * kg) / 1000) * 1000) / 1000;

    details.push({
      sr: 0,
      route: (rec.route || cleanMeta?.route || 'UNASSIGNED').trim() || 'UNASSIGNED',
      distributionLabel: dist.label,
      channel: dist.normalizedChannel,
      orderDate,
      dispatchDate,
      tatDays,
      vehicleNo: (rec.vehicleNo || '').trim().toUpperCase(),
      demandId: rec.demandId,
      colorCode: rec.colorCode,
      sapObdNo: rec.sapObdNo || '',
      drCode: rec.drCode || '',
      agNo: rec.agNo || '',
      salesOrder: rec.salesOrder || '',
      partyName: rec.partyName || '',
      materialCode: rec.materialCode || '',
      productDescription: rec.productDescription || '',
      orderQty: isDispatched ? origQty : qty,
      dispatchedQty: qty,
      pendingQty: 0,
      orderMt: isDispatched ? origMt : mt,
      dispatchedMt: mt,
      pendingMt: 0,
      registerStatus,
      demandStatus: rec.status || 'Planned',
    });
  }

  // 2. Add every remaining unplanned SAP Pending Order balance from Cleaned_Data
  cleanOpenByKey.forEach(({ row, totalOpen }, k) => {
    const alreadyActive = activePlannedByKey.get(k) || 0;
    const remOpen = Math.max(0, totalOpen - alreadyActive);
    if (remOpen <= 0) return;

    const { kg } = parseUnitWeightKg(row.productDescription || row.productCode, defaultBagWeightKg);
    const remMt = Math.round(((remOpen * kg) / 1000) * 1000) / 1000;
    const orderDate = normalizeDateIso(row.orderDate);
    const todayIso = localDateIso();
    const agingDays = orderDate ? computeDateDiffDays(orderDate, todayIso) : null;
    const dist = resolveDistributionLabel(row.distributionChannel, row.channel, row.posCode);

    details.push({
      sr: 0,
      route: (row.route || '').trim() || 'UNASSIGNED',
      distributionLabel: dist.label,
      channel: dist.normalizedChannel,
      orderDate,
      dispatchDate: '',
      tatDays: agingDays,
      vehicleNo: '-',
      demandId: '',
      colorCode: '',
      sapObdNo: '',
      drCode: row.drCode || '',
      agNo: extractAgency(row.agency, row.partyName),
      salesOrder: row.salesOrder || '',
      partyName: row.partyName || '',
      materialCode: row.productCode || '',
      productDescription: row.productDescription || row.productCode || '',
      orderQty: remOpen,
      dispatchedQty: 0,
      pendingQty: remOpen,
      orderMt: remMt,
      dispatchedMt: 0,
      pendingMt: remMt,
      registerStatus: 'PENDING',
      demandStatus: 'Open Pending',
    });
  });

  // Sort: Dispatched/Planned newest first, then Pending oldest orderDate first
  details.sort((a, b) => {
    const rank = (s: RegisterLineStatus) => (s === 'PENDING' ? 2 : s === 'PLANNED' ? 1 : 0);
    const ra = rank(a.registerStatus);
    const rb = rank(b.registerStatus);
    if (ra !== rb) return ra - rb;
    if (a.dispatchDate && b.dispatchDate && a.dispatchDate !== b.dispatchDate) {
      return b.dispatchDate.localeCompare(a.dispatchDate);
    }
    return (a.route || '').localeCompare(b.route || '');
  });

  details.forEach((d, idx) => {
    d.sr = idx + 1;
  });

  // Build summaries helper
  const aggregateSummary = (
    keyFn: (row: DispatchRegisterDetailRow) => { groupKey: string; route: string; distributionLabel: string }
  ): DispatchRegisterSummaryRow[] => {
    const map = new Map<
      string,
      {
        route: string;
        distributionLabel: string;
        orderLineCount: number;
        demands: Set<string>;
        vehicles: Set<string>;
        totalOrderQty: number;
        dispatchedQty: number;
        pendingQty: number;
        totalOrderMt: number;
        dispatchedMt: number;
        pendingMt: number;
        tatSum: number;
        tatCount: number;
      }
    >();

    for (const d of details) {
      const { groupKey, route, distributionLabel } = keyFn(d);
      let bucket = map.get(groupKey);
      if (!bucket) {
        bucket = {
          route,
          distributionLabel,
          orderLineCount: 0,
          demands: new Set(),
          vehicles: new Set(),
          totalOrderQty: 0,
          dispatchedQty: 0,
          pendingQty: 0,
          totalOrderMt: 0,
          dispatchedMt: 0,
          pendingMt: 0,
          tatSum: 0,
          tatCount: 0,
        };
        map.set(groupKey, bucket);
      }
      bucket.orderLineCount += 1;
      if (d.demandId) bucket.demands.add(d.demandId);
      if (d.vehicleNo && d.vehicleNo !== '-') bucket.vehicles.add(d.vehicleNo);
      bucket.totalOrderQty += d.dispatchedQty + d.pendingQty;
      bucket.dispatchedQty += d.dispatchedQty;
      bucket.pendingQty += d.pendingQty;
      bucket.totalOrderMt += d.dispatchedMt + d.pendingMt;
      bucket.dispatchedMt += d.dispatchedMt;
      bucket.pendingMt += d.pendingMt;
      if (d.registerStatus !== 'PENDING' && d.tatDays !== null && d.tatDays >= 0) {
        bucket.tatSum += d.tatDays;
        bucket.tatCount += 1;
      }
    }

    return Array.from(map.entries())
      .map(([groupKey, b]) => ({
        groupKey,
        route: b.route,
        distributionLabel: b.distributionLabel,
        orderLineCount: b.orderLineCount,
        demandCount: b.demands.size,
        vehicleCount: b.vehicles.size,
        totalOrderQty: b.totalOrderQty,
        dispatchedQty: b.dispatchedQty,
        pendingQty: b.pendingQty,
        totalOrderMt: Math.round(b.totalOrderMt * 1000) / 1000,
        dispatchedMt: Math.round(b.dispatchedMt * 1000) / 1000,
        pendingMt: Math.round(b.pendingMt * 1000) / 1000,
        dispatchPct:
          b.totalOrderQty > 0 ? Math.round((b.dispatchedQty / b.totalOrderQty) * 100) : 0,
        avgTatDays:
          b.tatCount > 0 ? Math.round((b.tatSum / b.tatCount) * 10) / 10 : null,
      }))
      .sort((a, b) => b.totalOrderQty - a.totalOrderQty);
  };

  const routeSummary = aggregateSummary((d) => ({
    groupKey: d.route,
    route: d.route,
    distributionLabel: 'ALL',
  }));
  const distributionSummary = aggregateSummary((d) => ({
    groupKey: d.distributionLabel,
    route: 'ALL',
    distributionLabel: d.distributionLabel,
  }));
  const routeDistributionSummary = aggregateSummary((d) => ({
    groupKey: `${d.route}||${d.distributionLabel}`,
    route: d.route,
    distributionLabel: d.distributionLabel,
  }));

  // Date-wise trend (Actual Order Date vs Dispatch Date)
  const dateMap = new Map<
    string,
    { ordersCreatedQty: number; dispatchedQty: number; dispatchedMt: number; vehicles: Set<string> }
  >();
  for (const d of details) {
    if (d.orderDate) {
      const e = dateMap.get(d.orderDate) || {
        ordersCreatedQty: 0,
        dispatchedQty: 0,
        dispatchedMt: 0,
        vehicles: new Set<string>(),
      };
      e.ordersCreatedQty += d.dispatchedQty + d.pendingQty;
      dateMap.set(d.orderDate, e);
    }
    if (d.dispatchDate && d.dispatchedQty > 0) {
      const e = dateMap.get(d.dispatchDate) || {
        ordersCreatedQty: 0,
        dispatchedQty: 0,
        dispatchedMt: 0,
        vehicles: new Set<string>(),
      };
      e.dispatchedQty += d.dispatchedQty;
      e.dispatchedMt += d.dispatchedMt;
      if (d.vehicleNo && d.vehicleNo !== '-') e.vehicles.add(d.vehicleNo);
      dateMap.set(d.dispatchDate, e);
    }
  }
  const dateTrends: DispatchRegisterDateTrend[] = Array.from(dateMap.entries())
    .sort((a, b) => a[0].localeCompare(b[0]))
    .map(([date, info]) => ({
      date,
      ordersCreatedQty: info.ordersCreatedQty,
      dispatchedQty: info.dispatchedQty,
      dispatchedMt: Math.round(info.dispatchedMt * 1000) / 1000,
      vehicleCount: info.vehicles.size,
    }));

  const totalDispatchedQty = details.reduce((s, d) => s + d.dispatchedQty, 0);
  const totalPendingQty = details.reduce((s, d) => s + d.pendingQty, 0);
  const totalOrderQty = totalDispatchedQty + totalPendingQty;
  const totalDispatchedMt =
    Math.round(details.reduce((s, d) => s + d.dispatchedMt, 0) * 1000) / 1000;
  const totalPendingMt = Math.round(details.reduce((s, d) => s + d.pendingMt, 0) * 1000) / 1000;
  const totalOrderMt = Math.round((totalDispatchedMt + totalPendingMt) * 1000) / 1000;
  const overallDispatchPct =
    totalOrderQty > 0 ? Math.round((totalDispatchedQty / totalOrderQty) * 100) : 0;

  const vehSet = new Set(details.map((d) => d.vehicleNo).filter((v) => v && v !== '-'));
  const demSet = new Set(details.map((d) => d.demandId).filter(Boolean));
  const tatRows = details.filter(
    (d) => d.registerStatus !== 'PENDING' && d.tatDays !== null && d.tatDays >= 0
  );
  const avgTatDays =
    tatRows.length > 0
      ? Math.round((tatRows.reduce((s, d) => s + (d.tatDays || 0), 0) / tatRows.length) * 10) / 10
      : null;

  const agingBuckets: Array<{ bucketId: AgeingBucketId; label: string }> = [
    { bucketId: '0_1', label: '0-1 Days (Fresh)' },
    { bucketId: '2_3', label: '2-3 Days' },
    { bucketId: '4_7', label: '4-7 Days' },
    { bucketId: '7_PLUS', label: '7+ Days Overdue' },
    { bucketId: 'NO_DATE', label: 'No Order Date' },
  ];
  const agingMap = new Map<
    AgeingBucketId,
    { label: string; pendingQty: number; pendingMt: number; orderKeys: Set<string>; rowCount: number }
  >();
  for (const def of agingBuckets) {
    agingMap.set(def.bucketId, {
      label: def.label,
      pendingQty: 0,
      pendingMt: 0,
      orderKeys: new Set<string>(),
      rowCount: 0,
    });
  }
  for (const d of details) {
    if (d.registerStatus !== 'PENDING' || d.pendingQty <= 0) continue;
    let bId: AgeingBucketId = 'NO_DATE';
    if (d.tatDays !== null && !Number.isNaN(d.tatDays)) {
      if (d.tatDays <= 1) bId = '0_1';
      else if (d.tatDays <= 3) bId = '2_3';
      else if (d.tatDays <= 7) bId = '4_7';
      else bId = '7_PLUS';
    }
    const entry = agingMap.get(bId)!;
    entry.pendingQty += d.pendingQty;
    entry.pendingMt += d.pendingMt;
    entry.rowCount += 1;
    if (d.salesOrder) entry.orderKeys.add(d.salesOrder);
    else if (d.drCode) entry.orderKeys.add(`${d.drCode}::${d.materialCode}`);
  }
  const ageingSummary: DispatchAgeingBucket[] = agingBuckets.map((def) => {
    const e = agingMap.get(def.bucketId)!;
    return {
      bucketId: def.bucketId,
      label: def.label,
      pendingQty: e.pendingQty,
      pendingMt: Math.round(e.pendingMt * 1000) / 1000,
      orderCount: e.orderKeys.size,
      rowCount: e.rowCount,
    };
  });

  return {
    totalOrderQty,
    totalDispatchedQty,
    totalPendingQty,
    totalOrderMt,
    totalDispatchedMt,
    totalPendingMt,
    overallDispatchPct,
    totalVehicles: vehSet.size,
    totalDemands: demSet.size,
    avgTatDays,
    ageingSummary,
    routeSummary,
    distributionSummary,
    routeDistributionSummary,
    dateTrends,
    details,
  };
}

/* =========================================================
   SAP VL01N / VL10 GRID PASTE + .VBS SCRIPT + PARTY DISPATCH SUMMARY
   ========================================================= */

export function buildSapVl01nGridText(
  matrix: DemandMatrixData,
  materialSlocs: Record<string, string> = {}
): string {
  const rows: string[] = [];
  rows.push(['Sales Order', 'Item No', 'Dist. Chl', 'Plant', 'Material Code', 'Delivery Qty', 'SLoc', 'Party / AG'].join('\t'));
  matrix.rows.forEach((row) => {
    matrix.products.forEach((prod) => {
      const q = Number(row.quantities[prod.key]) || 0;
      if (q <= 0) return;
      const matUp = prod.materialCode.trim().toUpperCase();
      const norm = normalizeSkuKey(matUp);
      const sloc = materialSlocs[matUp] || materialSlocs[norm] || 'FG01';
      rows.push(
        [
          row.salesOrder || '',
          row.lineItemNos?.[prod.key] || '',
          row.distributionChannel ||
            formatDispatchChannelLabel(
              row.channel || (matrix.planChannel !== 'POS' ? matrix.planChannel : 'STANDARD'),
              row.channel === 'POS' ? row.posCode : undefined
            ),
          row.plantCodes?.[prod.key] || row.plantCode || '',
          prod.materialCode || '',
          String(q),
          sloc,
          row.agNo ? `AG ${row.agNo} - ${row.partyName}` : row.partyName,
        ].join('\t')
      );
    });
  });
  return rows.join('\n');
}

export function buildSapVl01nVbsScript(
  matrix: DemandMatrixData,
  materialSlocs: Record<string, string> = {}
): string {
  const safe = (val: string) => (val || '').replace(/"/g, '""').trim();
  const soMap = new Map<
    string,
    Array<{ materialCode: string; qty: number; sloc: string; partyName: string }>
  >();

  matrix.rows.forEach((row) => {
    const so = (row.salesOrder || '').trim();
    if (!so) return;
    matrix.products.forEach((prod) => {
      const q = Number(row.quantities[prod.key]) || 0;
      if (q <= 0) return;
      const matUp = prod.materialCode.trim().toUpperCase();
      const sloc = materialSlocs[matUp] || materialSlocs[normalizeSkuKey(matUp)] || 'FG01';
      if (!soMap.has(so)) soMap.set(so, []);
      soMap.get(so)!.push({
        materialCode: prod.materialCode.trim(),
        qty: q,
        sloc,
        partyName: row.partyName,
      });
    });
  });

  const lines: string[] = [
    `' GaadiDispatch SAP GUI Scripting Helper (VL01N Collective / Reference SO)`,
    `' Vehicle: ${safe(matrix.vehicleNo)} | Demand ID: ${safe(matrix.demandId)} | Route: ${safe(matrix.route)}`,
    `' Instructions: SAP GUI mein login karke Easy Access par rahein, fir is .vbs file par double-click karein.`,
    `Option Explicit`,
    `Dim SapGuiAuto, application, connection, session`,
    `Set SapGuiAuto = GetObject("SAPGUI")`,
    `Set application = SapGuiAuto.GetScriptingEngine`,
    `Set connection = application.Children(0)`,
    `Set session = connection.Children(0)`,
    ``,
    `Dim soList, soIdx, itemData`,
    `' Unique Sales Orders for ${safe(matrix.vehicleNo)}:`,
  ];

  const uniqueSos = Array.from(soMap.keys());
  if (uniqueSos.length === 0) {
    lines.push(`MsgBox "No Sales Orders found in this Demand (${safe(matrix.demandId)}).", vbExclamation, "GaadiDispatch SAP Helper"`);
    return lines.join('\r\n');
  }

  lines.push(`' Note: Below macro opens VL01N for each Sales Order sequentially & copies lines summary`);
  uniqueSos.forEach((so, idx) => {
    const items = soMap.get(so) || [];
    const summaryStr = items.map((it) => `${it.materialCode}:${it.qty}(${it.sloc})`).join(', ');
    lines.push(`' --- Order ${idx + 1}: SO ${safe(so)} | ${safe(items[0]?.partyName || '')} -> ${safe(summaryStr)} ---`);
  });

  lines.push(``);
  lines.push(`Sub OpenVL01NForOrder(soNumber, summaryText)`);
  lines.push(`  session.findById("wnd[0]/tbar[0]/okcd").text = "/nVL01N"`);
  lines.push(`  session.findById("wnd[0]").sendVKey 0`);
  lines.push(`  On Error Resume Next`);
  lines.push(`  session.findById("wnd[0]/usr/ctxtLIKP-VBELN").text = soNumber`);
  lines.push(`  On Error GoTo 0`);
  lines.push(`  MsgBox "Loaded SO " & soNumber & " in VL01N." & vbCrLf & "Check items: " & summaryText & vbCrLf & "Verify Pick Qty & click Post Goods Issue / Save.", vbInformation, "GaadiDispatch SAP Punch"`);
  lines.push(`End Sub`);
  lines.push(``);

  uniqueSos.forEach((so) => {
    const items = soMap.get(so) || [];
    const summaryStr = items.map((it) => `${it.materialCode} x ${it.qty} (${it.sloc})`).join(' | ');
    lines.push(`Call OpenVL01NForOrder("${safe(so)}", "${safe(summaryStr)}")`);
  });

  return lines.join('\r\n');
}

export function buildPartyTransporterDispatchSummary(params: {
  matrix: DemandMatrixData;
  meta?: DemandLogisticsMeta;
  obdNo?: string;
  defaultBagWeightKg?: number;
}): string {
  const { matrix, meta, obdNo, defaultBagWeightKg = 50 } = params;
  const weight = computeMatrixWeightSummary(matrix, defaultBagWeightKg, meta?.truckCapacityMt || 0);
  const nowStr = new Date().toLocaleTimeString('en-IN', { hour: '2-digit', minute: '2-digit' });
  const partyList = matrix.rows
    .map((r, i) => {
      const rowTotal = matrix.products.reduce((s, p) => s + (Number(r.quantities[p.key]) || 0), 0);
      if (rowTotal <= 0) return null;
      return `${i + 1}. ${r.partyName} (${r.agNo ? `AG ${r.agNo}` : r.drCode}) — ${rowTotal} bags`;
    })
    .filter((x): x is string => Boolean(x));

  const lines: string[] = [
    `*DISPATCH UPDATE — ${matrix.vehicleNo}*`,
    `Demand ID: ${matrix.demandId} (${matrix.colorCode}) | Route: ${matrix.route || 'ALL'}`,
    obdNo ? `SAP OBD / Bill No: *${obdNo}*` : 'SAP OBD Status: Planned / In Process',
    `Total Load: *${weight.totalBags} Bags (${weight.totalMt.toFixed(2)} MT)*`,
    meta?.driverName || meta?.driverMobile
      ? `Driver: ${meta?.driverName || '—'} ${meta?.driverMobile ? `(${meta.driverMobile})` : ''}`
      : 'Driver: —',
    meta?.transporterName ? `Transporter: ${meta.transporterName}` : '',
    meta?.lrChallanNo ? `Gate Pass / LR: ${meta.lrChallanNo}` : '',
    `Dispatch Stage: ${meta?.dockStage || 'PLANNED'} · Time: ${nowStr}`,
    `----------------------------------`,
    `*Parties Covered (${partyList.length}):*`,
    ...partyList,
  ].filter(Boolean);

  return lines.join('\n');
}

function collectPlannedVehiclesForKey(
  archive: ArchiveRecord[],
  matcher: (rec: ArchiveRecord) => boolean
): Array<{ vehicleNo: string; demandId: string; qty: number }> {
  const byVehDemand = new Map<string, { vehicleNo: string; demandId: string; qty: number }>();
  for (const rec of archive) {
    if (isArchiveDeducted(rec)) continue;
    const qty = Number(rec.qty) || 0;
    if (qty <= 0) continue;
    if (!matcher(rec)) continue;
    const veh = (rec.vehicleNo || '—').trim();
    const did = (rec.demandId || '').trim();
    const k = `${veh.toUpperCase()}||${did.toUpperCase()}`;
    const prev = byVehDemand.get(k);
    if (prev) {
      prev.qty += qty;
    } else {
      byVehDemand.set(k, { vehicleNo: veh, demandId: did, qty });
    }
  }
  return Array.from(byVehDemand.values()).sort((a, b) => b.qty - a.qty);
}

export function diagnoseQuickInputTokens(params: {
  rawParties: string;
  routeFilter: string;
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  planMode?: QuickPlanMode;
  posCodeInput?: string;
}): QuickInputTokenDiagnostic[] {
  const routeFilter = (params.routeFilter || '').trim();
  const planMode: QuickPlanMode = params.planMode || 'ALL';
  const cleanPosInput = (params.posCodeInput || '').trim().toUpperCase();
  const rawSeqTokens = tokenizeInSequence(params.rawParties);
  const seqTokens =
    rawSeqTokens.length > 0 ? rawSeqTokens : cleanPosInput ? [cleanPosInput] : [];

  if (seqTokens.length === 0) return [];

  const alreadyPlanned = buildPlannedQtyMap(params.archive);
  const processedRowIds = new Set<string>();
  const results: QuickInputTokenDiagnostic[] = [];

  for (const rawTok of seqTokens) {
    const tokenSpec = parseInlinePartyTokenSpec(rawTok);
    const kRaw = tokenSpec.baseToken.trim().toUpperCase();
    const kClean = kRaw.replace(/[\s-]+/g, '');
    const kDigits = extractDigits(kRaw);

    const activeCandidates = params.cleanedData.filter((cleanRow) => {
      if ((Number(cleanRow.openQuantity) || 0) <= 0) return false;
      if (!routeMatches(cleanRow.route, routeFilter)) return false;
      return matchesPartyTokenForPlanMode(cleanRow, kRaw, kClean, kDigits, planMode);
    });

    const posModeOnlyPos =
      planMode === 'POS' &&
      !cleanPosInput &&
      activeCandidates.some((r) => isPosOrderRow(r));
    const filteredCandidates = posModeOnlyPos
      ? activeCandidates.filter((r) => isPosOrderRow(r))
      : activeCandidates;

    if (filteredCandidates.length > 0) {
      let sapOpenQty = 0;
      let availableQty = 0;
      const soSet = new Set<string>();
      const dateSet = new Set<string>();
      const rowKeySet = new Set<string>();
      let firstParty = '';
      let firstDr = '';
      let firstRoute = '';

      for (const cleanRow of filteredCandidates) {
        const rawOpenQty = Number(cleanRow.openQuantity) || 0;
        if (rawOpenQty <= 0) continue;
        if (processedRowIds.has(cleanRow.id)) continue;
        processedRowIds.add(cleanRow.id);

        if (!firstParty && cleanRow.partyName) firstParty = cleanRow.partyName.trim();
        if (!firstDr && cleanRow.drCode) firstDr = cleanRow.drCode.trim();
        if (!firstRoute && cleanRow.route) firstRoute = cleanRow.route.trim();
        if (cleanRow.salesOrder?.trim()) soSet.add(cleanRow.salesOrder.trim());
        const dIso = normalizeDateIso(cleanRow.orderDate);
        if (dIso) dateSet.add(formatDisplayDate(dIso));

        const drVal = (cleanRow.drCode || '').trim().toUpperCase();
        const agencyVal = (cleanRow.agency || '').trim().toUpperCase();
        const soVal = (cleanRow.salesOrder || '').trim().toUpperCase();
        const posVal = (cleanRow.posCode || '').trim().toUpperCase();
        const partyVal = (cleanRow.partyName || '').trim();
        const prodCodeVal = (cleanRow.productCode || '').trim();

        const planCheckKey = buildOrderPlanKey(
          drVal,
          soVal,
          prodCodeVal,
          agencyVal,
          posVal,
          partyVal
        );
        if (planCheckKey) rowKeySet.add(planCheckKey);

        const alreadyQty = planCheckKey ? alreadyPlanned.get(planCheckKey) || 0 : 0;
        let availPendingQty = 0;
        if (alreadyQty >= rawOpenQty) {
          if (planCheckKey) alreadyPlanned.set(planCheckKey, alreadyQty - rawOpenQty);
          availPendingQty = 0;
        } else {
          availPendingQty = rawOpenQty - alreadyQty;
          if (planCheckKey) alreadyPlanned.set(planCheckKey, 0);
        }

        sapOpenQty += rawOpenQty;
        availableQty += availPendingQty;
      }

      const plannedInVehicles = collectPlannedVehiclesForKey(params.archive, (rec) => {
        const rk = buildOrderPlanKey(
          rec.drCode,
          rec.salesOrder,
          rec.materialCode,
          rec.agNo,
          rec.posCode || '',
          rec.partyName
        );
        return Boolean(rk && rowKeySet.has(rk));
      });

      const plannedQty = Math.max(0, sapOpenQty - availableQty);
      const status: QuickInputTokenStatus =
        availableQty > 0 ? 'READY' : 'ALREADY_PLANNED';

      const blockedReasons: string[] = [];
      if (status === 'ALREADY_PLANNED') {
        const vehList = plannedInVehicles
          .slice(0, 3)
          .map((v) => `${v.vehicleNo} (${v.qty})`)
          .join(', ');
        blockedReasons.push(
          vehList
            ? `Pura order pehle se planned hai: ${vehList}`
            : 'SAP Pending ka pura open qty pehle hi Demand Archive me planned ho chuka hai'
        );
      }

      results.push({
        token: rawTok,
        status,
        matchedPartyName: firstParty || undefined,
        matchedDrCode: firstDr || undefined,
        matchedRoute: firstRoute || undefined,
        matchedSalesOrders: Array.from(soSet),
        matchedOrderDates: Array.from(dateSet),
        sapOpenQty,
        plannedQty,
        availableQty,
        plannedInVehicles,
        blockedReasons,
      });
      continue;
    }

    // Fallback 1: check Cleaned_Data ignoring routeFilter and planMode restrictions
    const looseCleanedMatches = params.cleanedData.filter((cleanRow) => {
      if ((Number(cleanRow.openQuantity) || 0) <= 0) return false;
      return matchesPartyToken(
        (cleanRow.drCode || '').trim().toUpperCase(),
        (cleanRow.agency || '').trim().toUpperCase(),
        (cleanRow.salesOrder || '').trim().toUpperCase(),
        (cleanRow.partyName || '').trim(),
        kRaw,
        kClean,
        kDigits,
        (cleanRow.posCode || '').trim().toUpperCase(),
        (cleanRow.altDrCode || '').trim().toUpperCase(),
        true
      );
    });

    if (looseCleanedMatches.length > 0) {
      const reasons = new Set<string>();
      const routesSet = new Set<string>();
      const soSet = new Set<string>();
      const dateSet = new Set<string>();
      const rowKeySet = new Set<string>();
      let sapOpenQty = 0;

      for (const r of looseCleanedMatches) {
        sapOpenQty += Number(r.openQuantity) || 0;
        if (r.route?.trim()) routesSet.add(r.route.trim());
        if (r.salesOrder?.trim()) soSet.add(r.salesOrder.trim());
        const dIso = normalizeDateIso(r.orderDate);
        if (dIso) dateSet.add(formatDisplayDate(dIso));
        const pk = buildOrderPlanKey(
          r.drCode,
          r.salesOrder,
          r.productCode,
          r.agency,
          r.posCode || '',
          r.partyName
        );
        if (pk) rowKeySet.add(pk);

        if (routeFilter && routeFilter.toUpperCase() !== 'ALL' && !routeMatches(r.route, routeFilter)) {
          reasons.add(
            `Route mismatch: Order route "${r.route || '—'}" hai, active filter "${routeFilter}" laga hai`
          );
        } else if (!matchesPartyTokenForPlanMode(r, kRaw, kClean, kDigits, planMode)) {
          if (isPosOrderRow(r) && planMode !== 'POS') {
            reasons.add(
              `Ye POS order hai (${r.posCode || 'POS'}) — Quick Mode "POS" choose karein ya POS/SO no daalein`
            );
          } else {
            reasons.add(`Quick Mode "${planMode}" filter is order ko exclude kar raha hai`);
          }
        }
      }

      if (reasons.size === 0) {
        reasons.add('Ye order pehle typed token ke saath already merge ho chuka hai');
      }

      const plannedInVehicles = collectPlannedVehiclesForKey(params.archive, (rec) => {
        const rk = buildOrderPlanKey(
          rec.drCode,
          rec.salesOrder,
          rec.materialCode,
          rec.agNo,
          rec.posCode || '',
          rec.partyName
        );
        return Boolean(rk && rowKeySet.has(rk));
      });

      results.push({
        token: rawTok,
        status: 'FILTERED_OUT',
        matchedPartyName: looseCleanedMatches[0].partyName?.trim() || undefined,
        matchedDrCode: looseCleanedMatches[0].drCode?.trim() || undefined,
        matchedRoute: Array.from(routesSet).join(', ') || undefined,
        matchedSalesOrders: Array.from(soSet),
        matchedOrderDates: Array.from(dateSet),
        sapOpenQty,
        plannedQty: plannedInVehicles.reduce((s, v) => s + v.qty, 0),
        availableQty: 0,
        plannedInVehicles,
        blockedReasons: Array.from(reasons),
      });
      continue;
    }

    // Fallback 2: check Archive in case order already moved out of pending file
    const archiveMatches = params.archive.filter((rec) => {
      if ((Number(rec.qty) || 0) <= 0) return false;
      return matchesPartyToken(
        (rec.drCode || '').trim().toUpperCase(),
        (rec.agNo || '').trim().toUpperCase(),
        (rec.salesOrder || '').trim().toUpperCase(),
        (rec.partyName || '').trim(),
        kRaw,
        kClean,
        kDigits,
        (rec.posCode || '').trim().toUpperCase(),
        '',
        true
      );
    });

    if (archiveMatches.length > 0) {
      const vehMap = new Map<string, { vehicleNo: string; demandId: string; qty: number }>();
      const soSet = new Set<string>();
      const dateSet = new Set<string>();
      let totalPlanned = 0;

      for (const rec of archiveMatches) {
        const q = Number(rec.qty) || 0;
        totalPlanned += q;
        if (rec.salesOrder?.trim()) soSet.add(rec.salesOrder.trim());
        const dIso = normalizeDateIso(rec.orderDate);
        if (dIso) dateSet.add(formatDisplayDate(dIso));
        const veh = (rec.vehicleNo || '—').trim();
        const did = (rec.demandId || '').trim();
        const k = `${veh.toUpperCase()}||${did.toUpperCase()}`;
        const prev = vehMap.get(k);
        if (prev) prev.qty += q;
        else vehMap.set(k, { vehicleNo: veh, demandId: did, qty: q });
      }

      const plannedInVehicles = Array.from(vehMap.values()).sort((a, b) => b.qty - a.qty);
      const vehSummary = plannedInVehicles
        .slice(0, 3)
        .map((v) => `${v.vehicleNo} (${v.qty})`)
        .join(', ');

      results.push({
        token: rawTok,
        status: 'ALREADY_PLANNED',
        matchedPartyName: archiveMatches[0].partyName?.trim() || undefined,
        matchedDrCode: archiveMatches[0].drCode?.trim() || undefined,
        matchedRoute: archiveMatches[0].route?.trim() || undefined,
        matchedSalesOrders: Array.from(soSet),
        matchedOrderDates: Array.from(dateSet),
        sapOpenQty: 0,
        plannedQty: totalPlanned,
        availableQty: 0,
        plannedInVehicles,
        blockedReasons: [
          vehSummary
            ? `Active Pending SAP sheet me open order nahi hai; Archive me planned hai (${vehSummary})`
            : 'Active Pending SAP sheet me open order nahi hai; Archive me pehle se planned hai',
        ],
      });
      continue;
    }

    results.push({
      token: rawTok,
      status: 'NOT_FOUND',
      matchedSalesOrders: [],
      matchedOrderDates: [],
      sapOpenQty: 0,
      plannedQty: 0,
      availableQty: 0,
      plannedInVehicles: [],
      blockedReasons: ['Active SAP Pending Orders me yeh AG / DR / SO nahi mila'],
    });
  }

  return results;
}

export function lookupSearchTermStatusInPending(params: {
  searchTerm: string;
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  routeFilter: string;
  planMode?: QuickPlanMode;
}): QuickInputTokenDiagnostic | null {
  const q = (params.searchTerm || '').trim();
  if (!q) return null;
  const single = diagnoseQuickInputTokens({
    rawParties: q,
    routeFilter: params.routeFilter,
    cleanedData: params.cleanedData,
    archive: params.archive,
    planMode: params.planMode,
  });
  return single[0] || null;
}

export function editMatrixProductColumn(
  matrix: DemandMatrixData,
  prodKey: string,
  nextMaterialCode: string,
  nextProductDescription: string
): {
  matrix: DemandMatrixData;
  updated: boolean;
  merged: boolean;
  finalKey: string;
  materialCode: string;
  productDescription: string;
} {
  const targetIdx = matrix.products.findIndex((p) => p.key === prodKey);
  if (targetIdx < 0) {
    return {
      matrix,
      updated: false,
      merged: false,
      finalKey: prodKey,
      materialCode: '',
      productDescription: '',
    };
  }
  const target = matrix.products[targetIdx];
  const cleanMat = (nextMaterialCode || '').trim().toUpperCase();
  const cleanDesc = (nextProductDescription || '').trim();
  if (!cleanMat && !cleanDesc) {
    return {
      matrix,
      updated: false,
      merged: false,
      finalKey: prodKey,
      materialCode: target.materialCode,
      productDescription: target.productDescription,
    };
  }

  const finalMat = cleanMat || target.materialCode;
  const finalDesc = cleanDesc || target.productDescription;
  const candidateKey = finalMat || prodKey;

  const collision = matrix.products.find(
    (p, idx) =>
      idx !== targetIdx &&
      (p.key === candidateKey ||
        (Boolean(cleanMat) && p.materialCode.trim().toUpperCase() === cleanMat))
  );

  if (collision) {
    const mergeKey = collision.key;
    const nextProducts = matrix.products.filter((p) => p.key !== prodKey);
    const nextRows = matrix.rows.map((r) => {
      const movedQty = Number(r.quantities[prodKey]) || 0;
      const existingQty = Number(r.quantities[mergeKey]) || 0;
      const nextQty = { ...r.quantities };
      delete nextQty[prodKey];
      if (movedQty > 0 || existingQty > 0) {
        nextQty[mergeKey] = existingQty + movedQty;
      }

      const nextLineItemNos = r.lineItemNos ? { ...r.lineItemNos } : undefined;
      if (nextLineItemNos) {
        if (nextLineItemNos[prodKey] && !nextLineItemNos[mergeKey]) {
          nextLineItemNos[mergeKey] = nextLineItemNos[prodKey];
        }
        delete nextLineItemNos[prodKey];
      }

      const nextPlantCodes = r.plantCodes ? { ...r.plantCodes } : undefined;
      if (nextPlantCodes) {
        if (nextPlantCodes[prodKey] && !nextPlantCodes[mergeKey]) {
          nextPlantCodes[mergeKey] = nextPlantCodes[prodKey];
        }
        delete nextPlantCodes[prodKey];
      }

      return {
        ...r,
        quantities: nextQty,
        lineItemNos: nextLineItemNos,
        plantCodes: nextPlantCodes,
      };
    });

    return {
      matrix: { ...matrix, products: nextProducts, rows: nextRows },
      updated: true,
      merged: true,
      finalKey: mergeKey,
      materialCode: collision.materialCode,
      productDescription: collision.productDescription,
    };
  }

  const nextProducts = matrix.products.map((p, idx) =>
    idx === targetIdx
      ? {
          ...p,
          key: candidateKey,
          materialCode: finalMat,
          productDescription: finalDesc,
        }
      : p
  );

  const nextRows =
    candidateKey === prodKey
      ? matrix.rows
      : matrix.rows.map((r) => {
          const nextQty = { ...r.quantities };
          if (Object.prototype.hasOwnProperty.call(nextQty, prodKey)) {
            nextQty[candidateKey] = nextQty[prodKey];
            delete nextQty[prodKey];
          }
          const nextLineItemNos = r.lineItemNos ? { ...r.lineItemNos } : undefined;
          if (nextLineItemNos && Object.prototype.hasOwnProperty.call(nextLineItemNos, prodKey)) {
            nextLineItemNos[candidateKey] = nextLineItemNos[prodKey];
            delete nextLineItemNos[prodKey];
          }
          const nextPlantCodes = r.plantCodes ? { ...r.plantCodes } : undefined;
          if (nextPlantCodes && Object.prototype.hasOwnProperty.call(nextPlantCodes, prodKey)) {
            nextPlantCodes[candidateKey] = nextPlantCodes[prodKey];
            delete nextPlantCodes[prodKey];
          }
          return {
            ...r,
            quantities: nextQty,
            lineItemNos: nextLineItemNos,
            plantCodes: nextPlantCodes,
          };
        });

  return {
    matrix: { ...matrix, products: nextProducts, rows: nextRows },
    updated: true,
    merged: false,
    finalKey: candidateKey,
    materialCode: finalMat,
    productDescription: finalDesc,
  };
}

export function computeMatrixCellOpenAvailMap(
  matrix: DemandMatrixData | null,
  cleanedData: CleanedOrderRow[],
  archive: ArchiveRecord[] = []
): Map<string, number> {
  const result = new Map<string, number>();
  if (!matrix || matrix.isMultiDemand || matrix.rows.length === 0 || cleanedData.length === 0) {
    return result;
  }

  const dictOpen = new Map<string, number>();
  for (const row of cleanedData) {
    const dr = (row.drCode || '').trim().toUpperCase();
    const so = (row.salesOrder || '').trim().toUpperCase();
    const mat = (row.productCode || '').trim().toUpperCase();
    const desc = ((row.productDescription || '').trim() || mat).toUpperCase();
    const open = Number(row.openQuantity) || 0;
    if (dr && open > 0) {
      const k1 = `${dr}||${so}||${mat}||${desc}`;
      const k2 = `${dr}||${mat}||${desc}`;
      dictOpen.set(k1, (dictOpen.get(k1) || 0) + open);
      dictOpen.set(k2, (dictOpen.get(k2) || 0) + open);
    }
  }

  const otherPlanned =
    archive.length > 0 ? buildPlannedQtyMap(archive, matrix.demandId) : new Map<string, number>();

  const selfDeducted = new Map<string, number>();
  if (archive.length > 0) {
    const curId = matrix.demandId.trim().toUpperCase();
    for (const rec of archive) {
      if (rec.demandId.trim().toUpperCase() === curId && isArchiveDeducted(rec)) {
        const k = buildOrderPlanKey(
          rec.drCode,
          rec.salesOrder,
          rec.materialCode,
          rec.agNo,
          rec.posCode || '',
          rec.partyName
        );
        if (k) {
          selfDeducted.set(k, (selfDeducted.get(k) || 0) + (Number(rec.qty) || 0));
        }
      }
    }
  }

  matrix.rows.forEach((row, rIdx) => {
    const dr = (row.drCode || '').trim().toUpperCase();
    const so = (row.salesOrder || '').trim().toUpperCase();
    if (!dr) return;
    for (const prod of matrix.products) {
      const mat = prod.materialCode.trim().toUpperCase();
      const desc = prod.productDescription.trim().toUpperCase();
      const k1 = `${dr}||${so}||${mat}||${desc}`;
      const k2 = `${dr}||${mat}||${desc}`;
      const rawOpen = dictOpen.has(k1)
        ? dictOpen.get(k1)!
        : dictOpen.has(k2)
        ? dictOpen.get(k2)!
        : 0;
      if (rawOpen <= 0) continue;

      const planKey = buildOrderPlanKey(
        dr,
        so,
        mat,
        row.agNo,
        row.posCode || '',
        row.partyName
      );
      const alreadyCommittedElsewhere = otherPlanned.get(planKey) || 0;
      const ownDeductedBack = selfDeducted.get(planKey) || 0;
      const openAvail = Math.max(0, rawOpen + ownDeductedBack - alreadyCommittedElsewhere);
      if (openAvail > 0) {
        result.set(`${rIdx}::${prod.key}`, openAvail);
      }
    }
  });

  return result;
}

export function pickFifoPartiesForCapacity(params: {
  candidates: Array<{
    token: string;
    drCode: string;
    posCode?: string;
    availMt: number;
    isBlocked?: boolean;
  }>;
  targetMt: number;
  alreadyQueuedTokens: Set<string>;
}): { tokens: string[]; totalAddedMt: number } {
  const cap = params.targetMt > 0 ? params.targetMt : 16;
  const seen = new Set<string>(
    Array.from(params.alreadyQueuedTokens).map((t) => t.trim().toUpperCase())
  );
  const picked: string[] = [];
  let addedMt = 0;

  for (const cand of params.candidates) {
    if (cand.isBlocked) continue;
    const tokUp = cand.token.trim().toUpperCase();
    const drUp = (cand.drCode || '').trim().toUpperCase();
    const posUp = (cand.posCode || '').trim().toUpperCase();
    if (!tokUp) continue;
    if (seen.has(tokUp) || (drUp && seen.has(drUp)) || (posUp && seen.has(posUp))) {
      continue;
    }

    const candMt = Math.max(0, Number(cand.availMt) || 0);
    if (picked.length > 0 && addedMt + candMt > cap + 0.05) {
      continue;
    }

    seen.add(tokUp);
    if (drUp) seen.add(drUp);
    if (posUp) seen.add(posUp);
    picked.push(cand.token.trim());
    addedMt += candMt;

    if (addedMt >= cap - 0.15) {
      break;
    }
  }

  return {
    tokens: picked,
    totalAddedMt: Number(addedMt.toFixed(2)),
  };
}

export function parseClipboardQuantityGrid(text: string): Array<Array<number | null>> {
  if (!text || typeof text !== 'string') return [];
  const rawLines = text.replace(/\r\n/g, '\n').replace(/\r/g, '\n').split('\n');
  while (rawLines.length > 0 && rawLines[rawLines.length - 1].trim() === '') {
    rawLines.pop();
  }
  if (rawLines.length === 0) return [];

  return rawLines.map((line) =>
    line.split('\t').map((cell) => {
      const cleaned = cell.replace(/,/g, '').trim();
      if (!cleaned) return null;
      if (!/^-?\d+(\.\d+)?$/.test(cleaned)) return null;
      const num = Number(cleaned);
      if (Number.isNaN(num)) return null;
      return Math.max(0, Math.round(num));
    })
  );
}








