import { ArchiveRecord, CleanedOrderRow, DemandLogisticsMeta, DemandMatrixData } from '../types/demand';
import {
  buildDemandMatrixFromArchiveIds,
  enrichMatrixOrderMetadata,
  normalizePlantCode,
  normalizeSkuKey,
} from './demandEngine';
import { createZipArchiveBlob } from './simpleZip';
import { normalizeSalesOrderKey } from './soCopyTracker';

export interface FioriVl01nOrderLine {
  itemNo: string;
  materialCode: string;
  materialNorm: string;
  productDescription: string;
  qty: number;
  origDemandQty?: number;
  preFilteredByLedger?: boolean;
  linePunched?: boolean;
  lineObdNo?: string;
  openQty: number;
  isPartial: boolean;
  sloc: string;
  plant: string;
}

export interface FioriVl01nSalesOrderJob {
  jobId: string;
  salesOrder: string;
  soKey: string;
  distChl: string;
  partyName: string;
  drCode: string;
  agNo: string;
  route: string;
  minItemNo: number;
  totalQty: number;
  sapTotalLinesOnOrder: number;
  isPartialOrder: boolean;
  partialLineCount: number;
  orderPunched?: boolean;
  orderObdNo?: string;
  splitIndex?: number;
  splitTotal?: number;
  splitConfirmed?: boolean;
  lines: FioriVl01nOrderLine[];
}

export interface Dc10SplitConfig {
  count: number;
  lineAssignments: Record<string, number>;
  confirmed: boolean;
}

export interface FioriVl01nTruckQueue {
  demandId: string;
  vehicleNo: string;
  colorCode: string;
  dateIso?: string;
  obdState: 'OPEN' | 'PARTIAL' | 'PUNCHED';
  reObdActive?: boolean;
  reObdReason?: string;
  hasNewOrders?: boolean;
  newOrderKeys?: string[];
  driverMobile?: string;
  orders: FioriVl01nSalesOrderJob[];
}

export interface SkuLedgerEntry {
  key: string;
  demandId: string;
  vehicleNo: string;
  salesOrder: string;
  drCode: string;
  partyName: string;
  itemNo: string;
  materialCode: string;
  materialNorm: string;
  demandQty: number;
  punchedQty: number;
  remainingQty: number;
  obds: string[];
  lastStatus: 'DONE' | 'PARTIAL' | 'PENDING';
  isSplitSlice?: boolean;
  splitObdTag?: string;
  updatedAt: number;
}

export interface DemandBotSignalEntry {
  demandId: string;
  vehicleNo?: string;
  reason?: string;
  type: 'REOBD_ACTIVE' | 'NEW_ORDER_ADDED';
  newSalesOrders?: string[];
  ts: number;
}

export const SKU_LEDGER_MIRROR_KEY = 'gd_vl01n_sku_ledger_mirror';
export const REOBD_DEMANDS_MIRROR_KEY = 'gd_vl01n_reobd_demands_mirror';
export const NEW_ORDER_ALERTS_MIRROR_KEY = 'gd_vl01n_new_orders_mirror';

export function getLocalDateIso(isoInput?: string): string {
  const d = isoInput ? new Date(isoInput) : new Date();
  if (Number.isNaN(d.getTime())) {
    const now = new Date();
    return `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}-${String(now.getDate()).padStart(2, '0')}`;
  }
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
}

export function stripSkuVariantSuffix(raw: string | undefined): string {
  const norm = normalizeSapMaterialKey(raw).replace(/\*+$/g, '');
  if (!norm) return '';
  const m = norm.match(/^([A-Z]*\d{4,})(?:[-_]?[A-Z]+\d*)?$/);
  return m ? m[1] : norm;
}

export function makeSkuLedgerKey(
  demandId: string,
  salesOrder: string,
  matCode: string,
  itemNo?: string,
  drCode?: string
): string {
  const d = String(demandId || '').trim().toUpperCase();
  const s = normalizeSalesOrderKey(salesOrder);
  const m = stripSkuVariantSuffix(matCode);
  const itm = parseItemNoNum(itemNo);
  const dr = String(drCode || '').trim().toUpperCase();
  if (itm > 0) return `${d}||${s}||${m}||${itm}`;
  if (dr) return `${d}||${s}||${m}||DR:${dr}`;
  return `${d}||${s}||${m}`;
}

export function findSkuLedgerEntry(
  ledger: Record<string, SkuLedgerEntry> | null | undefined,
  demandId: string,
  salesOrder: string,
  matCode: string,
  itemNo?: string,
  drCode?: string
): SkuLedgerEntry | null {
  if (!ledger || typeof ledger !== 'object') return null;
  const wantD = String(demandId || '').trim().toUpperCase();
  const wantS = normalizeSalesOrderKey(salesOrder);
  const wantM = stripSkuVariantSuffix(matCode);
  const wantItm = parseItemNoNum(itemNo);
  const wantDr = String(drCode || '').trim().toUpperCase();

  // 1. Exact SAP Item No key match
  if (wantItm > 0) {
    const kExact = makeSkuLedgerKey(wantD, wantS, wantM, String(wantItm));
    const eExact = ledger[kExact];
    if (eExact && !eExact.isSplitSlice) {
      const eDr = String(eExact.drCode || '').trim().toUpperCase();
      if (!wantDr || !eDr || eDr === wantDr) return eExact;
    }
  }
  // 2. Exact DR-scoped key match (when itemNo is missing or different key shape)
  if (wantDr) {
    const kDr = makeSkuLedgerKey(wantD, wantS, wantM, '', wantDr);
    const eDrEntry = ledger[kDr];
    if (eDrEntry && !eDrEntry.isSplitSlice) {
      const eItm = parseItemNoNum(eDrEntry.itemNo);
      if (wantItm === 0 || eItm === 0 || eItm === wantItm) return eDrEntry;
    }
  }
  // 3. Base legacy key match — ONLY if neither itemNo nor drCode conflicts!
  const kBase = makeSkuLedgerKey(wantD, wantS, wantM);
  const eBase = ledger[kBase];
  if (eBase && !eBase.isSplitSlice) {
    const eItm = parseItemNoNum(eBase.itemNo);
    const eDr = String(eBase.drCode || '').trim().toUpperCase();
    const itmConflict = wantItm > 0 && eItm > 0 && eItm !== wantItm;
    const drConflict = Boolean(wantDr && eDr && eDr !== wantDr);
    if (!itmConflict && !drConflict && (wantItm === 0 || eItm === wantItm || (wantDr && eDr === wantDr))) {
      return eBase;
    }
  }

  // 4. Full scan with STRICT non-conflict guard (NEVER return another party's or another item's DONE entry!)
  const keys = Object.keys(ledger);
  let drMatch: SkuLedgerEntry | null = null;
  let legacyBlank: SkuLedgerEntry | null = null;
  for (const k of keys) {
    const e = ledger[k];
    if (!e || e.isSplitSlice) continue;
    if (String(e.demandId || '').trim().toUpperCase() !== wantD) continue;
    if (normalizeSalesOrderKey(e.salesOrder) !== wantS) continue;
    if (stripSkuVariantSuffix(e.materialNorm || e.materialCode) !== wantM) continue;
    const eItm = parseItemNoNum(e.itemNo);
    const eDr = String(e.drCode || '').trim().toUpperCase();
    if (wantItm > 0 && eItm > 0 && eItm !== wantItm) continue;
    if (wantDr && eDr && eDr !== wantDr) continue;
    if (wantItm > 0 && eItm === wantItm) return e;
    if (wantDr && eDr === wantDr && !drMatch) drMatch = e;
    if (wantItm === 0 && !wantDr && eItm === 0 && !eDr && !legacyBlank) legacyBlank = e;
  }
  return drMatch || legacyBlank;
}

function getSplitLedgerCoverage(
  ledger: Record<string, SkuLedgerEntry> | null | undefined,
  demandId: string,
  salesOrder: string,
  matCode: string,
  itemNo?: string,
  drCode?: string
): { punchedQty: number; hasObd: boolean; allDone: boolean; count: number } {
  if (!ledger || typeof ledger !== 'object') {
    return { punchedQty: 0, hasObd: false, allDone: false, count: 0 };
  }
  const wantD = String(demandId || '').trim().toUpperCase();
  const wantS = normalizeSalesOrderKey(salesOrder);
  const wantM = stripSkuVariantSuffix(matCode);
  const wantItm = parseItemNoNum(itemNo);
  const wantDr = String(drCode || '').trim().toUpperCase();
  let punchedQty = 0;
  let hasObd = false;
  let allDone = true;
  let count = 0;

  for (const e of Object.values(ledger)) {
    if (!e || !e.isSplitSlice) continue;
    if (String(e.demandId || '').trim().toUpperCase() !== wantD) continue;
    if (normalizeSalesOrderKey(e.salesOrder) !== wantS) continue;
    if (stripSkuVariantSuffix(e.materialNorm || e.materialCode) !== wantM) continue;
    const eItm = parseItemNoNum(e.itemNo);
    const eDr = String(e.drCode || '').trim().toUpperCase();
    if (wantItm > 0 && eItm > 0 && eItm !== wantItm) continue;
    if (wantDr && eDr && eDr !== wantDr) continue;
    count += 1;
    punchedQty += Math.max(0, Number(e.punchedQty) || 0);
    if (Array.isArray(e.obds) && e.obds.length > 0) hasObd = true;
    const eAny = e as SkuLedgerEntry & { manualBotDone?: boolean };
    const sliceDone =
      (e.lastStatus === 'DONE' || Boolean(eAny.manualBotDone)) &&
      Number(e.remainingQty || 0) <= 0.001;
    if (!sliceDone) allDone = false;
  }

  return {
    punchedQty: Math.round(punchedQty * 1000) / 1000,
    hasObd,
    allDone: count > 0 && allDone,
    count,
  };
}

export function getTodayDemandSummaries(
  archive: ArchiveRecord[],
  currentMatrix: DemandMatrixData | null,
  dateIso?: string,
  skuLedger?: Record<string, SkuLedgerEntry> | null,
  reObdDemands?: Record<string, DemandBotSignalEntry> | null
): Array<{
  demandId: string;
  vehicleNo: string;
  colorCode: string;
  dateIso: string;
  totalQty: number;
  lineCount: number;
  obdState: 'OPEN' | 'PARTIAL' | 'PUNCHED';
  isToday: boolean;
}> {
  const today = dateIso || getLocalDateIso();
  const safeLedger = skuLedger && typeof skuLedger === 'object' ? skuLedger : null;
  const isReObdForced = (did: string) => {
    if (!reObdDemands || typeof reObdDemands !== 'object') return false;
    return Boolean(reObdDemands[String(did || '').trim().toUpperCase()]);
  };
  const isLineDoneInLedger = (
    did: string,
    salesOrder: string,
    matCode: string,
    qty: number,
    itemNo?: string,
    drCode?: string
  ): boolean => {
    if (!safeLedger || isReObdForced(did)) return false;
    const e = findSkuLedgerEntry(safeLedger, did, salesOrder, matCode, itemNo, drCode);
    if (e) {
      const eAny = e as SkuLedgerEntry & { manualBotDone?: boolean };
      const punched = Math.max(0, Number(e.punchedQty) || 0);
      const rem = Number(e.remainingQty || 0);
      const hasObd = Array.isArray(e.obds) && e.obds.length > 0;
      if ((e.lastStatus === 'DONE' || Boolean(eAny.manualBotDone)) && rem <= 0.001) return true;
      if (e.lastStatus === 'DONE' && hasObd) return true;
      if (qty > 0 && punched >= qty - 0.001 && punched > 0) return true;
      return false;
    }
    const splitCov = getSplitLedgerCoverage(safeLedger, did, salesOrder, matCode, itemNo, drCode);
    if (splitCov.count > 0) {
      if (splitCov.allDone && qty > 0 && splitCov.punchedQty >= qty - 0.001) return true;
      if (splitCov.allDone && splitCov.hasObd && splitCov.punchedQty > 0) return true;
    }
    return false;
  };
  const map = new Map<
    string,
    {
      demandId: string;
      vehicleNo: string;
      colorCode: string;
      dateIso: string;
      totalQty: number;
      lineCount: number;
      punchedLines: number;
    }
  >();

  for (const rec of archive) {
    const did = String(rec.demandId || '').trim();
    if (!did) continue;
    const recDate = getLocalDateIso(rec.dateTime);
    let item = map.get(did);
    if (!item) {
      item = {
        demandId: did,
        vehicleNo: String(rec.vehicleNo || '').trim().toUpperCase(),
        colorCode: String(rec.colorCode || '').trim().toUpperCase(),
        dateIso: recDate,
        totalQty: 0,
        lineCount: 0,
        punchedLines: 0,
      };
      map.set(did, item);
    }
    const qty = Number(rec.qty) || 0;
    item.totalQty = Math.round((item.totalQty + qty) * 100) / 100;
    item.lineCount += 1;
    const hasArchiveObd =
      !isReObdForced(did) &&
      (Boolean((rec.sapObdNo || '').trim()) || /SAP\s*PUNCHED|BILLED/i.test(rec.status || ''));
    if (
      hasArchiveObd ||
      isLineDoneInLedger(did, rec.salesOrder || '', rec.materialCode || '', qty, rec.lineItemNo, rec.drCode)
    ) {
      item.punchedLines += 1;
    }
  }

  if (currentMatrix && !currentMatrix.isMultiDemand) {
    const did = String(currentMatrix.demandId || '').trim();
    if (did && !map.has(did)) {
      let totalQty = 0;
      let lineCount = 0;
      let punchedLines = 0;
      for (const r of currentMatrix.rows) {
        for (const p of currentMatrix.products) {
          const q = Number(r.quantities[p.key]) || 0;
          if (q > 0) {
            totalQty += q;
            lineCount += 1;
            if (isLineDoneInLedger(did, r.salesOrder || '', p.materialCode || '', q, undefined, r.drCode)) {
              punchedLines += 1;
            }
          }
        }
      }
      map.set(did, {
        demandId: did,
        vehicleNo: String(currentMatrix.vehicleNo || '').trim().toUpperCase(),
        colorCode: String(currentMatrix.colorCode || '').trim().toUpperCase(),
        dateIso: today,
        totalQty: Math.round(totalQty * 100) / 100,
        lineCount,
        punchedLines,
      });
    }
  }

  return Array.from(map.values())
    .map((x) => {
      const obdState: 'OPEN' | 'PARTIAL' | 'PUNCHED' =
        x.punchedLines === 0
          ? 'OPEN'
          : x.punchedLines >= x.lineCount && x.lineCount > 0
          ? 'PUNCHED'
          : 'PARTIAL';
      return {
        demandId: x.demandId,
        vehicleNo: x.vehicleNo,
        colorCode: x.colorCode,
        dateIso: x.dateIso,
        totalQty: x.totalQty,
        lineCount: x.lineCount,
        obdState,
        isToday: x.dateIso === today,
      };
    })
    .sort((a, b) => Number(b.isToday) - Number(a.isToday) || b.dateIso.localeCompare(a.dateIso) || b.demandId.localeCompare(a.demandId));
}

export function applySkuLedgerToQueuePayload(
  payload: FioriVl01nQueuePayload,
  ledger: Record<string, SkuLedgerEntry> | null | undefined,
  ignoreDoneAndBalance: boolean
): {
  payload: FioriVl01nQueuePayload;
  stats: {
    doneLines: number;
    partialBalanceLines: number;
    ignoredOrders: number;
    remainingBags: number;
  };
} {
  let doneLines = 0;
  let partialBalanceLines = 0;
  let ignoredOrders = 0;
  let remainingBags = 0;

  if (!ignoreDoneAndBalance) {
    return {
      payload,
      stats: { doneLines, partialBalanceLines, ignoredOrders, remainingBags },
    };
  }
  const safeLedger: Record<string, SkuLedgerEntry> =
    ledger && typeof ledger === 'object' ? ledger : {};

  const nextTrucks: FioriVl01nTruckQueue[] = [];
  for (const truck of payload.trucks) {
    const isReObdForced = Boolean(truck.reObdActive);
    const nextOrders: FioriVl01nSalesOrderJob[] = [];
    for (const job of truck.orders) {
      const isSplitSlice = Boolean(job.splitTotal && job.splitTotal > 1);
      if (isSplitSlice) {
        nextOrders.push(job);
        continue;
      }
      const nextLines: FioriVl01nOrderLine[] = [];
      for (const ln of job.lines) {
        if (!isReObdForced && ln.linePunched) {
          doneLines += 1;
          continue;
        }
        const origDemand = Math.round((Number(ln.origDemandQty || ln.qty) || 0) * 1000) / 1000;
        const entry = !isReObdForced
          ? findSkuLedgerEntry(
              safeLedger,
              truck.demandId,
              job.salesOrder,
              ln.materialCode,
              ln.itemNo,
              job.drCode
            )
          : null;
        const splitCov = !isReObdForced && !entry
          ? getSplitLedgerCoverage(
              safeLedger,
              truck.demandId,
              job.salesOrder,
              ln.materialCode,
              ln.itemNo,
              job.drCode
            )
          : null;
        const punched = entry
          ? Math.max(0, Number(entry.punchedQty) || 0)
          : (splitCov && splitCov.count > 0 ? splitCov.punchedQty : 0);
        const rem = Math.round((origDemand - punched) * 1000) / 1000;
        const isMarkedDone = Boolean(
          (entry &&
            ((entry.lastStatus === 'DONE' || (entry as SkuLedgerEntry & { manualBotDone?: boolean }).manualBotDone) &&
              (Number(entry.remainingQty || 0) <= 0.001 || (Array.isArray(entry.obds) && entry.obds.length > 0)))) ||
          (splitCov && splitCov.count > 0 && splitCov.allDone && splitCov.hasObd && punched > 0)
        );
        if ((punched > 0 && rem <= 0.001) || isMarkedDone) {
          doneLines += 1;
          continue;
        }
        if (punched > 0 && rem > 0.001) {
          partialBalanceLines += 1;
          remainingBags += rem;
          nextLines.push({
            ...ln,
            qty: rem,
            origDemandQty: origDemand,
            preFilteredByLedger: true,
            isPartial: true,
          });
        } else {
          remainingBags += origDemand;
          nextLines.push({
            ...ln,
            origDemandQty: origDemand,
          });
        }
      }
      if (nextLines.length === 0) {
        ignoredOrders += 1;
        continue;
      }
      const totalQty = Math.round(nextLines.reduce((s, l) => s + l.qty, 0) * 100) / 100;
      const partialLineCount = nextLines.filter((l) => l.isPartial).length;
      const missingLine =
        job.sapTotalLinesOnOrder > 0 && nextLines.length < job.sapTotalLinesOnOrder;
      nextOrders.push({
        ...job,
        minItemNo: computeMinItemNo(nextLines),
        totalQty,
        partialLineCount,
        isPartialOrder: partialLineCount > 0 || missingLine,
        lines: nextLines,
      });
    }
    if (nextOrders.length > 0) {
      nextTrucks.push({
        ...truck,
        obdState:
          nextOrders.length < truck.orders.length ||
          nextOrders.some((o) => o.partialLineCount > 0)
            ? 'PARTIAL'
            : truck.obdState,
        orders: nextOrders,
      });
    }
  }

  return {
    payload: { ...payload, trucks: nextTrucks },
    stats: {
      doneLines,
      partialBalanceLines,
      ignoredOrders,
      remainingBags: Math.round(remainingBags * 100) / 100,
    },
  };
}

export interface ForceObdBalanceGroup {
  demandId: string;
  vehicleNo: string;
  totalRemainingBags: number;
  orders: Array<{
    salesOrder: string;
    partyName: string;
    drCode: string;
    remainingBags: number;
    items: SkuLedgerEntry[];
  }>;
}

export function buildForceObdBalanceGroups(
  ledger: Record<string, SkuLedgerEntry> | null | undefined
): ForceObdBalanceGroup[] {
  if (!ledger || typeof ledger !== 'object') return [];
  const truckMap = new Map<
    string,
    {
      demandId: string;
      vehicleNo: string;
      totalRemainingBags: number;
      orderMap: Map<
        string,
        {
          salesOrder: string;
          partyName: string;
          drCode: string;
          remainingBags: number;
          items: SkuLedgerEntry[];
        }
      >;
    }
  >();

  for (const rawEntry of Object.values(ledger)) {
    if (!rawEntry) continue;
    const anyEntry = rawEntry as SkuLedgerEntry & { isSplitSlice?: boolean };
    if (anyEntry.isSplitSlice) continue;
    const rem = Math.round((Number(rawEntry.remainingQty) || 0) * 1000) / 1000;
    if (rem <= 0.001) continue;
    const did = String(rawEntry.demandId || 'DEMAND').trim();
    const dKey = did.toUpperCase();
    let tr = truckMap.get(dKey);
    if (!tr) {
      tr = {
        demandId: did,
        vehicleNo: String(rawEntry.vehicleNo || '').trim().toUpperCase(),
        totalRemainingBags: 0,
        orderMap: new Map(),
      };
      truckMap.set(dKey, tr);
    }
    if (!tr.vehicleNo && rawEntry.vehicleNo) {
      tr.vehicleNo = String(rawEntry.vehicleNo).trim().toUpperCase();
    }
    tr.totalRemainingBags = Math.round((tr.totalRemainingBags + rem) * 100) / 100;

    const so = String(rawEntry.salesOrder || '').trim();
    const soKey = normalizeSalesOrderKey(so) || so.toUpperCase() || 'ORDER';
    let ord = tr.orderMap.get(soKey);
    if (!ord) {
      ord = {
        salesOrder: so,
        partyName: String(rawEntry.partyName || '').trim(),
        drCode: String(rawEntry.drCode || '').trim(),
        remainingBags: 0,
        items: [],
      };
      tr.orderMap.set(soKey, ord);
    }
    ord.remainingBags = Math.round((ord.remainingBags + rem) * 100) / 100;
    ord.items.push(rawEntry);
  }

  return Array.from(truckMap.values())
    .map((tr) => ({
      demandId: tr.demandId,
      vehicleNo: tr.vehicleNo,
      totalRemainingBags: tr.totalRemainingBags,
      orders: Array.from(tr.orderMap.values()),
    }))
    .sort((a, b) => a.demandId.localeCompare(b.demandId));
}

export const DC10_SEPARATE_OBD_SKUS_STORAGE_KEY = 'gd_vl01n_dc10_separate_skus';

export const DEFAULT_DC10_SEPARATE_OBD_SKUS: string[] = [
  'FG500012',
  'FG500001',
  'FG500023',
  'FG500039',
  'FG500014N*',
];

export function parseDc10SeparateSkuPatterns(raw: string | string[] | null | undefined): string[] {
  const arr = Array.isArray(raw)
    ? raw
    : String(raw || '')
        .split(/[\n,;|\s]+/)
        .map((s) => s.trim())
        .filter(Boolean);
  const out: string[] = [];
  const seen = new Set<string>();
  for (const item of arr) {
    const clean = String(item || '').trim().toUpperCase().replace(/\s+/g, '');
    if (!clean) continue;
    if (!seen.has(clean)) {
      seen.add(clean);
      out.push(clean);
    }
  }
  return out;
}

export function loadDc10SeparateSkuPatterns(): string[] {
  try {
    if (typeof window !== 'undefined' && window.localStorage) {
      const raw = window.localStorage.getItem(DC10_SEPARATE_OBD_SKUS_STORAGE_KEY);
      if (raw !== null) {
        const parsed = parseDc10SeparateSkuPatterns(raw);
        if (parsed.length > 0) return parsed;
      }
    }
  } catch {
    // ignore storage errors
  }
  return DEFAULT_DC10_SEPARATE_OBD_SKUS.slice();
}

export function saveDc10SeparateSkuPatterns(patterns: string[] | string): string[] {
  const normalized = parseDc10SeparateSkuPatterns(patterns);
  const finalList =
    normalized.length > 0 ? normalized : DEFAULT_DC10_SEPARATE_OBD_SKUS.slice();
  try {
    if (typeof window !== 'undefined' && window.localStorage) {
      window.localStorage.setItem(DC10_SEPARATE_OBD_SKUS_STORAGE_KEY, finalList.join(', '));
    }
  } catch {
    // ignore storage errors
  }
  try {
    if (typeof window !== 'undefined') {
      window.dispatchEvent(
        new CustomEvent('gd-dc10-skus-updated', { detail: { patterns: finalList } })
      );
      window.postMessage(
        { source: 'GD_APP_QUEUE', action: 'SET_DC10_SEPARATE_SKUS', patterns: finalList },
        '*'
      );
    }
  } catch {
    // ignore event/postMessage errors
  }
  return finalList;
}

export function matchesDc10SeparateObdRule(
  materialCode: string | undefined,
  patterns: string[] = DEFAULT_DC10_SEPARATE_OBD_SKUS
): boolean {
  const norm = normalizeSapMaterialKey(materialCode).replace(/\*+$/g, '');
  if (!norm) return false;
  const base = stripSkuVariantSuffix(norm);
  for (const rawPat of patterns) {
    const pat = String(rawPat || '').trim().toUpperCase().replace(/\s+/g, '');
    if (!pat) continue;
    if (pat.endsWith('*')) {
      const prefix = pat.replace(/\*+$/g, '');
      const prefixBase = stripSkuVariantSuffix(prefix);
      if (
        prefix &&
        (norm.startsWith(prefix) ||
          base === prefix ||
          (prefixBase && prefixBase !== prefix && (norm === prefixBase || base === prefixBase)))
      ) {
        return true;
      }
    } else {
      const patNorm = normalizeSapMaterialKey(pat);
      if (norm === patNorm || base === patNorm) return true;
    }
  }
  return false;
}

export function planAutoDc10OrderJobs(
  job: FioriVl01nSalesOrderJob,
  patterns?: string[]
): FioriVl01nSalesOrderJob[] {
  const distNorm = String(job.distChl || '').trim().replace(/^0+/, '');
  if (distNorm !== '10' || !Array.isArray(job.lines) || job.lines.length <= 1) {
    return [{ ...job, splitIndex: 1, splitTotal: 1, splitConfirmed: true }];
  }
  const activePatterns =
    Array.isArray(patterns) && patterns.length > 0 ? patterns : loadDc10SeparateSkuPatterns();

  const separateBuckets: FioriVl01nOrderLine[][] = [];
  const combinedOtherLines: FioriVl01nOrderLine[] = [];

  for (const ln of job.lines) {
    if (matchesDc10SeparateObdRule(ln.materialCode || ln.materialNorm, activePatterns)) {
      separateBuckets.push([ln]);
    } else {
      combinedOtherLines.push(ln);
    }
  }

  const allBuckets: FioriVl01nOrderLine[][] = [
    ...separateBuckets,
    ...(combinedOtherLines.length > 0 ? [combinedOtherLines] : []),
  ];

  if (allBuckets.length <= 1) {
    return [{ ...job, splitIndex: 1, splitTotal: 1, splitConfirmed: true }];
  }

  return allBuckets.map((bLines, idx) => {
    const totalQty = Math.round(bLines.reduce((s, l) => s + l.qty, 0) * 100) / 100;
    const partialLineCount = bLines.filter((l) => l.isPartial).length;
    const missingLine =
      job.sapTotalLinesOnOrder > 0 && bLines.length < job.sapTotalLinesOnOrder;
    return {
      ...job,
      jobId: `${job.jobId}__OBD${idx + 1}OF${allBuckets.length}`,
      minItemNo: computeMinItemNo(bLines),
      totalQty,
      partialLineCount,
      isPartialOrder: partialLineCount > 0 || missingLine || allBuckets.length > 1,
      splitIndex: idx + 1,
      splitTotal: allBuckets.length,
      splitConfirmed: true,
      lines: bLines,
    };
  });
}

export interface FioriVl01nQueuePayload {
  app: 'GaadiDispatch-Fiori-VL01N';
  version: '1.0.0';
  generatedAt: string;
  focusDemandId?: string;
  autoContinueTruck?: boolean;
  dc10SeparateSkus?: string[];
  trucks: FioriVl01nTruckQueue[];
}

export function normalizeSapMaterialKey(code: string | undefined): string {
  const raw = String(code || '')
    .trim()
    .toUpperCase()
    .replace(/\s+/g, '');
  if (!raw) return '';
  if (/^\d+$/.test(raw)) return raw.replace(/^0+/, '') || '0';
  return normalizeSkuKey(raw) || raw;
}

export function normalizeDistChl(raw: string | undefined): string {
  const s = String(raw || '').trim();
  if (!s) return '';
  const digits = s.replace(/\D+/g, '');
  if (!digits) return s.toUpperCase();
  return digits.length === 1 ? `0${digits}` : digits.slice(-2);
}

function parseItemNoNum(raw: string | undefined): number {
  const n = parseInt(String(raw || '').replace(/\D+/g, ''), 10);
  return Number.isNaN(n) || n <= 0 ? 0 : n;
}

function computeMinItemNo(lines: FioriVl01nOrderLine[]): number {
  const nums = lines.map((l) => parseItemNoNum(l.itemNo)).filter((n) => n > 0);
  return nums.length > 0 ? Math.min(...nums) : 0;
}

function buildOpenOrderLookup(cleanedData: CleanedOrderRow[]): {
  lineOpenQty: Map<string, number>;
  lineOpenQtyBySoDrMat: Map<string, number>;
  soMaterialCount: Map<string, Set<string>>;
  soDistChl: Map<string, string>;
  lineItemNoBySoMat: Map<string, string>;
  lineItemNoSetBySoMat: Map<string, Set<string>>;
  lineItemNoBySoDrMat: Map<string, string>;
  minItemNoBySoDr: Map<string, number>;
} {
  const lineOpenQty = new Map<string, number>();
  const lineOpenQtyBySoDrMat = new Map<string, number>();
  const soMaterialCount = new Map<string, Set<string>>();
  const soDistChl = new Map<string, string>();
  const lineItemNoBySoMat = new Map<string, string>();
  const lineItemNoSetBySoMat = new Map<string, Set<string>>();
  const lineItemNoBySoDrMat = new Map<string, string>();
  const minItemNoBySoDr = new Map<string, number>();

  for (const row of cleanedData) {
    const soKey = normalizeSalesOrderKey(row.salesOrder);
    if (!soKey) continue;
    const drNorm = (row.drCode || '').trim().toUpperCase();
    const dc = normalizeDistChl(row.distributionChannel);
    if (dc && !soDistChl.has(soKey)) {
      soDistChl.set(soKey, dc);
    }
    const liStr = String(row.lineItemNo || '').trim();
    const liNum = parseItemNoNum(liStr);
    if (drNorm && liNum > 0) {
      const soDrKey = `${soKey}||${drNorm}`;
      const prevMin = minItemNoBySoDr.get(soDrKey) || 0;
      if (prevMin === 0 || liNum < prevMin) {
        minItemNoBySoDr.set(soDrKey, liNum);
      }
    }
    const matKey = normalizeSapMaterialKey(row.productCode);
    if (!matKey) continue;
    const open = Number(row.openQuantity) || 0;
    const key = `${soKey}||${matKey}`;
    lineOpenQty.set(key, (lineOpenQty.get(key) || 0) + open);
    if (drNorm) {
      const drMatKey = `${soKey}||${drNorm}||${matKey}`;
      lineOpenQtyBySoDrMat.set(drMatKey, (lineOpenQtyBySoDrMat.get(drMatKey) || 0) + open);
      if (liStr) {
        const prevDrLi = parseItemNoNum(lineItemNoBySoDrMat.get(drMatKey));
        if (!lineItemNoBySoDrMat.has(drMatKey) || (liNum > 0 && (prevDrLi === 0 || liNum < prevDrLi))) {
          lineItemNoBySoDrMat.set(drMatKey, liStr);
        }
      }
    }
    if (liStr) {
      const prevLi = parseItemNoNum(lineItemNoBySoMat.get(key));
      if (!lineItemNoBySoMat.has(key) || (liNum > 0 && (prevLi === 0 || liNum < prevLi))) {
        lineItemNoBySoMat.set(key, liStr);
      }
      if (liNum > 0) {
        let liSet = lineItemNoSetBySoMat.get(key);
        if (!liSet) {
          liSet = new Set<string>();
          lineItemNoSetBySoMat.set(key, liSet);
        }
        liSet.add(String(liNum));
      }
    }
    let set = soMaterialCount.get(soKey);
    if (!set) {
      set = new Set<string>();
      soMaterialCount.set(soKey, set);
    }
    set.add(matKey);
  }
  return {
    lineOpenQty,
    lineOpenQtyBySoDrMat,
    soMaterialCount,
    soDistChl,
    lineItemNoBySoMat,
    lineItemNoSetBySoMat,
    lineItemNoBySoDrMat,
    minItemNoBySoDr,
  };
}

function getTruckQueueFromMatrix(
  matrix: DemandMatrixData,
  materialSlocs: Record<string, string>,
  openLookup: ReturnType<typeof buildOpenOrderLookup>,
  obdState: 'OPEN' | 'PARTIAL' | 'PUNCHED',
  archiveRecordsForDemand?: ArchiveRecord[]
): FioriVl01nTruckQueue {
  const byPartyOrder = new Map<string, FioriVl01nSalesOrderJob>();
  const order: string[] = [];

  // Build fast lookup for line-level & order-level OBD punch state from ArchiveRecord[]
  const linePunchStats = new Map<string, { allPunched: boolean; obds: Set<string> }>();
  const addPunchStat = (k: string, punched: boolean, obdRaw: string) => {
    let st = linePunchStats.get(k);
    if (!st) {
      st = { allPunched: true, obds: new Set<string>() };
      linePunchStats.set(k, st);
    }
    if (!punched) st.allPunched = false;
    String(obdRaw || '')
      .split(/[\s,;]+/)
      .map((x) => x.trim().toUpperCase())
      .filter(Boolean)
      .forEach((o) => st!.obds.add(o));
  };
  if (Array.isArray(archiveRecordsForDemand)) {
    for (const rec of archiveRecordsForDemand) {
      const sk = normalizeSalesOrderKey(rec.salesOrder);
      const dr = (rec.drCode || '').trim().toUpperCase();
      const mk = normalizeSapMaterialKey(rec.materialCode);
      const itm = parseItemNoNum(rec.lineItemNo);
      const obdStr = (rec.sapObdNo || '').trim();
      const isP = Boolean(obdStr) || /SAP\s*PUNCHED|BILLED/i.test(rec.status || '');
      if (sk && mk) {
        if (dr && itm > 0) addPunchStat(`${sk}||${dr}||${mk}||${itm}`, isP, obdStr);
        if (dr) addPunchStat(`${sk}||${dr}||${mk}`, isP, obdStr);
        if (itm > 0) addPunchStat(`${sk}||*||${mk}||${itm}`, isP, obdStr);
        if (!dr && itm === 0) addPunchStat(`${sk}||*||${mk}`, isP, obdStr);
      }
    }
  }
  // Track how many rows on the SAME SO share each material (to prevent cross-row false PUNCHED/itemNo fallback!)
  const sameSoMatRowCount = new Map<string, number>();
  for (const r of matrix.rows) {
    const sk = normalizeSalesOrderKey(r.salesOrder);
    if (!sk) continue;
    for (const p of matrix.products) {
      const q = Number(r.quantities[p.key]) || 0;
      if (q <= 0) continue;
      const mk = normalizeSapMaterialKey(p.materialCode);
      if (!mk) continue;
      const smk = `${sk}||${mk}`;
      sameSoMatRowCount.set(smk, (sameSoMatRowCount.get(smk) || 0) + 1);
    }
  }

  for (const row of matrix.rows) {
    const rawSo = (row.salesOrder || '').trim();
    const soKey = normalizeSalesOrderKey(rawSo);
    if (!soKey) continue;

    // Rule 1: Keep EVERY party's order & SKUs strictly separate (never merge 2 parties!)
    const drNorm = (row.drCode || '').trim().toUpperCase();
    const partyNorm = (row.partyName || '').trim().toUpperCase().replace(/\s+/g, ' ');
    const groupKey = `${soKey}||${drNorm}||${partyNorm}`;

    let job = byPartyOrder.get(groupKey);
    if (!job) {
      const sapTotalLines = openLookup.soMaterialCount.get(soKey)?.size || 0;
      const distChl =
        normalizeDistChl(row.distributionChannel) || openLookup.soDistChl.get(soKey) || '';
      const jobIdx = order.length + 1;
      const safeDr = (drNorm || 'PARTY').replace(/[^A-Z0-9]+/g, '');
      job = {
        jobId: `${soKey}__${safeDr}__${jobIdx}`,
        salesOrder: rawSo,
        soKey,
        distChl,
        partyName: row.partyName || row.drCode || rawSo,
        drCode: row.drCode || '',
        agNo: row.agNo || '',
        route: row.route || '',
        minItemNo: 0,
        totalQty: 0,
        sapTotalLinesOnOrder: sapTotalLines,
        isPartialOrder: false,
        partialLineCount: 0,
        splitIndex: 1,
        splitTotal: 1,
        splitConfirmed: true,
        lines: [],
      };
      byPartyOrder.set(groupKey, job);
      order.push(groupKey);
    }

    for (const prod of matrix.products) {
      const qty = Math.round((Number(row.quantities[prod.key]) || 0) * 100) / 100;
      if (qty <= 0) continue;
      const matCode = (prod.materialCode || '').trim().toUpperCase();
      const matNorm = normalizeSapMaterialKey(matCode);
      const sloc = materialSlocs[matCode] || materialSlocs[normalizeSkuKey(matCode)] || 'FG01';
      const plant = normalizePlantCode(row.plantCodes?.[prod.key] || row.plantCode);
      const drOpen = drNorm
        ? openLookup.lineOpenQtyBySoDrMat.get(`${soKey}||${drNorm}||${matNorm}`)
        : undefined;
      const openQty =
        Math.round(((drOpen !== undefined ? drOpen : openLookup.lineOpenQty.get(`${soKey}||${matNorm}`)) || 0) * 100) /
        100;
      const isPartial = openQty > 0 && qty < openQty - 0.001;
      const multiItmSet = openLookup.lineItemNoSetBySoMat.get(`${soKey}||${matNorm}`);
      const hasUniqueSoMatItem = !multiItmSet || multiItmSet.size <= 1;
      const isSingleSoMatRow = (sameSoMatRowCount.get(`${soKey}||${matNorm}`) || 0) <= 1;
      const itemNo =
        (row.lineItemNos?.[prod.key] || '').trim() ||
        (drNorm ? openLookup.lineItemNoBySoDrMat.get(`${soKey}||${drNorm}||${matNorm}`) : '') ||
        (hasUniqueSoMatItem && isSingleSoMatRow ? openLookup.lineItemNoBySoMat.get(`${soKey}||${matNorm}`) : '') ||
        '';
      const itemNoNum = parseItemNoNum(itemNo);
      const punchStat =
        (drNorm && itemNoNum > 0 ? linePunchStats.get(`${soKey}||${drNorm}||${matNorm}||${itemNoNum}`) : undefined) ||
        (drNorm ? linePunchStats.get(`${soKey}||${drNorm}||${matNorm}`) : undefined) ||
        (itemNoNum > 0 ? linePunchStats.get(`${soKey}||*||${matNorm}||${itemNoNum}`) : undefined) ||
        (isSingleSoMatRow && !drNorm ? linePunchStats.get(`${soKey}||*||${matNorm}`) : undefined);
      const linePunched = Boolean(punchStat && punchStat.allPunched);
      const lineObdNo = punchStat ? Array.from(punchStat.obds).join(', ') : '';

      job.totalQty = Math.round((job.totalQty + qty) * 100) / 100;
      if (isPartial) job.partialLineCount += 1;

      const existing = job.lines.find((l) => l.materialNorm === matNorm);
      if (existing) {
        existing.qty = Math.round((existing.qty + qty) * 100) / 100;
        existing.origDemandQty = existing.qty;
        if (!existing.itemNo && itemNo) existing.itemNo = itemNo;
        existing.linePunched = Boolean(existing.linePunched && linePunched);
        if (lineObdNo && !existing.lineObdNo) existing.lineObdNo = lineObdNo;
        existing.isPartial = existing.openQty > 0 && existing.qty < existing.openQty - 0.001;
      } else {
        job.lines.push({
          itemNo,
          materialCode: matCode,
          materialNorm: matNorm,
          productDescription: prod.productDescription || matCode,
          qty,
          origDemandQty: qty,
          linePunched,
          ...(lineObdNo ? { lineObdNo } : {}),
          openQty,
          isPartial,
          sloc,
          plant,
        });
      }
    }
  }

  const builtOrders = order.map((k, originalIdx) => {
    const j = byPartyOrder.get(k)!;
    // Sort lines strictly by numeric SAP Item No ascending (handles DC 03 POS starting at 50/60 or shuffled lines)
    j.lines.sort((a, b) => {
      const na = parseItemNoNum(a.itemNo);
      const nb = parseItemNoNum(b.itemNo);
      if (na > 0 && nb > 0 && na !== nb) return na - nb;
      if (na > 0 && nb === 0) return -1;
      if (na === 0 && nb > 0) return 1;
      return a.materialCode.localeCompare(b.materialCode);
    });
    const drNorm = (j.drCode || '').trim().toUpperCase();
    j.minItemNo =
      computeMinItemNo(j.lines) ||
      (drNorm ? openLookup.minItemNoBySoDr.get(`${j.soKey}||${drNorm}`) || 0 : 0);
    const missingLine = j.sapTotalLinesOnOrder > 0 && j.lines.length < j.sapTotalLinesOnOrder;
    j.isPartialOrder = j.partialLineCount > 0 || missingLine;
    j.orderPunched = j.lines.length > 0 && j.lines.every((l) => Boolean(l.linePunched));
    const ordObds = Array.from(
      new Set(
        j.lines
          .map((l) => String(l.lineObdNo || '').trim())
          .filter(Boolean)
      )
    );
    if (ordObds.length > 0) j.orderObdNo = ordObds.join(', ');
    return { job: j, originalIdx };
  });

  // Always process orders STRICTLY in the exact Demand sheet row order (never re-sort rows by minItemNo!)
  builtOrders.sort((a, b) => a.originalIdx - b.originalIdx);

  return {
    demandId: matrix.demandId,
    vehicleNo: (matrix.vehicleNo || '').trim().toUpperCase(),
    colorCode: (matrix.colorCode || '').trim().toUpperCase(),
    dateIso: getLocalDateIso(),
    obdState,
    orders: builtOrders.map((x) => x.job),
  };
}

export function applyDc10SplitsToQueuePayload(
  payload: FioriVl01nQueuePayload,
  configs: Record<string, Dc10SplitConfig>,
  dc10SeparateSkus?: string[]
): FioriVl01nQueuePayload {
  const activePatterns =
    Array.isArray(dc10SeparateSkus) && dc10SeparateSkus.length > 0
      ? dc10SeparateSkus
      : payload.dc10SeparateSkus && payload.dc10SeparateSkus.length > 0
      ? payload.dc10SeparateSkus
      : loadDc10SeparateSkuPatterns();

  const trucks: FioriVl01nTruckQueue[] = payload.trucks.map((truck) => {
    const nextOrders: FioriVl01nSalesOrderJob[] = [];
    for (const job of truck.orders) {
      if (String(job.distChl || '').trim().replace(/^0+/, '') !== '10') {
        nextOrders.push(job);
        continue;
      }
      const cfg = configs[job.jobId];
      if (!cfg) {
        nextOrders.push(...planAutoDc10OrderJobs(job, activePatterns));
        continue;
      }
      if (cfg.count >= 2 && !cfg.confirmed) {
        nextOrders.push({ ...job, splitConfirmed: false });
        continue;
      }
      const count = Math.max(1, Math.min(4, Math.floor(Number(cfg.count) || 1)));
      if (count === 1 || job.lines.length <= 1) {
        nextOrders.push({
          ...job,
          splitIndex: 1,
          splitTotal: 1,
          splitConfirmed: true,
          ...(count === 1 ? { dc10ForceSingle: true } : {}),
        } as FioriVl01nSalesOrderJob);
        continue;
      }
      const buckets: FioriVl01nOrderLine[][] = Array.from({ length: count }, () => []);
      job.lines.forEach((ln) => {
        const rawAssign = cfg.lineAssignments[ln.materialNorm];
        const bIdx =
          typeof rawAssign === 'number' && rawAssign >= 1 && rawAssign <= count
            ? rawAssign - 1
            : count - 1;
        buckets[bIdx].push(ln);
      });
      const nonEmpty = buckets.filter((b) => b.length > 0);
      nonEmpty.forEach((bLines, idx) => {
        const totalQty = Math.round(bLines.reduce((s, l) => s + l.qty, 0) * 100) / 100;
        const partialLineCount = bLines.filter((l) => l.isPartial).length;
        const missingLine =
          job.sapTotalLinesOnOrder > 0 && bLines.length < job.sapTotalLinesOnOrder;
        nextOrders.push({
          ...job,
          jobId: `${job.jobId}__OBD${idx + 1}OF${nonEmpty.length}`,
          minItemNo: computeMinItemNo(bLines),
          totalQty,
          partialLineCount,
          isPartialOrder: partialLineCount > 0 || missingLine || nonEmpty.length > 1,
          splitIndex: idx + 1,
          splitTotal: nonEmpty.length,
          splitConfirmed: true,
          lines: bLines,
        });
      });
    }
    return { ...truck, orders: nextOrders };
  });

  return {
    ...payload,
    dc10SeparateSkus: activePatterns,
    trucks,
  };
}

export function buildFioriVl01nQueuePayload(params: {
  scope: 'current' | 'today' | 'date' | 'pending_all' | 'today_and_pending';
  selectedDemandIds?: string[];
  focusDemandId?: string;
  todayDateIso?: string;
  targetDateIso?: string;
  currentMatrix: DemandMatrixData | null;
  archive: ArchiveRecord[];
  cleanedData: CleanedOrderRow[];
  materialSlocs: Record<string, string>;
  demandMeta?: Record<string, { driverMobile?: string }>;
  skipAutoDc10Split?: boolean;
  dc10SeparateSkus?: string[];
}): FioriVl01nQueuePayload {
  const openLookup = buildOpenOrderLookup(params.cleanedData);
  const trucks: FioriVl01nTruckQueue[] = [];
  const todayIso = params.todayDateIso || getLocalDateIso();
  const wantDateIso = (params.targetDateIso || todayIso).trim();
  const getDriverMob = (demandId: string): string => {
    if (!params.demandMeta || !demandId) return '';
    const raw = demandId.trim();
    const up = raw.toUpperCase();
    const direct = params.demandMeta[raw] || params.demandMeta[up];
    if (direct?.driverMobile?.trim()) return direct.driverMobile.trim();
    for (const [k, v] of Object.entries(params.demandMeta)) {
      if (k.trim().toUpperCase() === up && v?.driverMobile?.trim()) {
        return v.driverMobile.trim();
      }
    }
    return '';
  };
  const selSet =
    Array.isArray(params.selectedDemandIds) && params.selectedDemandIds.length > 0
      ? new Set(params.selectedDemandIds.map((d) => String(d || '').trim().toUpperCase()))
      : null;

  if (
    !selSet &&
    params.scope === 'current' &&
    params.currentMatrix &&
    !params.currentMatrix.isMultiDemand
  ) {
    const recMatch = params.archive.filter(
      (r) => r.demandId.trim().toUpperCase() === params.currentMatrix!.demandId.trim().toUpperCase()
    );
    const punchedCount = recMatch.filter(
      (r) => (r.sapObdNo || '').trim() || /SAP\s*PUNCHED|BILLED/i.test(r.status || '')
    ).length;
    const state: 'OPEN' | 'PARTIAL' | 'PUNCHED' =
      punchedCount === 0
        ? 'OPEN'
        : punchedCount >= recMatch.length && recMatch.length > 0
        ? 'PUNCHED'
        : 'PARTIAL';
    const enrichedCurrent = enrichMatrixOrderMetadata(
      params.currentMatrix,
      params.cleanedData,
      params.archive
    );
    const tq = getTruckQueueFromMatrix(
      enrichedCurrent,
      params.materialSlocs,
      openLookup,
      state,
      recMatch
    );
    tq.dateIso = recMatch[0]?.dateTime ? getLocalDateIso(recMatch[0].dateTime) : todayIso;
    const curMob = getDriverMob(tq.demandId);
    if (curMob) tq.driverMobile = curMob;
    trucks.push(tq);
  } else {
    const grouped = new Map<string, ArchiveRecord[]>();
    const order: string[] = [];
    for (const rec of params.archive) {
      const did = (rec.demandId || '').trim();
      if (!did) continue;
      let list = grouped.get(did);
      if (!list) {
        list = [];
        grouped.set(did, list);
        order.push(did);
      }
      list.push(rec);
    }

    const focusUpper = String(params.focusDemandId || '').trim().toUpperCase();
    for (const did of order) {
      const didUpper = did.toUpperCase();
      if (selSet && !selSet.has(didUpper)) continue;
      const recs = grouped.get(did)!;
      const recDateIso = recs[0]?.dateTime ? getLocalDateIso(recs[0].dateTime) : todayIso;
      const punchedCount = recs.filter(
        (r) => (r.sapObdNo || '').trim() || /SAP\s*PUNCHED|BILLED/i.test(r.status || '')
      ).length;
      const state: 'OPEN' | 'PARTIAL' | 'PUNCHED' =
        punchedCount === 0 ? 'OPEN' : punchedCount >= recs.length ? 'PUNCHED' : 'PARTIAL';
      if (!selSet) {
        if (params.scope === 'today' && recDateIso !== todayIso) continue;
        if (params.scope === 'date' && recDateIso !== wantDateIso) continue;
        if (params.scope === 'pending_all' && state === 'PUNCHED') continue;
        // 'today_and_pending' keeps ALL today's demands (even punched, for balance/re-OBD)
        // PLUS ALL older demands that are still OPEN or PARTIAL!
        if (
          params.scope === 'today_and_pending' &&
          recDateIso !== todayIso &&
          state === 'PUNCHED' &&
          didUpper !== focusUpper
        ) {
          continue;
        }
      }
      const rebuilt = buildDemandMatrixFromArchiveIds(params.archive, [did]);
      if (!rebuilt) continue;
      const enriched = enrichMatrixOrderMetadata(rebuilt, params.cleanedData, params.archive);
      const tq = getTruckQueueFromMatrix(enriched, params.materialSlocs, openLookup, state, recs);
      tq.dateIso = recDateIso;
      const dm = getDriverMob(tq.demandId);
      if (dm) tq.driverMobile = dm;
      if (tq.orders.length > 0) trucks.push(tq);
    }

    if (params.currentMatrix && !params.currentMatrix.isMultiDemand) {
      const curDid = params.currentMatrix.demandId.trim();
      const matchesScope = selSet
        ? selSet.has(curDid.toUpperCase())
        : params.scope === 'date'
        ? wantDateIso === todayIso
        : true;
      if (matchesScope && !grouped.has(curDid)) {
        const enrichedCur = enrichMatrixOrderMetadata(
          params.currentMatrix,
          params.cleanedData,
          params.archive
        );
        const curTq = getTruckQueueFromMatrix(
          enrichedCur,
          params.materialSlocs,
          openLookup,
          'OPEN'
        );
        curTq.dateIso = todayIso;
        const dm = getDriverMob(curTq.demandId);
        if (dm) curTq.driverMobile = dm;
        if (curTq.orders.length > 0) trucks.push(curTq);
      }
    }
  }

  const dc10Patterns =
    Array.isArray(params.dc10SeparateSkus) && params.dc10SeparateSkus.length > 0
      ? params.dc10SeparateSkus
      : loadDc10SeparateSkuPatterns();

  const rawPayload: FioriVl01nQueuePayload = {
    app: 'GaadiDispatch-Fiori-VL01N',
    version: '1.0.0',
    generatedAt: new Date().toISOString(),
    focusDemandId: params.focusDemandId ? String(params.focusDemandId).trim() : undefined,
    dc10SeparateSkus: dc10Patterns,
    trucks,
  };

  return params.skipAutoDc10Split
    ? rawPayload
    : applyDc10SplitsToQueuePayload(rawPayload, {}, dc10Patterns);
}

export type Vl01nQueueScope = 'current' | 'today_and_pending' | 'today' | 'date' | 'pending_all';

export interface SkippedQueueOrderInfo {
  demandId: string;
  vehicleNo: string;
  dateIso: string;
  salesOrder: string;
  partyName: string;
  drCode?: string;
  totalQty: number;
  lineCount: number;
  reason: string;
}

export interface UnifiedVl01nQueueSummary {
  truckCount: number;
  totalOrders: number;
  totalLines: number;
  partialOrders: number;
  unconfirmedDc10: number;
  totalBags: number;
}

export interface UnifiedVl01nQueueState {
  basePayload: FioriVl01nQueuePayload;
  ledgerFiltered: ReturnType<typeof applySkuLedgerToQueuePayload>;
  skippedInBase: SkippedQueueOrderInfo[];
  skipFilteredPayload: FioriVl01nQueuePayload;
  effectivePayload: FioriVl01nQueuePayload;
  summary: UnifiedVl01nQueueSummary;
}

export function buildUnifiedVl01nQueueState(params: {
  scope: Vl01nQueueScope;
  targetDateIso?: string;
  selectedDemandIds?: string[];
  focusDemandId?: string;
  onlySalesOrder?: string;
  ignoreDoneSku?: boolean;
  currentMatrix: DemandMatrixData | null;
  archive: ArchiveRecord[];
  cleanedData: CleanedOrderRow[];
  materialSlocs: Record<string, string>;
  demandMeta?: Record<string, DemandLogisticsMeta>;
  skuLedger?: Record<string, SkuLedgerEntry> | null;
  extraSkippedOrders?: Array<{ demandId?: string; salesOrder?: string; reason?: string }>;
  dc10Configs?: Record<string, Dc10SplitConfig>;
  dc10SeparateSkus?: string[];
}): UnifiedVl01nQueueState {
  const ignoreDoneSku = params.ignoreDoneSku !== false;
  const focusDid =
    params.focusDemandId ||
    (params.currentMatrix && !params.currentMatrix.isMultiDemand
      ? params.currentMatrix.demandId
      : undefined);

  const basePayload = buildFioriVl01nQueuePayload({
    scope: params.scope,
    targetDateIso: params.targetDateIso,
    selectedDemandIds:
      Array.isArray(params.selectedDemandIds) && params.selectedDemandIds.length > 0
        ? params.selectedDemandIds
        : undefined,
    focusDemandId: focusDid,
    currentMatrix: params.currentMatrix,
    archive: params.archive,
    cleanedData: params.cleanedData,
    materialSlocs: params.materialSlocs,
    demandMeta: params.demandMeta,
    skipAutoDc10Split: true,
    dc10SeparateSkus: params.dc10SeparateSkus,
  });

  const ledgerFiltered = applySkuLedgerToQueuePayload(
    basePayload,
    params.skuLedger || {},
    ignoreDoneSku
  );

  // Build extra skip lookup from live extension skippedOrders if not yet in demandMeta
  const extraSkipMap = new Map<string, string>();
  for (const sk of params.extraSkippedOrders || []) {
    const did = String(sk?.demandId || '').trim().toUpperCase();
    const so = String(sk?.salesOrder || '').trim().toUpperCase();
    if (did && so) {
      extraSkipMap.set(`${did}::${so}`, String(sk?.reason || 'Skipped by Bot').trim());
    }
  }

  const getSkipEntry = (
    demandId: string,
    salesOrder: string
  ): { reason: string } | null => {
    const didUp = String(demandId || '').trim().toUpperCase();
    const soUp = String(salesOrder || '').trim().toUpperCase();
    if (!didUp || !soUp) return null;
    if (params.demandMeta) {
      const metaKey = Object.keys(params.demandMeta).find(
        (k) => k.trim().toUpperCase() === didUp
      );
      const skips = metaKey ? params.demandMeta[metaKey]?.botSkippedSos : undefined;
      if (skips) {
        const direct = skips[salesOrder] || skips[soUp];
        if (direct) return { reason: direct.reason || 'Skipped by User' };
        const matchedSoKey = Object.keys(skips).find(
          (k) => k.trim().toUpperCase() === soUp
        );
        if (matchedSoKey && skips[matchedSoKey]) {
          return { reason: skips[matchedSoKey].reason || 'Skipped by User' };
        }
      }
    }
    const extReason = extraSkipMap.get(`${didUp}::${soUp}`);
    if (extReason !== undefined) {
      return { reason: extReason || 'Skipped by Bot' };
    }
    return null;
  };

  const skippedInBase: SkippedQueueOrderInfo[] = [];
  const skippedSeen = new Set<string>();
  for (const t of ledgerFiltered.payload.trucks) {
    for (const o of t.orders) {
      if (o.orderPunched) continue;
      const skipHit = getSkipEntry(t.demandId, o.salesOrder);
      if (!skipHit) continue;
      const uniqKey = `${t.demandId.trim().toUpperCase()}::${o.salesOrder.trim().toUpperCase()}`;
      if (skippedSeen.has(uniqKey)) continue;
      skippedSeen.add(uniqKey);
      skippedInBase.push({
        demandId: t.demandId,
        vehicleNo: t.vehicleNo,
        dateIso: t.dateIso || '',
        salesOrder: o.salesOrder,
        partyName: o.partyName,
        drCode: o.drCode,
        totalQty: o.totalQty,
        lineCount: o.lines.length,
        reason: skipHit.reason,
      });
    }
  }

  const wantSo = String(params.onlySalesOrder || '').trim().toUpperCase();
  let skipFilteredPayload: FioriVl01nQueuePayload;
  if (wantSo) {
    const soTrucks = ledgerFiltered.payload.trucks
      .map((t) => {
        const kept = t.orders.filter(
          (o) => String(o.salesOrder || '').trim().toUpperCase() === wantSo
        );
        return kept.length > 0 ? { ...t, orders: kept } : null;
      })
      .filter((t): t is NonNullable<typeof t> => Boolean(t));
    skipFilteredPayload = { ...ledgerFiltered.payload, trucks: soTrucks };
  } else {
    const filteredTrucks = ledgerFiltered.payload.trucks
      .map((t) => {
        const keptOrders = t.orders.filter(
          (o) => !getSkipEntry(t.demandId, o.salesOrder)
        );
        return keptOrders.length > 0 ? { ...t, orders: keptOrders } : null;
      })
      .filter((t): t is NonNullable<typeof t> => Boolean(t));
    skipFilteredPayload = { ...ledgerFiltered.payload, trucks: filteredTrucks };
  }

  const effectivePayload = applyDc10SplitsToQueuePayload(
    skipFilteredPayload,
    params.dc10Configs || {},
    params.dc10SeparateSkus
  );

  let totalOrders = 0;
  let totalLines = 0;
  let partialOrders = 0;
  let unconfirmedDc10 = 0;
  let totalBags = 0;
  for (const t of effectivePayload.trucks) {
    totalOrders += t.orders.length;
    for (const o of t.orders) {
      totalLines += o.lines.length;
      totalBags += o.totalQty;
      if (o.isPartialOrder) partialOrders += 1;
      if (o.distChl === '10' && !o.splitConfirmed) unconfirmedDc10 += 1;
    }
  }

  return {
    basePayload,
    ledgerFiltered,
    skippedInBase,
    skipFilteredPayload,
    effectivePayload,
    summary: {
      truckCount: effectivePayload.trucks.length,
      totalOrders,
      totalLines,
      partialOrders,
      unconfirmedDc10,
      totalBags: Math.round(totalBags * 100) / 100,
    },
  };
}

export function parseCapturedObdLines(rawText: string): Array<{
  demandId: string;
  salesOrder: string;
  obdNo: string;
  vehicleNo: string;
}> {
  const results: Array<{
    demandId: string;
    salesOrder: string;
    obdNo: string;
    vehicleNo: string;
  }> = [];
  const lines = rawText
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter(Boolean);

  for (const line of lines) {
    // Expected format from extension: DEMAND_ID \t VEHICLE \t SO \t OBD
    // Also supports: SO \t OBD, or "SO: 123 -> OBD: PNL8126..."
    const parts = line
      .split(/\t|,|\||->|=>/)
      .map((p) => p.trim())
      .filter(Boolean);
    if (parts.length >= 4 && /^PNL\d+|^\d{7,10}$/i.test(parts[3])) {
      results.push({
        demandId: parts[0],
        vehicleNo: parts[1],
        salesOrder: parts[2],
        obdNo: parts[3].toUpperCase(),
      });
    } else if (parts.length === 3 && /^PNL\d+|^\d{7,10}$/i.test(parts[2])) {
      results.push({
        demandId: '',
        vehicleNo: parts[0],
        salesOrder: parts[1],
        obdNo: parts[2].toUpperCase(),
      });
    } else if (parts.length === 2) {
      results.push({
        demandId: '',
        vehicleNo: '',
        salesOrder: parts[0],
        obdNo: parts[1].toUpperCase(),
      });
    } else {
      const mObd = line.match(/\b(PNL\d{6,10}|8\d{7,9})\b/i);
      const mSo = line.match(/\b(PNL0\d{5,8}|\d{7,10})\b/i);
      if (mObd) {
        results.push({
          demandId: '',
          vehicleNo: '',
          salesOrder: mSo && mSo[1].toUpperCase() !== mObd[1].toUpperCase() ? mSo[1] : '',
          obdNo: mObd[1].toUpperCase(),
        });
      }
    }
  }
  return results;
}

export function publishVl01nQueueToExtension(
  payload: FioriVl01nQueuePayload,
  copyToClipboard = true,
  opts?: { preserveCursor?: boolean; replaceAll?: boolean }
): void {
  if (typeof window === 'undefined' || !payload || !Array.isArray(payload.trucks)) return;
  if (payload.trucks.length === 0) return;
  try {
    localStorage.setItem(
      'gd_vl01n_latest_queue',
      JSON.stringify({ ts: Date.now(), queue: payload })
    );
  } catch {
    // ignore storage errors
  }
  try {
    window.postMessage(
      {
        source: 'GD_APP_QUEUE',
        action: 'LOAD_QUEUE',
        queue: payload,
        autoOpenSap: true,
        preserveCursor: opts?.preserveCursor ?? false,
        replaceAll: opts?.replaceAll !== false,
      },
      '*'
    );
  } catch {
    // ignore postMessage errors
  }
  if (copyToClipboard && typeof navigator !== 'undefined' && navigator.clipboard?.writeText) {
    try {
      const json = JSON.stringify(payload, null, 2);
      void navigator.clipboard.writeText(json).catch(() => {});
    } catch {
      // ignore clipboard focus errors
    }
  }
}

export function syncLiveVl01nQueueToExtension(payload: FioriVl01nQueuePayload): void {
  if (typeof window === 'undefined' || !payload || !Array.isArray(payload.trucks)) return;
  const ts = Date.now();
  if (payload.trucks.length === 0) {
    clearVl01nQueueInExtension();
    return;
  }
  try {
    localStorage.setItem(
      'gd_vl01n_latest_queue',
      JSON.stringify({ ts, queue: payload })
    );
  } catch {
    // ignore storage errors
  }
  try {
    window.postMessage(
      {
        source: 'GD_APP_QUEUE',
        action: 'LOAD_QUEUE',
        queue: payload,
        autoOpenSap: true,
        preserveCursor: true,
        replaceAll: true,
      },
      '*'
    );
  } catch {
    // ignore postMessage errors
  }
  try {
    window.dispatchEvent(
      new CustomEvent('gd-vl01n-queue-updated', { detail: { ts, queue: payload } })
    );
  } catch {
    // ignore event errors
  }
}

export function cacheVl01nQueueForPull(payload: FioriVl01nQueuePayload): void {
  if (typeof window === 'undefined' || !payload || !Array.isArray(payload.trucks)) return;
  if (payload.trucks.length === 0) return;
  const ts = Date.now();
  try {
    localStorage.setItem(
      'gd_vl01n_latest_queue',
      JSON.stringify({ ts, queue: payload })
    );
  } catch {
    // ignore storage errors
  }
  try {
    window.dispatchEvent(
      new CustomEvent('gd-vl01n-queue-updated', { detail: { ts, queue: payload } })
    );
  } catch {
    // ignore event errors
  }
}

export function clearVl01nQueueInExtension(): void {
  if (typeof window === 'undefined') return;
  try {
    localStorage.removeItem('gd_vl01n_latest_queue');
  } catch {
    // ignore
  }
  try {
    window.postMessage({ source: 'GD_APP_QUEUE', action: 'CLEAR_QUEUE' }, '*');
  } catch {
    // ignore
  }
}

export function mergeSkuLedgerByUpdatedAt(
  base: Record<string, SkuLedgerEntry> | null | undefined,
  incoming: Record<string, SkuLedgerEntry> | null | undefined
): { merged: Record<string, SkuLedgerEntry>; changed: boolean } {
  const safeBase = base && typeof base === 'object' ? base : {};
  const safeInc = incoming && typeof incoming === 'object' ? incoming : {};
  const merged: Record<string, SkuLedgerEntry> = { ...safeBase };
  let changed = false;

  for (const [k, incEntry] of Object.entries(safeInc)) {
    if (!incEntry || typeof incEntry !== 'object') continue;
    const prevEntry = merged[k];
    if (!prevEntry) {
      merged[k] = incEntry;
      changed = true;
      continue;
    }
    const prevTs = Number(prevEntry.updatedAt || 0);
    const incTs = Number(incEntry.updatedAt || 0);
    const prevAny = prevEntry as SkuLedgerEntry & { manualBotDone?: boolean };
    const incAny = incEntry as SkuLedgerEntry & { manualBotDone?: boolean };
    const prevDone = prevEntry.lastStatus === 'DONE' || Boolean(prevAny.manualBotDone);
    const incDone = incEntry.lastStatus === 'DONE' || Boolean(incAny.manualBotDone);
    if (
      incTs > prevTs ||
      (incTs === prevTs && incDone && !prevDone) ||
      (incTs === prevTs && (Number(incEntry.punchedQty || 0) > Number(prevEntry.punchedQty || 0)))
    ) {
      merged[k] = {
        ...prevEntry,
        ...incEntry,
        obds: Array.from(
          new Set([
            ...(Array.isArray(prevEntry.obds) ? prevEntry.obds : []),
            ...(Array.isArray(incEntry.obds) ? incEntry.obds : []),
          ].filter(Boolean))
        ),
      };
      changed = true;
    }
  }
  return { merged, changed };
}

export function syncSkuLedgerToExtension(ledger: Record<string, SkuLedgerEntry>): void {
  if (typeof window === 'undefined' || !ledger || typeof ledger !== 'object') return;
  try {
    window.dispatchEvent(
      new CustomEvent('gd-vl01n-sku-ledger-sync', {
        detail: { ledger, ts: Date.now() },
      })
    );
  } catch {
    // ignore
  }
}

export function requestVl01nSyncFromExtension(): void {
  if (typeof window === 'undefined') return;
  try {
    window.dispatchEvent(new CustomEvent('gd-vl01n-pull-obds'));
  } catch {
    // ignore
  }
}

export function buildManualDoneEntriesForOrder(
  truck: Pick<FioriVl01nTruckQueue, 'demandId' | 'vehicleNo'>,
  order: Pick<FioriVl01nSalesOrderJob, 'salesOrder' | 'drCode' | 'partyName' | 'lines' | 'splitIndex' | 'splitTotal'>,
  existingLedger?: Record<string, SkuLedgerEntry> | null,
  nowTs: number = Date.now()
): Record<string, SkuLedgerEntry & { manualBotDone?: boolean }> {
  const out: Record<string, SkuLedgerEntry & { manualBotDone?: boolean }> = {};
  const demandId = String(truck.demandId || '').trim();
  if (!demandId || !Array.isArray(order.lines)) return out;
  for (const ln of order.lines) {
    if (!ln) continue;
    const mat = String(ln.materialCode || ln.materialNorm || '').trim().toUpperCase();
    if (!mat) continue;
    const key = makeSkuLedgerKey(demandId, order.salesOrder, mat, ln.itemNo, order.drCode);
    const prev = existingLedger ? existingLedger[key] : undefined;
    const dQty = Math.max(
      prev ? Number(prev.demandQty) || 0 : 0,
      Math.round((Number(ln.origDemandQty || ln.qty || 0)) * 1000) / 1000
    );
    const obds =
      prev && Array.isArray(prev.obds) && prev.obds.length > 0 ? prev.obds.slice() : ['MANUAL'];
    out[key] = {
      key,
      demandId,
      vehicleNo: String(truck.vehicleNo || prev?.vehicleNo || '').trim().toUpperCase(),
      salesOrder: String(order.salesOrder || prev?.salesOrder || '').trim(),
      drCode: String(order.drCode || prev?.drCode || '').trim(),
      partyName: String(order.partyName || prev?.partyName || '').trim(),
      itemNo: String(ln.itemNo || prev?.itemNo || '').trim(),
      materialCode: mat,
      materialNorm: stripSkuVariantSuffix(mat),
      demandQty: dQty,
      punchedQty: dQty,
      remainingQty: 0,
      obds,
      lastStatus: 'DONE',
      manualBotDone: true,
      updatedAt: nowTs,
    };
  }
  return out;
}

export function buildManualDoneEntriesForTruck(
  truck: Pick<FioriVl01nTruckQueue, 'demandId' | 'vehicleNo' | 'orders'>,
  existingLedger?: Record<string, SkuLedgerEntry> | null,
  nowTs: number = Date.now()
): Record<string, SkuLedgerEntry & { manualBotDone?: boolean }> {
  const out: Record<string, SkuLedgerEntry & { manualBotDone?: boolean }> = {};
  const wantD = String(truck.demandId || '').trim().toUpperCase();
  if (!wantD) return out;
  if (existingLedger && typeof existingLedger === 'object') {
    for (const [k, e] of Object.entries(existingLedger)) {
      if (!e || String(e.demandId || '').trim().toUpperCase() !== wantD) continue;
      const dQty = Math.max(
        Number(e.demandQty) || 0,
        Number(e.punchedQty) || 0,
        Number(e.remainingQty) || 0
      );
      const obds = Array.isArray(e.obds) && e.obds.length > 0 ? e.obds.slice() : ['MANUAL'];
      out[k] = {
        ...e,
        demandQty: Math.round(dQty * 1000) / 1000,
        punchedQty: Math.round(dQty * 1000) / 1000,
        remainingQty: 0,
        obds,
        lastStatus: 'DONE',
        manualBotDone: true,
        updatedAt: nowTs,
      };
    }
  }
  for (const ord of truck.orders || []) {
    Object.assign(out, buildManualDoneEntriesForOrder(truck, ord, existingLedger, nowTs));
  }
  return out;
}

export function clearVl01nDemandMemoryInExtension(
  demandId: string,
  salesOrder?: string,
  materialCode?: string
): void {
  if (typeof window === 'undefined' || !demandId) return;
  const wantD = String(demandId || '').trim().toUpperCase();
  const wantS = salesOrder ? normalizeSalesOrderKey(salesOrder) : '';
  const wantM = materialCode ? stripSkuVariantSuffix(materialCode) : '';
  try {
    const raw = localStorage.getItem(SKU_LEDGER_MIRROR_KEY);
    if (raw) {
      const parsed = JSON.parse(raw) as Record<string, SkuLedgerEntry>;
      if (parsed && typeof parsed === 'object') {
        let changed = false;
        for (const k of Object.keys(parsed)) {
          const e = parsed[k];
          if (!e) continue;
          if (String(e.demandId || '').trim().toUpperCase() !== wantD) continue;
          if (wantS && normalizeSalesOrderKey(e.salesOrder) !== wantS) continue;
          if (wantM && stripSkuVariantSuffix(e.materialNorm || e.materialCode) !== wantM) continue;
          delete parsed[k];
          changed = true;
        }
        if (changed) {
          localStorage.setItem(SKU_LEDGER_MIRROR_KEY, JSON.stringify(parsed));
          window.postMessage({ source: 'GD_BOT_SKU_LEDGER', ledger: parsed }, '*');
        }
      }
    }
  } catch {
    // ignore storage errors
  }
  try {
    window.dispatchEvent(
      new CustomEvent('gd-vl01n-sku-ledger-clear-demand', {
        detail: {
          demandId: wantD,
          salesOrder: salesOrder ? String(salesOrder).trim() : '',
          materialCode: materialCode ? String(materialCode).trim().toUpperCase() : '',
          activateReObd: true,
        },
      })
    );
  } catch {
    // ignore event errors
  }
}

export function buildSeedLedgerFromArchive(
  archive: ArchiveRecord[],
  existingLedger?: Record<string, SkuLedgerEntry> | null
): Record<string, SkuLedgerEntry> {
  const out: Record<string, SkuLedgerEntry> = {};
  const nowTs = Date.now();
  if (!Array.isArray(archive)) return out;
  for (const rec of archive) {
    if (!rec) continue;
    const obdRaw = String(rec.sapObdNo || '').trim().toUpperCase();
    const isPunched = Boolean(obdRaw) || /SAP\s*PUNCHED|BILLED/i.test(rec.status || '');
    if (!isPunched) continue;
    const demandId = String(rec.demandId || '').trim();
    const salesOrder = String(rec.salesOrder || '').trim();
    const materialCode = String(rec.materialCode || '').trim().toUpperCase();
    if (!demandId || !salesOrder || !materialCode) continue;
    const itemNo = String(rec.lineItemNo || '').trim();
    const drCode = String(rec.drCode || '').trim().toUpperCase();
    const key = makeSkuLedgerKey(demandId, salesOrder, materialCode, itemNo, drCode);
    const existing = existingLedger ? existingLedger[key] : undefined;
    const qty = Math.round((Number(rec.qty) || 0) * 1000) / 1000;
    const obds = obdRaw
      ? obdRaw
          .split(/[\s,;]+/)
          .map((x) => x.trim().toUpperCase())
          .filter(Boolean)
      : [];
    const prevObds = Array.isArray(existing?.obds) ? existing!.obds : [];
    const mergedObds = Array.from(new Set([...prevObds, ...obds]));
    const nextDemand = Math.max(qty, Number(existing?.demandQty) || 0);
    // Do NOT overwrite an existing partial entry unless the archive explicitly carries a real OBD number
    if (
      existing &&
      existing.lastStatus === 'PARTIAL' &&
      Number(existing.remainingQty) > 0.001 &&
      obds.length === 0
    ) {
      continue;
    }
    const prevRec = out[key];
    if (prevRec) {
      prevRec.demandQty = Math.round((prevRec.demandQty + qty) * 1000) / 1000;
      prevRec.punchedQty = prevRec.demandQty;
      prevRec.remainingQty = 0;
      prevRec.obds = Array.from(new Set([...prevRec.obds, ...mergedObds]));
      continue;
    }
    out[key] = {
      key,
      demandId,
      vehicleNo: String(rec.vehicleNo || '').trim().toUpperCase(),
      salesOrder,
      drCode,
      partyName: String(rec.partyName || '').trim(),
      itemNo,
      materialCode,
      materialNorm: stripSkuVariantSuffix(materialCode),
      demandQty: nextDemand,
      punchedQty: nextDemand,
      remainingQty: 0,
      obds: mergedObds,
      lastStatus: 'DONE',
      updatedAt: nowTs,
    };
  }
  return out;
}

export function seedVl01nLedgerInExtension(
  archive: ArchiveRecord[],
  existingLedger?: Record<string, SkuLedgerEntry> | null,
  skipDemandIds?: string[]
): { seededCount: number; mergedLedger: Record<string, SkuLedgerEntry> } {
  const skipSet = new Set((skipDemandIds || []).map((d) => String(d || '').trim().toUpperCase()));
  const rawSeed = buildSeedLedgerFromArchive(archive, existingLedger);
  const filteredSeed: Record<string, SkuLedgerEntry> = {};
  for (const [k, ent] of Object.entries(rawSeed)) {
    if (skipSet.has(ent.demandId.trim().toUpperCase())) continue;
    filteredSeed[k] = ent;
  }
  const mergedLedger: Record<string, SkuLedgerEntry> = {
    ...(existingLedger && typeof existingLedger === 'object' ? existingLedger : {}),
    ...filteredSeed,
  };
  if (typeof window !== 'undefined') {
    try {
      localStorage.setItem(SKU_LEDGER_MIRROR_KEY, JSON.stringify(mergedLedger));
      window.postMessage({ source: 'GD_BOT_SKU_LEDGER', ledger: mergedLedger }, '*');
    } catch {
      // ignore storage errors
    }
    try {
      window.dispatchEvent(
        new CustomEvent('gd-vl01n-seed-ledger', {
          detail: { entries: filteredSeed, skipDemandIds: Array.from(skipSet) },
        })
      );
      window.dispatchEvent(new CustomEvent('gd-vl01n-pull-obds'));
    } catch {
      // ignore event errors
    }
  }
  return { seededCount: Object.keys(filteredSeed).length, mergedLedger };
}

export function publishVl01nDemandSignal(signal: {
  type: 'REOBD_ACTIVE' | 'NEW_ORDER_ADDED';
  demandId: string;
  vehicleNo?: string;
  reason?: string;
  newSalesOrders?: string[];
}): void {
  if (typeof window === 'undefined' || !signal.demandId) return;
  const did = String(signal.demandId || '').trim();
  const didUp = did.toUpperCase();
  const entry: DemandBotSignalEntry = {
    demandId: did,
    vehicleNo: signal.vehicleNo ? String(signal.vehicleNo).trim().toUpperCase() : '',
    reason: signal.reason || '',
    type: signal.type,
    newSalesOrders: Array.isArray(signal.newSalesOrders) ? signal.newSalesOrders : undefined,
    ts: Date.now(),
  };
  try {
    const mirrorKey =
      signal.type === 'REOBD_ACTIVE' ? REOBD_DEMANDS_MIRROR_KEY : NEW_ORDER_ALERTS_MIRROR_KEY;
    const raw = localStorage.getItem(mirrorKey);
    const map = raw ? (JSON.parse(raw) as Record<string, DemandBotSignalEntry>) : {};
    map[didUp] = entry;
    localStorage.setItem(mirrorKey, JSON.stringify(map));
    window.postMessage(
      {
        source:
          signal.type === 'REOBD_ACTIVE' ? 'GD_BOT_REOBD_DEMANDS' : 'GD_BOT_NEW_ORDER_ALERTS',
        map,
        ...(signal.type === 'REOBD_ACTIVE'
          ? { reObdDemands: map }
          : { newOrderAlerts: map }),
      },
      '*'
    );
  } catch {
    // ignore storage errors
  }
  try {
    window.dispatchEvent(new CustomEvent('gd-vl01n-demand-signal', { detail: entry }));
  } catch {
    // ignore event errors
  }
}

export const PAUSE_BEFORE_PGI_MIRROR_KEY = 'gd_vl01n_pause_before_pgi_mirror';

export function loadPauseBeforePgiSetting(): boolean {
  if (typeof window === 'undefined') return false;
  try {
    const raw = localStorage.getItem(PAUSE_BEFORE_PGI_MIRROR_KEY);
    if (!raw) return false;
    if (raw === '1' || raw === 'true') return true;
    if (raw === '0' || raw === 'false') return false;
    const parsed = JSON.parse(raw);
    return Boolean(parsed && parsed.enabled);
  } catch {
    return false;
  }
}

export function savePauseBeforePgiSetting(enabled: boolean): boolean {
  const clean = Boolean(enabled);
  const ts = Date.now();
  if (typeof window === 'undefined') return clean;
  try {
    localStorage.setItem(
      PAUSE_BEFORE_PGI_MIRROR_KEY,
      JSON.stringify({ enabled: clean, ts })
    );
  } catch {
    // ignore storage errors
  }
  try {
    window.dispatchEvent(
      new CustomEvent('gd-vl01n-pause-pgi-set', { detail: { enabled: clean, ts } })
    );
  } catch {
    // ignore event errors
  }
  try {
    window.postMessage(
      { source: 'GD_APP_QUEUE', action: 'SET_PAUSE_BEFORE_PGI', enabled: clean, ts },
      '*'
    );
  } catch {
    // ignore postMessage errors
  }
  return clean;
}

export const SAVE_OBD_ONLY_MIRROR_KEY = 'gd_vl01n_save_obd_only_mirror';

export function loadSaveObdOnlySetting(): boolean {
  if (typeof window === 'undefined') return false;
  try {
    const raw = localStorage.getItem(SAVE_OBD_ONLY_MIRROR_KEY);
    if (!raw) return false;
    if (raw === '1' || raw === 'true') return true;
    if (raw === '0' || raw === 'false') return false;
    const parsed = JSON.parse(raw);
    return Boolean(parsed && parsed.enabled);
  } catch {
    return false;
  }
}

export function saveSaveObdOnlySetting(enabled: boolean): boolean {
  const clean = Boolean(enabled);
  const ts = Date.now();
  if (typeof window === 'undefined') return clean;
  try {
    localStorage.setItem(
      SAVE_OBD_ONLY_MIRROR_KEY,
      JSON.stringify({ enabled: clean, ts })
    );
  } catch {
    // ignore storage errors
  }
  try {
    window.dispatchEvent(
      new CustomEvent('gd-vl01n-save-obd-set', { detail: { enabled: clean, ts } })
    );
  } catch {
    // ignore event errors
  }
  try {
    window.postMessage(
      { source: 'GD_APP_QUEUE', action: 'SET_SAVE_OBD_ONLY', enabled: clean, ts },
      '*'
    );
  } catch {
    // ignore postMessage errors
  }
  return clean;
}

export type BatchSplitMode = 'button_only' | 'with_picking_plus';
export const BATCH_SPLIT_MODE_MIRROR_KEY = 'gd_vl01n_batch_split_mode_v66_mirror';

export function loadBatchSplitModeSetting(): BatchSplitMode {
  if (typeof window === 'undefined') return 'with_picking_plus';
  try {
    const raw = localStorage.getItem(BATCH_SPLIT_MODE_MIRROR_KEY);
    if (!raw) return 'with_picking_plus';
    if (raw === 'with_picking_plus' || raw === 'button_only') return raw;
    const parsed = JSON.parse(raw);
    return parsed && parsed.mode === 'button_only' ? 'button_only' : 'with_picking_plus';
  } catch {
    return 'with_picking_plus';
  }
}

export function saveBatchSplitModeSetting(mode: BatchSplitMode): BatchSplitMode {
  const clean: BatchSplitMode = mode === 'button_only' ? 'button_only' : 'with_picking_plus';
  const ts = Date.now();
  if (typeof window === 'undefined') return clean;
  try {
    localStorage.setItem(
      BATCH_SPLIT_MODE_MIRROR_KEY,
      JSON.stringify({ mode: clean, ts })
    );
  } catch {
    // ignore storage errors
  }
  try {
    window.dispatchEvent(
      new CustomEvent('gd-vl01n-batch-mode-set', { detail: { mode: clean, ts } })
    );
  } catch {
    // ignore event errors
  }
  try {
    window.postMessage(
      { source: 'GD_APP_QUEUE', action: 'SET_BATCH_SPLIT_MODE', mode: clean, ts },
      '*'
    );
  } catch {
    // ignore postMessage errors
  }
  return clean;
}

/* =====================================================================
   CHROME / EDGE EXTENSION (MANIFEST V3) FILES — ZERO EXTERNAL DEPS, NO innerHTML
   ===================================================================== */

const EXT_VL01N_ICON_B64 = 'iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAAARUlEQVR4nGPgF9f6P5CYYdA4QNbvBl3xqANGHTDqAJIcQC4YdcCoA0YdMOqAUQeMOmD4OIAWeNQBow4YdQCGAwYKD7gDAK59dyCkW2eYAAAAAElFTkSuQmCC';

function base64ToUint8ArrayVl01n(b64: string): Uint8Array {
  const bin = atob(b64);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i += 1) bytes[i] = bin.charCodeAt(i);
  return bytes;
}

const EXT_MANIFEST_JSON = JSON.stringify(
  {
    manifest_version: 3,
    name: 'GaadiDispatch SAP Fiori VL01N Bot',
    version: '8.17.0',
    description:
      'Edge & Chrome SAP S/4HANA Cloud VL01N Workstation v8.17: True 2-way App/Mobile/Bot sync (Bot-Done & ledger sync across devices, live auto-pull without clipboard hijack) + all v8.16-v8.9 8+ line features.',
    icons: {
      '32': 'icon.png',
      '48': 'icon.png',
      '128': 'icon.png',
    },
    permissions: ['storage', 'tabs', 'activeTab', 'scripting', 'clipboardRead', 'clipboardWrite', 'notifications'],
    host_permissions: ['<all_urls>'],
    background: {
      service_worker: 'background.js',
    },
    action: {
      default_title: 'GaadiDispatch VL01N Bot (Alt+Shift+B)',
      default_popup: 'popup.html',
    },
    commands: {
      'toggle-hud': {
        suggested_key: {
          default: 'Alt+Shift+B',
          mac: 'Alt+Shift+B',
        },
        description: 'Open or close the GaadiDispatch VL01N Bot panel on SAP tab',
      },
      'stop-autorun': {
        suggested_key: {
          default: 'Alt+Shift+S',
          mac: 'Alt+Shift+S',
        },
        description: 'Immediately stop Auto-Run loop',
      },
    },
    content_scripts: [
      {
        matches: ['<all_urls>'],
        all_frames: true,
        run_at: 'document_idle',
        js: ['content.js'],
      },
    ],
  },
  null,
  2
);

const EXT_BACKGROUND_JS = `// GaadiDispatch SAP Fiori VL01N Bot v8.17 — Edge & Chrome Pro Auto-Sync Service Worker
const KEY_QUEUE = 'gd_vl01n_queue';
const KEY_CURSOR = 'gd_vl01n_cursor';
const KEY_LOG = 'gd_vl01n_obd_log';
const KEY_CAL = 'gd_vl01n_calibration';
const KEY_HUD_TABS = 'gd_vl01n_hud_tabs';
const KEY_HUD_FORCE = 'gd_vl01n_hud_force';
const KEY_HUD_SIZE = 'gd_vl01n_hud_size';
const KEY_AUTORUN = 'gd_vl01n_autorun';
const KEY_CLEARED_TS = 'gd_vl01n_cleared_ts';
const KEY_POLICY = 'gd_vl01n_stock_policy';
const KEY_SKIP_ERR = 'gd_vl01n_skip_on_error';
const KEY_SKIPPED_LOG = 'gd_vl01n_skipped_log';
const KEY_SKU_LEDGER = 'gd_vl01n_sku_ledger';
const KEY_IGNORE_DONE = 'gd_vl01n_ignore_done_sku';
const KEY_PAUSE_BEFORE_PGI = 'gd_vl01n_pause_before_pgi';
const KEY_PAUSE_BEFORE_PGI_TS = 'gd_vl01n_pause_before_pgi_ts';
const KEY_SAVE_OBD_ONLY = 'gd_vl01n_save_obd_only';
const KEY_SAVE_OBD_ONLY_TS = 'gd_vl01n_save_obd_only_ts';
const KEY_BATCH_MODE = 'gd_vl01n_batch_split_mode_v66';
const KEY_BATCH_MODE_TS = 'gd_vl01n_batch_split_mode_v66_ts';
const KEY_SOUND_ALERTS = 'gd_vl01n_sound_alerts';
const KEY_AUTO_NEXT_TRUCK = 'gd_vl01n_auto_next_truck';
const KEY_SPEED_PROFILE = 'gd_vl01n_speed_profile';
const KEY_HUD_STYLE = 'gd_vl01n_hud_style';
const KEY_DC10_SEPS = 'gd_vl01n_dc10_sep_skus';
const KEY_REOBD_DEMANDS = 'gd_vl01n_reobd_demands';
const KEY_NEW_ORDER_ALERTS = 'gd_vl01n_new_order_alerts';
const KEY_SAP_BASE_URL = 'gd_vl01n_sap_base_url';
const KEY_VARIANCE_LOG = 'gd_vl01n_variance_log_v80';
const KEY_PAUSE_ON_SHORT = 'gd_vl01n_pause_on_short_v80';
const DEFAULT_SAP_BASE_URL_BG = 'https://my423196.s4hana.cloud.sap/ui';
const DEFAULT_DC10_SEPS_BG = ['FG500012', 'FG500001', 'FG500023', 'FG500039', 'FG500014N*'];

function rememberSapBaseUrlBg(rawUrl) {
  const u = String(rawUrl || '');
  if (!/s4hana|sap\\.com|sap\\.corp/i.test(u)) return;
  try {
    const parsed = new URL(u);
    if (!/^https?:/i.test(parsed.protocol)) return;
    const base = parsed.origin + (parsed.pathname && parsed.pathname !== '/' ? parsed.pathname.split('#')[0] : '/ui');
    chrome.storage.local.set({ [KEY_SAP_BASE_URL]: base });
  } catch (e) {}
}

function normDc10SepsBg(raw) {
  const arr = Array.isArray(raw)
    ? raw
    : String(raw || '').split(/[\\n,;|\\s]+/).map((s) => s.trim()).filter(Boolean);
  const out = [];
  const seen = {};
  for (let i = 0; i < arr.length; i++) {
    const clean = String(arr[i] || '').trim().toUpperCase().replace(/\\s+/g, '');
    if (clean && !seen[clean]) {
      seen[clean] = true;
      out.push(clean);
    }
  }
  return out.length > 0 ? out : DEFAULT_DC10_SEPS_BG.slice();
}

function normalizeHudStyleBg(raw) {
  const s = (raw && typeof raw === 'object') ? raw : {};
  const theme = (s.theme === 'dark' || s.theme === 'fiori' || s.theme === 'contrast') ? s.theme : 'light';
  const density = (s.density === 'compact' || s.density === 'comfort') ? s.density : 'normal';
  const op = Number(s.opacity);
  const opacity = (op === 0.92 || op === 0.82) ? op : 1;
  const dock = s.dock === 'left' ? 'left' : 'right';
  const collapsed = Boolean(s.collapsed);
  const showCal = s.showCal !== false;
  const posLeft = typeof s.posLeft === 'number' && !Number.isNaN(s.posLeft) ? Math.round(s.posLeft) : null;
  const posTop = typeof s.posTop === 'number' && !Number.isNaN(s.posTop) ? Math.round(s.posTop) : null;
  return { theme, density, opacity, dock, collapsed, showCal, posLeft, posTop };
}

function normalizeHudSizeBg(raw) {
  const src = (raw && typeof raw === 'object') ? raw : {};
  const w = Math.round(Number(src.width) || 348);
  const clampedW = Math.max(255, Math.min(680, w));
  const rawMh = Number(src.maxHeight) || 0;
  const clampedMh = rawMh > 0 ? Math.max(260, Math.min(1400, Math.round(rawMh))) : 0;
  const preset = (src.preset === 'S' || src.preset === 'M' || src.preset === 'L' || src.preset === 'custom')
    ? src.preset
    : (clampedW <= 295 ? 'S' : clampedW >= 415 ? 'L' : 'M');
  const fs = Number(src.fontScale);
  const fontScale = (!Number.isNaN(fs) && fs >= 0.85 && fs <= 1.25) ? Math.round(fs * 100) / 100 : (preset === 'S' ? 0.93 : preset === 'L' ? 1.07 : 1.0);
  return { width: clampedW, maxHeight: clampedMh, preset, fontScale };
}

function mergeQueueTrucksBg(existingQueue, incomingPayload, replaceAll) {
  if (!incomingPayload || !Array.isArray(incomingPayload.trucks)) return incomingPayload;
  if (replaceAll || !existingQueue || !Array.isArray(existingQueue.trucks) || existingQueue.trucks.length === 0) {
    return incomingPayload;
  }
  const seen = {};
  const merged = [];
  for (let i = 0; i < incomingPayload.trucks.length; i++) {
    const tr = incomingPayload.trucks[i];
    if (!tr) continue;
    const dKey = String(tr.demandId || '').trim().toUpperCase();
    if (dKey) seen[dKey] = true;
    merged.push(tr);
  }
  for (let i = 0; i < existingQueue.trucks.length; i++) {
    const oldTr = existingQueue.trucks[i];
    if (!oldTr) continue;
    const dKey = String(oldTr.demandId || '').trim().toUpperCase();
    if (dKey && seen[dKey]) continue;
    if (dKey) seen[dKey] = true;
    merged.push(oldTr);
    if (merged.length >= 40) break;
  }
  return Object.assign({}, incomingPayload, { trucks: merged });
}

function normSoBg(raw) {
  const s = String(raw || '').trim().toUpperCase();
  if (!s) return '';
  return /^\\d+$/.test(s) ? (s.replace(/^0+/, '') || '0') : s;
}
function stripSuffixBg(raw) {
  const s = String(raw || '').trim().toUpperCase().replace(/\\s+/g, '').replace(/\\*+$/g, '');
  if (!s) return '';
  if (/^\\d+$/.test(s)) return s.replace(/^0+/, '') || '0';
  const m = s.match(/^([A-Z]*\\d{4,})(?:[-_]?[A-Z]+\\d*)?$/);
  return m ? m[1] : s;
}
function makeSplitObdTagBg(ord) {
  if (!ord) return '';
  const tot = Number(ord.splitTotal || 1);
  if (tot <= 1) return '';
  const idx = Math.max(1, Number(ord.splitIndex || 1));
  return 'OBD' + idx + 'OF' + tot;
}
function makeLedgerKeyBg(demandId, salesOrder, matCode, itemNo, splitTag, drCode) {
  const d = String(demandId || '').trim().toUpperCase();
  const s = normSoBg(salesOrder);
  const m = stripSuffixBg(matCode);
  const itm = parseInt(String(itemNo || '').replace(/\\D+/g, ''), 10);
  const dr = String(drCode || '').trim().toUpperCase();
  const st = splitTag ? ('||' + String(splitTag).trim().toUpperCase()) : '';
  if (!Number.isNaN(itm) && itm > 0) return d + '||' + s + '||' + m + '||' + itm + st;
  if (dr) return d + '||' + s + '||' + m + '||DR:' + dr + st;
  return d + '||' + s + '||' + m + st;
}

function findLedgerEntryBg(ledger, demandId, salesOrder, matCode, itemNo, splitTag, drCode) {
  if (!ledger || typeof ledger !== 'object') return null;
  const wantD = String(demandId || '').trim().toUpperCase();
  const wantS = normSoBg(salesOrder);
  const wantM = stripSuffixBg(matCode);
  const wantItmRaw = parseInt(String(itemNo || '').replace(/\\D+/g, ''), 10);
  const wantItm = (!Number.isNaN(wantItmRaw) && wantItmRaw > 0) ? wantItmRaw : 0;
  const wantDr = String(drCode || '').trim().toUpperCase();

  if (splitTag) {
    if (wantItm > 0) {
      const ks1 = makeLedgerKeyBg(wantD, wantS, wantM, wantItm, splitTag);
      if (ledger[ks1]) return ledger[ks1];
    }
    if (wantDr) {
      const ksDr = makeLedgerKeyBg(wantD, wantS, wantM, '', splitTag, wantDr);
      if (ledger[ksDr]) return ledger[ksDr];
    }
    const ks2 = makeLedgerKeyBg(wantD, wantS, wantM, '', splitTag);
    const eKs2 = ledger[ks2];
    if (eKs2) {
      const eItm2 = parseInt(String(eKs2.itemNo || '').replace(/\\D+/g, ''), 10) || 0;
      const eDr2 = String(eKs2.drCode || '').trim().toUpperCase();
      if (!(wantItm > 0 && eItm2 > 0 && eItm2 !== wantItm) && !(wantDr && eDr2 && eDr2 !== wantDr)) return eKs2;
    }
    return null;
  }

  // 1. Exact SAP Item No key match
  if (wantItm > 0) {
    const k1 = makeLedgerKeyBg(wantD, wantS, wantM, wantItm);
    const e1 = ledger[k1];
    if (e1 && !e1.isSplitSlice) {
      const eDr1 = String(e1.drCode || '').trim().toUpperCase();
      if (!wantDr || !eDr1 || eDr1 === wantDr) return e1;
    }
  }
  // 2. Exact DR key match
  if (wantDr) {
    const kDr = makeLedgerKeyBg(wantD, wantS, wantM, '', '', wantDr);
    const eDrEntry = ledger[kDr];
    if (eDrEntry && !eDrEntry.isSplitSlice) {
      const eItmDr = parseInt(String(eDrEntry.itemNo || '').replace(/\\D+/g, ''), 10) || 0;
      if (wantItm === 0 || eItmDr === 0 || eItmDr === wantItm) return eDrEntry;
    }
  }
  // 3. Base legacy key match — strictly reject any itemNo or DR conflict!
  const k2 = makeLedgerKeyBg(wantD, wantS, wantM, '');
  const e2 = ledger[k2];
  if (e2 && !e2.isSplitSlice) {
    const eItm2 = parseInt(String(e2.itemNo || '').replace(/\\D+/g, ''), 10) || 0;
    const eDr2 = String(e2.drCode || '').trim().toUpperCase();
    const itmConflict = wantItm > 0 && eItm2 > 0 && eItm2 !== wantItm;
    const drConflict = Boolean(wantDr && eDr2 && eDr2 !== wantDr);
    if (!itmConflict && !drConflict && (wantItm === 0 || eItm2 === wantItm || (wantDr && eDr2 === wantDr))) {
      return e2;
    }
  }

  // 4. Full scan with strict non-conflict guard
  const keys = Object.keys(ledger);
  let drMatch = null;
  let legacyBlank = null;
  for (let i = 0; i < keys.length; i++) {
    const e = ledger[keys[i]];
    if (!e || e.isSplitSlice) continue;
    if (wantD && String(e.demandId || '').trim().toUpperCase() !== wantD) continue;
    if (normSoBg(e.salesOrder) !== wantS) continue;
    if (stripSuffixBg(e.materialNorm || e.materialCode) !== wantM) continue;
    const eItmRaw = parseInt(String(e.itemNo || '').replace(/\\D+/g, ''), 10);
    const eItm = (!Number.isNaN(eItmRaw) && eItmRaw > 0) ? eItmRaw : 0;
    const eDr = String(e.drCode || '').trim().toUpperCase();
    if (wantItm > 0 && eItm > 0 && eItm !== wantItm) continue;
    if (wantDr && eDr && eDr !== wantDr) continue;
    if (wantItm > 0 && eItm === wantItm) return e;
    if (wantDr && eDr === wantDr && !drMatch) drMatch = e;
    if (wantItm === 0 && !wantDr && eItm === 0 && !eDr && !legacyBlank) legacyBlank = e;
  }
  return drMatch || legacyBlank;
}

function computeTruckTallyBg(truck, ledger) {
  if (!truck || !Array.isArray(truck.orders) || truck.orders.length === 0) {
    return { demandQty: 0, punchedQty: 0, shortQty: 0, doneOrders: 0, totalOrders: 0, status: 'EMPTY' };
  }
  let demandQty = 0;
  let punchedQty = 0;
  let doneOrders = 0;
  const seenLedgerKeys = {};
  const orders = truck.orders;
  for (let oi = 0; oi < orders.length; oi++) {
    const ord = orders[oi];
    if (!ord) continue;
    const lines = Array.isArray(ord.lines) ? ord.lines : [];
    let ordAllDone = lines.length > 0;
    for (let li = 0; li < lines.length; li++) {
      const ln = lines[li];
      if (!ln) continue;
      const q = Math.max(0, Number(ln.qty || 0));
      demandQty += q;
      const splitTag = makeSplitObdTagBg(ord);
      const e = findLedgerEntryBg(ledger, truck.demandId, ord.salesOrder, ln.materialNorm || ln.materialCode, ln.itemNo, splitTag, ord.drCode);
      if (!e || e.lastStatus !== 'DONE') ordAllDone = false;
      const lk = makeLedgerKeyBg(truck.demandId, ord.salesOrder, ln.materialNorm || ln.materialCode, ln.itemNo, splitTag, ord.drCode);
      if (e && !seenLedgerKeys[lk]) {
        seenLedgerKeys[lk] = true;
        punchedQty += Math.max(0, Number(e.punchedQty || 0));
      }
    }
    if (ordAllDone) doneOrders += 1;
  }
  demandQty = Math.round(demandQty * 100) / 100;
  punchedQty = Math.round(Math.min(demandQty, punchedQty) * 100) / 100;
  const shortQty = Math.max(0, Math.round((demandQty - punchedQty) * 100) / 100);
  const status = demandQty <= 0 ? 'EMPTY' : (punchedQty <= 0.001 ? 'OPEN' : (shortQty <= 0.001 ? 'MATCH' : 'SHORT'));
  return { demandQty, punchedQty, shortQty, doneOrders, totalOrders: orders.length, status };
}

function computeBalanceSummaryBg(ledger) {
  let balanceCount = 0;
  let balanceBags = 0;
  if (!ledger || typeof ledger !== 'object') return { balanceCount: 0, balanceBags: 0 };
  const keys = Object.keys(ledger);
  for (let i = 0; i < keys.length; i++) {
    const e = ledger[keys[i]];
    if (!e || e.isSplitSlice) continue;
    const rem = Number(e.remainingQty || 0);
    if (rem > 0.001) {
      balanceCount += 1;
      balanceBags = Math.round((balanceBags + rem) * 100) / 100;
    }
  }
  return { balanceCount, balanceBags };
}

function buildLiveStatusBg(res) {
  const q = res[KEY_QUEUE] && Array.isArray(res[KEY_QUEUE].trucks) ? res[KEY_QUEUE] : null;
  const trucks = q ? q.trucks : [];
  const cur = res[KEY_CURSOR] || { truckIdx: 0, orderIdx: 0 };
  const ti = trucks.length > 0 ? Math.max(0, Math.min(trucks.length - 1, Number(cur.truckIdx) || 0)) : 0;
  const truck = trucks[ti] || null;
  const orders = truck && Array.isArray(truck.orders) ? truck.orders : [];
  const oi = orders.length > 0 ? Math.max(0, Math.min(orders.length - 1, Number(cur.orderIdx) || 0)) : 0;
  const order = orders[oi] || null;
  const ar = res[KEY_AUTORUN] || { running: false, phase: 'IDLE', ts: 0 };
  const log = Array.isArray(res[KEY_LOG]) ? res[KEY_LOG] : [];
  const skipped = Array.isArray(res[KEY_SKIPPED_LOG]) ? res[KEY_SKIPPED_LOG] : [];
  const ledger = (res[KEY_SKU_LEDGER] && typeof res[KEY_SKU_LEDGER] === 'object') ? res[KEY_SKU_LEDGER] : {};
  const reObdMap = (res[KEY_REOBD_DEMANDS] && typeof res[KEY_REOBD_DEMANDS] === 'object') ? res[KEY_REOBD_DEMANDS] : {};
  const newOrdMap = (res[KEY_NEW_ORDER_ALERTS] && typeof res[KEY_NEW_ORDER_ALERTS] === 'object') ? res[KEY_NEW_ORDER_ALERTS] : {};
  const varLog = Array.isArray(res[KEY_VARIANCE_LOG]) ? res[KEY_VARIANCE_LOG] : [];
  const shortVarianceBags = Math.round(varLog.reduce((s, v) => s + Math.max(0, Number((v && v.shortQty) || 0)), 0) * 100) / 100;
  const unackedVarianceCount = varLog.filter((v) => v && !v.ack).length;
  const balSum = computeBalanceSummaryBg(ledger);
  const lastLog = log.length > 0 ? log[log.length - 1] : null;
  const tally = computeTruckTallyBg(truck, ledger);
  return {
    app: 'VL01N',
    version: '8.17.0',
    running: Boolean(ar.running),
    phase: String(ar.phase || 'IDLE'),
    pauseBeforePgi: Boolean(res[KEY_PAUSE_BEFORE_PGI]),
    saveObdOnly: Boolean(res[KEY_SAVE_OBD_ONLY]),
    pauseOnShort: Boolean(res[KEY_PAUSE_ON_SHORT]),
    demandId: truck ? String(truck.demandId || '') : '',
    vehicleNo: truck ? String(truck.vehicleNo || '') : '',
    colorCode: truck ? String(truck.colorCode || '') : '',
    salesOrder: order ? String(order.salesOrder || '') : '',
    partyName: order ? String(order.partyName || '') : '',
    orderIndex: order ? (oi + 1) : 0,
    truckOrders: orders.length,
    truckIndex: truck ? (ti + 1) : 0,
    totalTrucks: trucks.length,
    obdCount: log.length,
    lastObdNo: lastLog ? String(lastLog.obdNo || '') : '',
    skippedCount: skipped.length,
    balanceCount: balSum.balanceCount,
    balanceBags: balSum.balanceBags,
    shortVarianceCount: varLog.length,
    shortVarianceBags,
    unackedVarianceCount,
    reObdCount: Object.keys(reObdMap).length,
    newOrderCount: Object.keys(newOrdMap).length,
    tally,
    autoContinueTruck: Boolean(res[KEY_AUTO_NEXT_TRUCK]),
    batchSplitMode: res[KEY_BATCH_MODE] === 'button_only' ? 'button_only' : 'with_picking_plus',
    ignoreDoneSku: res[KEY_IGNORE_DONE] !== false,
    skipOnError: res[KEY_SKIP_ERR] !== false,
    drCode: order ? String(order.drCode || '') : '',
    splitIndex: order && Number(order.splitIndex || 0) ? Number(order.splitIndex) : 0,
    splitTotal: order && Number(order.splitTotal || 0) ? Number(order.splitTotal) : 0,
    recentLogs: log.slice(-5).reverse().map((x) => ({
      demandId: String((x && x.demandId) || ''),
      vehicleNo: String((x && x.vehicleNo) || ''),
      salesOrder: String((x && x.salesOrder) || ''),
      obdNo: String((x && x.obdNo) || ''),
      drCode: String((x && x.drCode) || ''),
      at: Number((x && x.at) || 0),
    })),
    skippedOrders: skipped.slice(-5).reverse().map((x) => ({
      demandId: String((x && x.demandId) || ''),
      vehicleNo: String((x && x.vehicleNo) || ''),
      salesOrder: String((x && x.salesOrder) || ''),
      reason: String((x && x.reason) || ''),
      at: Number((x && x.at) || 0),
    })),
    statusMsg: String((ar && ar.statusMsg) || (lastLog && lastLog.obdNo ? ('Last OBD: ' + lastLog.obdNo) : '')),
    speedProfile: (res[KEY_SPEED_PROFILE] === 'turbo' || res[KEY_SPEED_PROFILE] === 'slow') ? res[KEY_SPEED_PROFILE] : 'sync',
    sapBaseUrl: String(res[KEY_SAP_BASE_URL] || DEFAULT_SAP_BASE_URL_BG),
    sapTabOpen: typeof res.__sapTabOpen === 'boolean' ? res.__sapTabOpen : undefined,
    updatedAt: Date.now(),
  };
}

function broadcastLiveStatusBg() {
  chrome.storage.local.get(
    [KEY_QUEUE, KEY_CURSOR, KEY_LOG, KEY_AUTORUN, KEY_SKIPPED_LOG, KEY_SKU_LEDGER, KEY_PAUSE_BEFORE_PGI, KEY_SAVE_OBD_ONLY, KEY_PAUSE_ON_SHORT, KEY_VARIANCE_LOG, KEY_SPEED_PROFILE, KEY_REOBD_DEMANDS, KEY_NEW_ORDER_ALERTS, KEY_AUTO_NEXT_TRUCK, KEY_BATCH_MODE, KEY_IGNORE_DONE, KEY_SKIP_ERR, KEY_SAP_BASE_URL],
    (res) => {
      chrome.tabs.query({}, (tabs) => {
        const sapTabs = (tabs || []).filter((t) => t && /s4hana|sap\\.com|OutboundDelivery|sap-vl01n-demo=1/i.test(String(t.url || '')));
        if (sapTabs.length > 0) rememberSapBaseUrlBg(sapTabs[0].url);
        const enriched = Object.assign({}, res, { __sapTabOpen: sapTabs.length > 0 });
        broadcastToAllTabs({ type: 'PUSH_LIVE_STATUS_TO_APP', status: buildLiveStatusBg(enriched) });
      });
    }
  );
}

function setVl01nTabHud(tabId, open, closeAll, cb) {
  chrome.storage.local.get([KEY_HUD_TABS], (res) => {
    let hudTabs = (res[KEY_HUD_TABS] && typeof res[KEY_HUD_TABS] === 'object') ? Object.assign({}, res[KEY_HUD_TABS]) : {};
    if (closeAll) {
      hudTabs = {};
      chrome.storage.local.set({ [KEY_HUD_TABS]: hudTabs, [KEY_HUD_FORCE]: false }, () => {
        broadcastToAllTabs({ type: 'HUD_VISIBILITY', open: false, force: false, closeAll: true });
        if (cb) cb(false);
      });
      return;
    }
    if (tabId) {
      if (open) hudTabs[tabId] = true;
      else delete hudTabs[tabId];
      chrome.storage.local.set({ [KEY_HUD_TABS]: hudTabs, [KEY_HUD_FORCE]: Boolean(open) }, () => {
        chrome.tabs.sendMessage(tabId, { type: 'HUD_VISIBILITY', open: Boolean(open), force: Boolean(open), tabId }).catch(() => {});
        if (cb) cb(Boolean(open));
      });
    } else if (cb) {
      cb(false);
    }
  });
}

if (chrome.tabs && chrome.tabs.onRemoved) {
  chrome.tabs.onRemoved.addListener((tabId) => {
    chrome.storage.local.get([KEY_HUD_TABS], (res) => {
      const hudTabs = (res[KEY_HUD_TABS] && typeof res[KEY_HUD_TABS] === 'object') ? Object.assign({}, res[KEY_HUD_TABS]) : {};
      if (hudTabs[tabId]) {
        delete hudTabs[tabId];
        chrome.storage.local.set({ [KEY_HUD_TABS]: hudTabs });
      }
    });
  });
}

const autoOpenedVa02TabIds = {};
function isForbiddenVa02TabBg(tab) {
  if (!tab) return false;
  const u = String(tab.pendingUrl || tab.url || '');
  const t = String(tab.title || '');
  if (!u && !t) return false;
  if (/OutboundDelivery[-_]?create|VL01N/i.test(u)) return false;
  return /SalesOrder[-_]?(?:change|manage|display)|\\bVA0[23]\\b|Change%20Sales%20Order|Change\\s+Sales\\s+Order|Display\\s+Sales\\s+Order/i.test(u + ' ' + t);
}

function guardCloseForbiddenVa02TabBg(tab, fromCreate) {
  if (!tab || !tab.id) return;
  if (fromCreate) {
    autoOpenedVa02TabIds[tab.id] = Date.now();
  }
  const trackedAt = autoOpenedVa02TabIds[tab.id] || 0;
  const isNewlySpawned = Boolean(fromCreate || tab.openerTabId || (trackedAt && Date.now() - trackedAt < 25000));
  if (!isNewlySpawned || !isForbiddenVa02TabBg(tab)) return;
  chrome.storage.local.get([KEY_AUTORUN], (res) => {
    const ar = res[KEY_AUTORUN];
    if (!ar || !ar.running) return;
    delete autoOpenedVa02TabIds[tab.id];
    if (tab.openerTabId) {
      try { chrome.tabs.update(tab.openerTabId, { active: true }).catch(() => {}); } catch (e) {}
    }
    try { chrome.tabs.remove(tab.id).catch(() => {}); } catch (e) {}
  });
}

if (chrome.tabs && chrome.tabs.onCreated) {
  chrome.tabs.onCreated.addListener((tab) => {
    guardCloseForbiddenVa02TabBg(tab, true);
  });
}
if (chrome.tabs && chrome.tabs.onUpdated) {
  chrome.tabs.onUpdated.addListener((_tabId, changeInfo, tab) => {
    if (changeInfo && (changeInfo.url || changeInfo.title || changeInfo.status === 'loading')) {
      guardCloseForbiddenVa02TabBg(tab, false);
    }
  });
}
if (chrome.tabs && chrome.tabs.onRemoved) {
  chrome.tabs.onRemoved.addListener((tabId) => {
    delete autoOpenedVa02TabIds[tabId];
  });
}

chrome.commands.onCommand.addListener((command) => {
  if (command === 'toggle-hud') {
    chrome.tabs.query({ active: true, currentWindow: true }, (tabs) => {
      const tid = (tabs && tabs[0] && tabs[0].id) ? tabs[0].id : null;
      if (!tid) return;
      chrome.storage.local.get([KEY_HUD_TABS], (res) => {
        const hudTabs = (res[KEY_HUD_TABS] && typeof res[KEY_HUD_TABS] === 'object') ? res[KEY_HUD_TABS] : {};
        const next = !Boolean(hudTabs[tid]);
        setVl01nTabHud(tid, next, false);
      });
    });
  } else if (command === 'stop-autorun') {
    chrome.storage.local.set({ [KEY_AUTORUN]: { running: false, phase: 'IDLE', ts: Date.now() } }, () => {
      broadcastToActiveTab({ type: 'FORCE_STOP' });
      broadcastLiveStatusBg();
    });
  }
});

chrome.runtime.onMessage.addListener((msg, sender, sendResponse) => {
  if (!msg || !msg.type) return false;

  if (msg.type === 'GET_STATE') {
    const tid = (sender && sender.tab && sender.tab.id) ? sender.tab.id : (msg.tabId || null);
    chrome.storage.local.get([KEY_QUEUE, KEY_CURSOR, KEY_LOG, KEY_CAL, KEY_HUD_TABS, KEY_HUD_FORCE, KEY_HUD_SIZE, KEY_AUTORUN, KEY_POLICY, KEY_SKIP_ERR, KEY_SKIPPED_LOG, KEY_SKU_LEDGER, KEY_IGNORE_DONE, KEY_PAUSE_BEFORE_PGI, KEY_PAUSE_BEFORE_PGI_TS, KEY_SAVE_OBD_ONLY, KEY_SAVE_OBD_ONLY_TS, KEY_BATCH_MODE, KEY_BATCH_MODE_TS, KEY_SOUND_ALERTS, KEY_AUTO_NEXT_TRUCK, KEY_SPEED_PROFILE, KEY_HUD_STYLE, KEY_DC10_SEPS, KEY_REOBD_DEMANDS, KEY_NEW_ORDER_ALERTS, KEY_VARIANCE_LOG, KEY_PAUSE_ON_SHORT], (res) => {
      const hudTabs = (res[KEY_HUD_TABS] && typeof res[KEY_HUD_TABS] === 'object') ? res[KEY_HUD_TABS] : {};
      const hudOpen = tid ? Boolean(hudTabs[tid]) : Object.keys(hudTabs).length > 0;
      const batchSplitMode = res[KEY_BATCH_MODE] === 'button_only' ? 'button_only' : 'with_picking_plus';
      const speedProfile = (res[KEY_SPEED_PROFILE] === 'turbo' || res[KEY_SPEED_PROFILE] === 'slow') ? res[KEY_SPEED_PROFILE] : 'sync';
      const dc10SeparateSkus = normDc10SepsBg(
        Array.isArray(res[KEY_DC10_SEPS]) && res[KEY_DC10_SEPS].length > 0
          ? res[KEY_DC10_SEPS]
          : (res[KEY_QUEUE] && Array.isArray(res[KEY_QUEUE].dc10SeparateSkus) ? res[KEY_QUEUE].dc10SeparateSkus : DEFAULT_DC10_SEPS_BG)
      );
      sendResponse({
        queue: res[KEY_QUEUE] || null,
        cursor: res[KEY_CURSOR] || { truckIdx: 0, orderIdx: 0 },
        log: res[KEY_LOG] || [],
        calibration: res[KEY_CAL] || {},
        hudOpen,
        hudForce: Boolean(hudOpen && res[KEY_HUD_FORCE]),
        hudSize: normalizeHudSizeBg(res[KEY_HUD_SIZE]),
        autoRun: res[KEY_AUTORUN] || { running: false, phase: 'IDLE', ts: 0 },
        stockPolicy: res[KEY_POLICY] || 'take_atp',
        skipOnError: res[KEY_SKIP_ERR] !== false,
        skippedLog: Array.isArray(res[KEY_SKIPPED_LOG]) ? res[KEY_SKIPPED_LOG] : [],
        skuLedger: (res[KEY_SKU_LEDGER] && typeof res[KEY_SKU_LEDGER] === 'object') ? res[KEY_SKU_LEDGER] : {},
        ignoreDoneSku: res[KEY_IGNORE_DONE] !== false,
        pauseBeforePgi: Boolean(res[KEY_PAUSE_BEFORE_PGI]),
        pauseBeforePgiTs: Number(res[KEY_PAUSE_BEFORE_PGI_TS] || 0),
        saveObdOnly: Boolean(res[KEY_SAVE_OBD_ONLY]),
        saveObdOnlyTs: Number(res[KEY_SAVE_OBD_ONLY_TS] || 0),
        pauseOnShort: Boolean(res[KEY_PAUSE_ON_SHORT]),
        varianceLog: Array.isArray(res[KEY_VARIANCE_LOG]) ? res[KEY_VARIANCE_LOG] : [],
        batchSplitMode,
        batchSplitModeTs: Number(res[KEY_BATCH_MODE_TS] || 0),
        soundAlerts: res[KEY_SOUND_ALERTS] !== false,
        autoContinueTruck: Boolean(res[KEY_AUTO_NEXT_TRUCK]),
        speedProfile,
        hudStyle: normalizeHudStyleBg(res[KEY_HUD_STYLE]),
        dc10SeparateSkus,
        reObdDemands: (res[KEY_REOBD_DEMANDS] && typeof res[KEY_REOBD_DEMANDS] === 'object') ? res[KEY_REOBD_DEMANDS] : {},
        newOrderAlerts: (res[KEY_NEW_ORDER_ALERTS] && typeof res[KEY_NEW_ORDER_ALERTS] === 'object') ? res[KEY_NEW_ORDER_ALERTS] : {},
      });
    });
    return true;
  }

  if (msg.type === 'SET_QUEUE') {
    const payload = msg.payload;
    const isAutoFromApp = Boolean(msg.autoOpenSap);
    const preserveCursor = Boolean(msg.preserveCursor);
    const replaceAll = Boolean(msg.replaceAll || (payload && payload.replaceAll));
    chrome.storage.local.get([KEY_QUEUE, KEY_CURSOR, KEY_HUD_TABS, KEY_HUD_FORCE, KEY_AUTORUN, KEY_SKU_LEDGER, KEY_REOBD_DEMANDS, KEY_NEW_ORDER_ALERTS], (prev) => {
      const existingQueue = prev[KEY_QUEUE] && Array.isArray(prev[KEY_QUEUE].trucks) && prev[KEY_QUEUE].trucks.length > 0 ? prev[KEY_QUEUE] : null;
      const keepLive = preserveCursor && Boolean(existingQueue);
      const prevCursor = prev[KEY_CURSOR] || { truckIdx: 0, orderIdx: 0 };
      const existingHudTabs = (prev[KEY_HUD_TABS] && typeof prev[KEY_HUD_TABS] === 'object') ? Object.assign({}, prev[KEY_HUD_TABS]) : {};
      const mergedPayload = mergeQueueTrucksBg(existingQueue, payload, replaceAll);

      // BUG-FIX v7.18: Never overwrite live split Multi-OBD slices or active running truck order slice on background refresh!
      const isAutoRunningNow = Boolean(prev[KEY_AUTORUN] && prev[KEY_AUTORUN].running);
      if (keepLive && existingQueue && Array.isArray(existingQueue.trucks) && mergedPayload && Array.isArray(mergedPayload.trucks)) {
        const oldTruckByDid = {};
        for (let i = 0; i < existingQueue.trucks.length; i++) {
          const otr = existingQueue.trucks[i];
          if (otr && otr.demandId) oldTruckByDid[String(otr.demandId).trim().toUpperCase()] = otr;
        }
        const activeRunDid = (isAutoRunningNow && existingQueue.trucks[prevCursor.truckIdx])
          ? String(existingQueue.trucks[prevCursor.truckIdx].demandId || '').trim().toUpperCase()
          : '';
        for (let i = 0; i < mergedPayload.trucks.length; i++) {
          const ntr = mergedPayload.trucks[i];
          if (!ntr || !ntr.demandId) continue;
          const dUp = String(ntr.demandId).trim().toUpperCase();
          const otr = oldTruckByDid[dUp];
          if (!otr || !Array.isArray(otr.orders) || otr.orders.length === 0) continue;
          const hasSplits = otr.orders.some((o) => Number((o && o.splitTotal) || 1) > 1);
          if (hasSplits || (isAutoRunningNow && dUp === activeRunDid)) {
            mergedPayload.trucks[i] = Object.assign({}, ntr, { orders: otr.orders.slice() });
          }
        }
      }

      const curLedger = (prev[KEY_SKU_LEDGER] && typeof prev[KEY_SKU_LEDGER] === 'object') ? Object.assign({}, prev[KEY_SKU_LEDGER]) : {};
      const reObdMap = (prev[KEY_REOBD_DEMANDS] && typeof prev[KEY_REOBD_DEMANDS] === 'object') ? Object.assign({}, prev[KEY_REOBD_DEMANDS]) : {};
      const newOrdMap = (prev[KEY_NEW_ORDER_ALERTS] && typeof prev[KEY_NEW_ORDER_ALERTS] === 'object') ? Object.assign({}, prev[KEY_NEW_ORDER_ALERTS]) : {};
      let ledgerChanged = false;
      let reObdChanged = false;
      let newOrdChanged = false;
      const nowTs = Date.now();

      const oldOrdersByDemand = {};
      if (existingQueue && Array.isArray(existingQueue.trucks)) {
        for (let ti = 0; ti < existingQueue.trucks.length; ti++) {
          const otr = existingQueue.trucks[ti];
          if (!otr) continue;
          const odUp = String(otr.demandId || '').trim().toUpperCase();
          if (!odUp) continue;
          if (!oldOrdersByDemand[odUp]) oldOrdersByDemand[odUp] = {};
          const oList = Array.isArray(otr.orders) ? otr.orders : [];
          for (let oi = 0; oi < oList.length; oi++) {
            const ns = normSoBg(oList[oi] && oList[oi].salesOrder);
            if (ns) oldOrdersByDemand[odUp][ns] = true;
          }
        }
      }

      if (mergedPayload && Array.isArray(mergedPayload.trucks)) {
        const orderMatSets = {};
        for (let ti = 0; ti < mergedPayload.trucks.length; ti++) {
          const tr = mergedPayload.trucks[ti];
          if (!tr) continue;
          const dUp = String(tr.demandId || '').trim().toUpperCase();
          const trOrders = Array.isArray(tr.orders) ? tr.orders : [];
          let hadDoneOrPunchedInDemand = false;
          const newlyAddedSos = [];
          const oldSoMap = oldOrdersByDemand[dUp] || null;
          if (tr.reObdActive && dUp) {
            reObdMap[dUp] = {
              demandId: tr.demandId || dUp,
              vehicleNo: tr.vehicleNo || '',
              reason: tr.reObdReason || 'Cancelled OBD / Updated Demand',
              type: 'REOBD_ACTIVE',
              ts: nowTs,
            };
            reObdChanged = true;
          }
          for (let oi = 0; oi < trOrders.length; oi++) {
            const ord = trOrders[oi];
            if (!ord) continue;
            const soNorm = normSoBg(ord.salesOrder);
            const sk = dUp + '||' + soNorm;
            if (!orderMatSets[sk]) orderMatSets[sk] = {};
            if (ord.orderPunched) hadDoneOrPunchedInDemand = true;
            const oLines = Array.isArray(ord.lines) ? ord.lines : [];
            let ordHasAnyLedgerOrPunch = Boolean(ord.orderPunched);
            for (let li = 0; li < oLines.length; li++) {
              const ln = oLines[li];
              if (!ln) continue;
              const ms = stripSuffixBg(ln.materialNorm || ln.materialCode);
              if (ms) orderMatSets[sk][ms] = true;
              const e = findLedgerEntryBg(curLedger, tr.demandId, ord.salesOrder, ln.materialNorm || ln.materialCode, ln.itemNo, makeSplitObdTagBg(ord), ord.drCode);
              if (e) {
                ordHasAnyLedgerOrPunch = true;
                hadDoneOrPunchedInDemand = true;
                const incomingOrig = Math.round((Number(ln.origDemandQty || ln.qty || 0)) * 1000) / 1000;
                if (!e.isSplitSlice && incomingOrig > Number(e.demandQty || 0) + 0.001) {
                  const pQty = Math.max(0, Number(e.punchedQty || 0));
                  const nextRem = Math.max(0, Math.round((incomingOrig - pQty) * 1000) / 1000);
                  curLedger[e.key] = Object.assign({}, e, {
                    demandQty: incomingOrig,
                    remainingQty: nextRem,
                    lastStatus: nextRem <= 0.001 && pQty > 0 ? 'DONE' : (pQty > 0 ? 'PARTIAL' : 'PENDING'),
                    updatedAt: nowTs,
                  });
                  ledgerChanged = true;
                  if (dUp) {
                    reObdMap[dUp] = {
                      demandId: tr.demandId || dUp,
                      vehicleNo: tr.vehicleNo || '',
                      reason: 'Qty updated (' + (ln.materialCode || '') + ': ' + e.demandQty + ' -> ' + incomingOrig + ')',
                      type: 'REOBD_ACTIVE',
                      ts: nowTs,
                    };
                    reObdChanged = true;
                  }
                }
              }
            }
            if (oldSoMap && Object.keys(oldSoMap).length > 0 && soNorm && !oldSoMap[soNorm] && !ordHasAnyLedgerOrPunch) {
              newlyAddedSos.push(String(ord.salesOrder || soNorm));
            }
          }
          if (tr.hasNewOrders && dUp) {
            newOrdMap[dUp] = {
              demandId: tr.demandId || dUp,
              vehicleNo: tr.vehicleNo || '',
              reason: 'Naya Party / Order add hua (' + (Array.isArray(tr.newOrderKeys) ? tr.newOrderKeys.join(', ') : '') + ')',
              type: 'NEW_ORDER_ADDED',
              newSalesOrders: Array.isArray(tr.newOrderKeys) ? tr.newOrderKeys : [],
              ts: nowTs,
            };
            newOrdChanged = true;
          } else if (newlyAddedSos.length > 0 && hadDoneOrPunchedInDemand && dUp) {
            newOrdMap[dUp] = {
              demandId: tr.demandId || dUp,
              vehicleNo: tr.vehicleNo || '',
              reason: 'Purane demand me naya order/party add hua: ' + newlyAddedSos.join(', '),
              type: 'NEW_ORDER_ADDED',
              newSalesOrders: newlyAddedSos,
              ts: nowTs,
            };
            newOrdChanged = true;
          }
        }
        if (Object.keys(curLedger).length > 0) {
          const lKeys = Object.keys(curLedger);
          for (let ki = 0; ki < lKeys.length; ki++) {
            const k = lKeys[ki];
            const e = curLedger[k];
            if (!e) continue;
            const dUp = String(e.demandId || '').trim().toUpperCase();
            const sk = dUp + '||' + normSoBg(e.salesOrder);
            const presentMats = orderMatSets[sk];
            if (presentMats) {
              const oldMs = stripSuffixBg(e.materialNorm || e.materialCode);
              if (oldMs && !presentMats[oldMs]) {
                if ((e.punchedQty > 0 || e.lastStatus === 'DONE') && dUp) {
                  reObdMap[dUp] = {
                    demandId: e.demandId || dUp,
                    vehicleNo: e.vehicleNo || '',
                    reason: 'Material replaced on SO ' + (e.salesOrder || ''),
                    type: 'REOBD_ACTIVE',
                    ts: nowTs,
                  };
                  reObdChanged = true;
                }
                delete curLedger[k];
                ledgerChanged = true;
              }
            }
          }
        }
      }

      const focusDid = mergedPayload && mergedPayload.focusDemandId ? String(mergedPayload.focusDemandId).trim().toUpperCase() : '';
      let nextCursor = { truckIdx: 0, orderIdx: 0 };
      if (keepLive && mergedPayload && Array.isArray(mergedPayload.trucks) && mergedPayload.trucks.length > 0) {
        const pt = existingQueue.trucks[prevCursor.truckIdx] || null;
        const po = pt && Array.isArray(pt.orders) ? pt.orders[prevCursor.orderIdx] : null;
        let matched = false;
        if (pt && po) {
          const wantDid = String(pt.demandId || '');
          const wantSo = String(po.salesOrder || '');
          const wantJobId = String(po.jobId || '');
          const wantSplitTotal = Number(po.splitTotal || 1);
          const wantSplitIdx = Number(po.splitIndex || 1);
          for (let ti = 0; ti < mergedPayload.trucks.length && !matched; ti++) {
            const nt = mergedPayload.trucks[ti];
            if (!nt || String(nt.demandId || '') !== wantDid) continue;
            const nOrders = Array.isArray(nt.orders) ? nt.orders : [];
            if (wantJobId) {
              for (let oi = 0; oi < nOrders.length; oi++) {
                if (String(nOrders[oi].jobId || '') === wantJobId) {
                  nextCursor = { truckIdx: ti, orderIdx: oi };
                  matched = true;
                  break;
                }
              }
            }
            if (!matched && wantSo) {
              for (let oi = 0; oi < nOrders.length; oi++) {
                const no = nOrders[oi];
                if (String(no.salesOrder || '') !== wantSo) continue;
                if (wantSplitTotal > 1 && Number(no.splitIndex || 1) !== wantSplitIdx) continue;
                nextCursor = { truckIdx: ti, orderIdx: oi };
                matched = true;
                break;
              }
            }
          }
        }
        if (!matched && focusDid) {
          for (let ti = 0; ti < mergedPayload.trucks.length; ti++) {
            if (String((mergedPayload.trucks[ti] && mergedPayload.trucks[ti].demandId) || '').trim().toUpperCase() === focusDid) {
              nextCursor = { truckIdx: ti, orderIdx: 0 };
              matched = true;
              break;
            }
          }
        }
        if (!matched) {
          const maxTi = mergedPayload.trucks.length - 1;
          const ti = Math.max(0, Math.min(maxTi, Number(prevCursor.truckIdx) || 0));
          const maxOi = Math.max(0, ((mergedPayload.trucks[ti] && Array.isArray(mergedPayload.trucks[ti].orders)) ? mergedPayload.trucks[ti].orders.length : 1) - 1);
          const oi = Math.max(0, Math.min(maxOi, Number(prevCursor.orderIdx) || 0));
          nextCursor = { truckIdx: ti, orderIdx: oi };
        }
      } else if (focusDid && mergedPayload && Array.isArray(mergedPayload.trucks)) {
        for (let ti = 0; ti < mergedPayload.trucks.length; ti++) {
          if (String((mergedPayload.trucks[ti] && mergedPayload.trucks[ti].demandId) || '').trim().toUpperCase() === focusDid) {
            nextCursor = { truckIdx: ti, orderIdx: 0 };
            break;
          }
        }
      }

      const saveWithTabs = (nextHudTabs) => {
        const updates = {
          [KEY_QUEUE]: mergedPayload,
          [KEY_CURSOR]: nextCursor,
          [KEY_HUD_TABS]: nextHudTabs,
          [KEY_CLEARED_TS]: 0,
        };
        if (mergedPayload && Array.isArray(mergedPayload.dc10SeparateSkus) && mergedPayload.dc10SeparateSkus.length > 0) {
          updates[KEY_DC10_SEPS] = normDc10SepsBg(mergedPayload.dc10SeparateSkus);
        }
        const incomingAutoNext = typeof msg.autoContinueTruck === 'boolean'
          ? msg.autoContinueTruck
          : (mergedPayload && typeof mergedPayload.autoContinueTruck === 'boolean' ? mergedPayload.autoContinueTruck : undefined);
        if (typeof incomingAutoNext === 'boolean') {
          updates[KEY_AUTO_NEXT_TRUCK] = incomingAutoNext;
        }
        if (ledgerChanged) {
          updates[KEY_SKU_LEDGER] = curLedger;
        }
        if (reObdChanged) {
          updates[KEY_REOBD_DEMANDS] = reObdMap;
        }
        if (newOrdChanged) {
          updates[KEY_NEW_ORDER_ALERTS] = newOrdMap;
        }
        if (!keepLive) {
          updates[KEY_HUD_FORCE] = isAutoFromApp ? false : true;
          updates[KEY_AUTORUN] = { running: false, phase: 'IDLE', ts: Date.now() };
        }
        chrome.storage.local.set(updates, () => {
          broadcastToAllTabs({ type: 'STATE_UPDATED', reason: keepLive ? 'queue_live' : 'queue' });
          if (ledgerChanged) {
            broadcastToAllTabs({ type: 'PUSH_SKU_LEDGER_TO_APP', ledger: curLedger });
          }
          if (reObdChanged) {
            broadcastToAllTabs({ type: 'PUSH_REOBD_DEMANDS_TO_APP', map: reObdMap });
          }
          if (newOrdChanged) {
            broadcastToAllTabs({ type: 'PUSH_NEW_ORDER_ALERTS_TO_APP', map: newOrdMap });
          }
          broadcastLiveStatusBg();
          sendResponse({ ok: true, preserved: keepLive, cursor: nextCursor, ledgerPruned: ledgerChanged });
        });
      };

      if (keepLive) {
        saveWithTabs(existingHudTabs);
        return;
      }

      chrome.tabs.query({}, (tabs) => {
        const nextHudTabs = {};
        if (isAutoFromApp && Array.isArray(tabs)) {
          // Open HUD ONLY on non-billing SAP tabs (never spam unrelated or BillingDocument tabs!)
          for (let i = 0; i < tabs.length; i++) {
            const t = tabs[i];
            const u = String((t && t.url) || '');
            if (t && t.id && /s4hana|sap\\.com|sap\\.corp|fiori|webgui|vl01n|outbounddelivery/i.test(u) && !/BillingDocument-manage|CA_OC_OUTPUT_REQUEST_SRV|SalesOrder[-_]?(?:change|manage|display)|\\bVA0[23]\\b|ChangeSalesOrder/i.test(u)) {
              nextHudTabs[t.id] = true;
            }
          }
        } else if (sender && sender.tab && sender.tab.id) {
          nextHudTabs[sender.tab.id] = true;
        }
        saveWithTabs(nextHudTabs);
      });
    });
    return true;
  }

  if (msg.type === 'UPDATE_QUEUE_KEEP_CURSOR') {
    const payload = msg.payload;
    const nextCursor = msg.cursor || { truckIdx: 0, orderIdx: 0 };
    const updates = {
      [KEY_QUEUE]: payload,
      [KEY_CURSOR]: nextCursor,
    };
    if (!msg.keepAutoRun) {
      updates[KEY_AUTORUN] = { running: false, phase: 'IDLE', ts: Date.now() };
    }
    chrome.storage.local.set(updates, () => {
      broadcastToAllTabs({ type: 'STATE_UPDATED', reason: 'split' });
      broadcastLiveStatusBg();
      sendResponse({ ok: true });
    });
    return true;
  }

  if (msg.type === 'PULL_QUEUE_FROM_APP') {
    const force = Boolean(msg.force);
    chrome.storage.local.get([KEY_CLEARED_TS, KEY_QUEUE, KEY_CURSOR, KEY_AUTORUN], (st) => {
      const clearedTs = Number(st[KEY_CLEARED_TS] || 0);
      const isAutoRunningNow = Boolean(st[KEY_AUTORUN] && st[KEY_AUTORUN].running);
      if (isAutoRunningNow && !force) {
        sendResponse({ ok: false, busy: true });
        return;
      }
      const existingQueue = st[KEY_QUEUE] && Array.isArray(st[KEY_QUEUE].trucks) && st[KEY_QUEUE].trucks.length > 0 ? st[KEY_QUEUE] : null;
      const makeQueueSigBg = (q) => {
        if (!q || !Array.isArray(q.trucks)) return '';
        return q.trucks.map((t) =>
          (t.demandId || '') + '@' + (t.vehicleNo || '') + ':' + (t.reObdActive ? 'R' : '') + (t.hasNewOrders ? 'N' : '') + ':' +
          (t.orders || []).map((o) =>
            (o.jobId || o.salesOrder || '') + '=' + (o.lines || []).map((l) => (l.materialNorm || l.materialCode || '') + ':' + Number(l.origDemandQty ?? l.qty ?? 0)).join(',')
          ).join(';')
        ).join('|');
      };
      chrome.tabs.query({}, (tabs) => {
        if (!Array.isArray(tabs) || tabs.length === 0) {
          sendResponse({ ok: false });
          return;
        }
        let settled = false;
        let pending = tabs.length;
        let best = null;
        const finish = () => {
          if (settled) return;
          settled = true;
          if (best && best.queue && Array.isArray(best.queue.trucks) && best.queue.trucks.length > 0 && (force || Number(best.ts || 0) > clearedTs)) {
            const mergedQueue = mergeQueueTrucksBg(existingQueue, best.queue, true);
            const oldSig = makeQueueSigBg(existingQueue);
            const newSig = makeQueueSigBg(mergedQueue);
            const changed = force || oldSig !== newSig;
            if (!changed) {
              sendResponse({ ok: true, changed: false, queue: existingQueue, ts: best.ts });
              return;
            }
            const focusDid = mergedQueue && mergedQueue.focusDemandId ? String(mergedQueue.focusDemandId).trim().toUpperCase() : '';
            let nextCursor = { truckIdx: 0, orderIdx: 0 };
            if (!force && existingQueue && st[KEY_CURSOR]) {
              const prevCursor = st[KEY_CURSOR];
              const pt = existingQueue.trucks[prevCursor.truckIdx] || null;
              const po = pt && Array.isArray(pt.orders) ? pt.orders[prevCursor.orderIdx] : null;
              if (pt && po) {
                const wantDid = String(pt.demandId || '');
                const wantJobId = String(po.jobId || '');
                for (let ti = 0; ti < mergedQueue.trucks.length; ti++) {
                  const nt = mergedQueue.trucks[ti];
                  if (!nt || String(nt.demandId || '') !== wantDid) continue;
                  const oi = (nt.orders || []).findIndex((o) => String((o && o.jobId) || '') === wantJobId);
                  if (oi >= 0) {
                    nextCursor = { truckIdx: ti, orderIdx: oi };
                    break;
                  }
                }
              }
            } else if (focusDid && mergedQueue && Array.isArray(mergedQueue.trucks)) {
              for (let ti = 0; ti < mergedQueue.trucks.length; ti++) {
                if (String((mergedQueue.trucks[ti] && mergedQueue.trucks[ti].demandId) || '').trim().toUpperCase() === focusDid) {
                  nextCursor = { truckIdx: ti, orderIdx: 0 };
                  break;
                }
              }
            }
            const updates = {
              [KEY_QUEUE]: mergedQueue,
              [KEY_CURSOR]: nextCursor,
              [KEY_HUD_FORCE]: false,
              [KEY_CLEARED_TS]: 0,
            };
            if (force) {
              updates[KEY_AUTORUN] = { running: false, phase: 'IDLE', ts: Date.now() };
            }
            chrome.storage.local.set(
              updates,
              () => {
                broadcastToAllTabs({ type: 'STATE_UPDATED', reason: force ? 'queue' : 'queue_live' });
                broadcastLiveStatusBg();
                sendResponse({ ok: true, changed: true, queue: mergedQueue, ts: best.ts });
              }
            );
          } else {
            sendResponse({ ok: false });
          }
        };
        const timer = setTimeout(finish, 950);
        for (let i = 0; i < tabs.length; i++) {
          const t = tabs[i];
          if (!t || !t.id) {
            pending -= 1;
            if (pending <= 0) { clearTimeout(timer); finish(); }
            continue;
          }
          chrome.tabs.sendMessage(t.id, { type: 'READ_APP_LOCAL_QUEUE', force }, (resp) => {
            void chrome.runtime.lastError;
            if (resp && resp.ok && resp.queue && Array.isArray(resp.queue.trucks) && resp.queue.trucks.length > 0) {
              if (!best || Number(resp.ts || 0) >= Number(best.ts || 0)) {
                best = { ts: Number(resp.ts || 0), queue: resp.queue };
              }
            }
            pending -= 1;
            if (pending <= 0) { clearTimeout(timer); finish(); }
          });
        }
      });
    });
    return true;
  }

  if (msg.type === 'SET_CURSOR') {
    chrome.storage.local.set({ [KEY_CURSOR]: msg.cursor }, () => {
      broadcastToAllTabs({ type: 'STATE_UPDATED', reason: 'cursor' });
      broadcastLiveStatusBg();
      sendResponse({ ok: true });
    });
    return true;
  }

  if (msg.type === 'SET_AUTORUN') {
    chrome.storage.local.set({ [KEY_AUTORUN]: msg.autoRun || { running: false, phase: 'IDLE', ts: Date.now() } }, () => {
      broadcastLiveStatusBg();
      sendResponse({ ok: true });
    });
    return true;
  }

  if (msg.type === 'SET_HUD_SIZE') {
    const norm = normalizeHudSizeBg(msg.size);
    chrome.storage.local.set({ [KEY_HUD_SIZE]: norm }, () => {
      broadcastToAllTabs({ type: 'HUD_SIZE_UPDATED', hudSize: norm });
      sendResponse({ ok: true, hudSize: norm });
    });
    return true;
  }

  if (msg.type === 'SET_STOCK_POLICY') {
    const policy = (msg.stockPolicy === 'strict' || msg.stockPolicy === 'skip_short' || msg.stockPolicy === 'take_atp')
      ? msg.stockPolicy
      : 'take_atp';
    chrome.storage.local.set({ [KEY_POLICY]: policy }, () => {
      broadcastToAllTabs({ type: 'STATE_UPDATED', reason: 'policy' });
      sendResponse({ ok: true, stockPolicy: policy });
    });
    return true;
  }

  if (msg.type === 'SET_SKIP_ON_ERROR') {
    const enabled = msg.enabled !== false;
    chrome.storage.local.set({ [KEY_SKIP_ERR]: enabled }, () => {
      broadcastToAllTabs({ type: 'STATE_UPDATED', reason: 'skip_cfg' });
      broadcastLiveStatusBg();
      sendResponse({ ok: true, skipOnError: enabled });
    });
    return true;
  }

  if (msg.type === 'ADD_SKIPPED_ORDER') {
    chrome.storage.local.get([KEY_SKIPPED_LOG], (res) => {
      const list = Array.isArray(res[KEY_SKIPPED_LOG]) ? res[KEY_SKIPPED_LOG].slice() : [];
      const entry = msg.entry || {};
      const keyD = String(entry.demandId || '').trim().toUpperCase();
      const keyS = normSoBg(entry.salesOrder);
      const keyDr = String(entry.drCode || '').trim().toUpperCase();
      const keyJobId = String(entry.jobId || '').trim().toUpperCase();
      const idx = list.findIndex((x) => {
        if (!x) return false;
        const xD = String(x.demandId || '').trim().toUpperCase();
        const xS = normSoBg(x.salesOrder);
        if (xD !== keyD || xS !== keyS) return false;
        const xJobId = String(x.jobId || '').trim().toUpperCase();
        const xDr = String(x.drCode || '').trim().toUpperCase();
        if (keyJobId && xJobId) return keyJobId === xJobId;
        if (keyDr || xDr) return keyDr === xDr;
        return true;
      });
      if (idx >= 0) list[idx] = entry;
      else list.push(entry);
      const trimmed = list.length > 60 ? list.slice(list.length - 60) : list;
      chrome.storage.local.set({ [KEY_SKIPPED_LOG]: trimmed }, () => {
        broadcastToAllTabs({ type: 'STATE_UPDATED', reason: 'skipped_log' });
        broadcastLiveStatusBg();
        sendResponse({ ok: true, count: trimmed.length });
      });
    });
    return true;
  }

  if (msg.type === 'REMOVE_SKIPPED_ORDER') {
    const keyD = String(msg.demandId || '').trim().toUpperCase();
    const keyS = normSoBg(msg.salesOrder);
    const keyDr = String(msg.drCode || '').trim().toUpperCase();
    const keyJobId = String(msg.jobId || '').trim().toUpperCase();
    chrome.storage.local.get([KEY_SKIPPED_LOG], (res) => {
      const list = Array.isArray(res[KEY_SKIPPED_LOG]) ? res[KEY_SKIPPED_LOG] : [];
      const next = list.filter((x) => {
        if (!x) return false;
        const matchD = !keyD || String(x.demandId || '').trim().toUpperCase() === keyD;
        const matchS = keyS && normSoBg(x.salesOrder) === keyS;
        if (!(matchD && matchS)) return true;
        const xJobId = String(x.jobId || '').trim().toUpperCase();
        const xDr = String(x.drCode || '').trim().toUpperCase();
        if (keyJobId && xJobId) return keyJobId !== xJobId;
        if (keyDr || xDr) return keyDr !== xDr;
        return false;
      });
      chrome.storage.local.set({ [KEY_SKIPPED_LOG]: next }, () => {
        broadcastToAllTabs({ type: 'STATE_UPDATED', reason: 'skipped_log' });
        broadcastLiveStatusBg();
        sendResponse({ ok: true, count: next.length });
      });
    });
    return true;
  }

  if (msg.type === 'CLEAR_SKIPPED_LOG') {
    chrome.storage.local.set({ [KEY_SKIPPED_LOG]: [] }, () => {
      broadcastToAllTabs({ type: 'STATE_UPDATED', reason: 'skipped_log' });
      broadcastLiveStatusBg();
      sendResponse({ ok: true });
    });
    return true;
  }

  if (msg.type === 'SET_IGNORE_DONE_SKU') {
    const enabled = msg.enabled !== false;
    chrome.storage.local.set({ [KEY_IGNORE_DONE]: enabled }, () => {
      broadcastToAllTabs({ type: 'STATE_UPDATED', reason: 'ignore_cfg' });
      broadcastLiveStatusBg();
      sendResponse({ ok: true, ignoreDoneSku: enabled });
    });
    return true;
  }

  if (msg.type === 'SET_PAUSE_BEFORE_PGI') {
    const enabled = Boolean(msg.enabled);
    const ts = Number(msg.ts || Date.now());
    chrome.storage.local.set({ [KEY_PAUSE_BEFORE_PGI]: enabled, [KEY_PAUSE_BEFORE_PGI_TS]: ts }, () => {
      broadcastToAllTabs({ type: 'STATE_UPDATED', reason: 'pause_pgi_cfg', pauseBeforePgi: enabled });
      broadcastToAllTabs({ type: 'PUSH_PAUSE_BEFORE_PGI_TO_APP', enabled, ts });
      broadcastLiveStatusBg();
      sendResponse({ ok: true, pauseBeforePgi: enabled, ts });
    });
    return true;
  }

  if (msg.type === 'SET_SAVE_OBD_ONLY') {
    const enabled = Boolean(msg.enabled);
    const ts = Number(msg.ts || Date.now());
    chrome.storage.local.set({ [KEY_SAVE_OBD_ONLY]: enabled, [KEY_SAVE_OBD_ONLY_TS]: ts }, () => {
      broadcastToAllTabs({ type: 'STATE_UPDATED', reason: 'save_obd_cfg', saveObdOnly: enabled });
      broadcastToAllTabs({ type: 'PUSH_SAVE_OBD_ONLY_TO_APP', enabled, ts });
      broadcastLiveStatusBg();
      sendResponse({ ok: true, saveObdOnly: enabled, ts });
    });
    return true;
  }

  if (msg.type === 'SET_BATCH_SPLIT_MODE') {
    const mode = msg.mode === 'button_only' ? 'button_only' : 'with_picking_plus';
    const ts = Number(msg.ts || Date.now());
    chrome.storage.local.set({ [KEY_BATCH_MODE]: mode, [KEY_BATCH_MODE_TS]: ts }, () => {
      broadcastToAllTabs({ type: 'STATE_UPDATED', reason: 'batch_mode_cfg', batchSplitMode: mode });
      broadcastToAllTabs({ type: 'PUSH_BATCH_MODE_TO_APP', mode, ts });
      broadcastLiveStatusBg();
      sendResponse({ ok: true, batchSplitMode: mode, ts });
    });
    return true;
  }

  if (msg.type === 'SET_SOUND_ALERTS') {
    const enabled = msg.enabled !== false;
    chrome.storage.local.set({ [KEY_SOUND_ALERTS]: enabled }, () => {
      broadcastToAllTabs({ type: 'STATE_UPDATED', reason: 'sound_alerts_cfg', soundAlerts: enabled });
      sendResponse({ ok: true, soundAlerts: enabled });
    });
    return true;
  }

  if (msg.type === 'SET_AUTO_NEXT_TRUCK') {
    const enabled = Boolean(msg.enabled);
    chrome.storage.local.set({ [KEY_AUTO_NEXT_TRUCK]: enabled }, () => {
      broadcastToAllTabs({ type: 'STATE_UPDATED', reason: 'auto_next_truck', autoContinueTruck: enabled });
      broadcastLiveStatusBg();
      sendResponse({ ok: true, autoContinueTruck: enabled });
    });
    return true;
  }

  if (msg.type === 'SET_SPEED_PROFILE') {
    const sp = (msg.profile === 'turbo' || msg.profile === 'slow') ? msg.profile : 'sync';
    chrome.storage.local.set({ [KEY_SPEED_PROFILE]: sp }, () => {
      broadcastToAllTabs({ type: 'STATE_UPDATED', reason: 'speed_profile', speedProfile: sp });
      broadcastLiveStatusBg();
      sendResponse({ ok: true, speedProfile: sp });
    });
    return true;
  }

  if (msg.type === 'SET_HUD_STYLE') {
    chrome.storage.local.get([KEY_HUD_STYLE], (res) => {
      const merged = normalizeHudStyleBg(Object.assign({}, res[KEY_HUD_STYLE] || {}, msg.style || {}));
      chrome.storage.local.set({ [KEY_HUD_STYLE]: merged }, () => {
        broadcastToAllTabs({ type: 'HUD_STYLE_UPDATED', hudStyle: merged });
        sendResponse({ ok: true, hudStyle: merged });
      });
    });
    return true;
  }

  if (msg.type === 'SET_DC10_SEPARATE_SKUS') {
    const pats = normDc10SepsBg(msg.patterns);
    chrome.storage.local.get([KEY_QUEUE], (res) => {
      const updates = { [KEY_DC10_SEPS]: pats };
      if (res[KEY_QUEUE] && typeof res[KEY_QUEUE] === 'object') {
        updates[KEY_QUEUE] = Object.assign({}, res[KEY_QUEUE], { dc10SeparateSkus: pats });
      }
      chrome.storage.local.set(updates, () => {
        broadcastToAllTabs({ type: 'STATE_UPDATED', reason: 'dc10_rules', dc10SeparateSkus: pats });
        sendResponse({ ok: true, dc10SeparateSkus: pats });
      });
    });
    return true;
  }

  if (msg.type === 'NOTIFY_ALERT') {
    chrome.storage.local.get([KEY_SOUND_ALERTS], (res) => {
      if (res[KEY_SOUND_ALERTS] === false) {
        sendResponse({ ok: true, skipped: true });
        return;
      }
      try {
        if (chrome.notifications && chrome.notifications.create) {
          chrome.notifications.create('gd_vl01n_' + Date.now(), {
            type: 'basic',
            iconUrl: chrome.runtime.getURL('icon.png'),
            title: String(msg.title || 'GaadiDispatch VL01N Bot'),
            message: String(msg.message || '').slice(0, 220),
            priority: msg.kind === 'warn' ? 2 : 1,
          }, () => { void chrome.runtime.lastError; });
        }
      } catch (e) {}
      sendResponse({ ok: true });
    });
    return true;
  }

  if (msg.type === 'GET_SKU_LEDGER') {
    chrome.storage.local.get([KEY_SKU_LEDGER], (res) => {
      sendResponse({ skuLedger: (res[KEY_SKU_LEDGER] && typeof res[KEY_SKU_LEDGER] === 'object') ? res[KEY_SKU_LEDGER] : {} });
    });
    return true;
  }

  if (msg.type === 'RECORD_SKU_PUNCH') {
    chrome.storage.local.get([KEY_SKU_LEDGER, KEY_REOBD_DEMANDS, KEY_NEW_ORDER_ALERTS], (res) => {
      const ledger = (res[KEY_SKU_LEDGER] && typeof res[KEY_SKU_LEDGER] === 'object') ? Object.assign({}, res[KEY_SKU_LEDGER]) : {};
      const reObdMap = (res[KEY_REOBD_DEMANDS] && typeof res[KEY_REOBD_DEMANDS] === 'object') ? Object.assign({}, res[KEY_REOBD_DEMANDS]) : {};
      const newOrdMap = (res[KEY_NEW_ORDER_ALERTS] && typeof res[KEY_NEW_ORDER_ALERTS] === 'object') ? Object.assign({}, res[KEY_NEW_ORDER_ALERTS]) : {};
      const lines = Array.isArray(msg.lines) ? msg.lines : [];
      const obdNo = String(msg.obdNo || '').trim().toUpperCase();
      const nowTs = Date.now();
      let newOrdChanged = false;
      const punchedSoByDemand = {};
      for (let i = 0; i < lines.length; i++) {
        const ln = lines[i];
        if (!ln || !ln.materialCode) continue;
        const splitTag = ln.splitObdTag ? String(ln.splitObdTag).trim().toUpperCase() : '';
        const key = makeLedgerKeyBg(ln.demandId, ln.salesOrder, ln.materialCode, ln.itemNo, splitTag, ln.drCode);
        const prev = ledger[key] || {
          key,
          demandId: String(ln.demandId || '').trim(),
          vehicleNo: String(ln.vehicleNo || '').trim(),
          salesOrder: String(ln.salesOrder || '').trim(),
          drCode: String(ln.drCode || '').trim(),
          partyName: String(ln.partyName || '').trim(),
          itemNo: String(ln.itemNo || '').trim(),
          materialCode: String(ln.materialCode || '').trim().toUpperCase(),
          materialNorm: stripSuffixBg(ln.materialCode),
          splitObdTag: splitTag,
          isSplitSlice: Boolean(ln.isSplitSlice || splitTag),
          demandQty: Math.round((Number(ln.origDemandQty) || 0) * 1000) / 1000,
          punchedQty: 0,
          remainingQty: Math.round((Number(ln.origDemandQty) || 0) * 1000) / 1000,
          obds: [],
          lastStatus: 'PENDING',
          updatedAt: nowTs,
        };
        const demandQty = Math.max(Number(prev.demandQty) || 0, Math.round((Number(ln.origDemandQty) || 0) * 1000) / 1000);
        const rawPunchedNow = Math.max(0, Math.round((Number(ln.punchedNow) || 0) * 1000) / 1000);
        const obds = Array.isArray(prev.obds) ? prev.obds.slice() : [];
        if (obdNo && obds.indexOf(obdNo) === -1) obds.push(obdNo);
        const hasRealObd = Boolean(obdNo || obds.length > 0);
        // STRICT v8.4 LOCK: Never record punchedQty or flip line to DONE/PARTIAL without a real OBD number!
        const punchedNow = hasRealObd ? rawPunchedNow : 0;
        const nextPunched = hasRealObd
          ? Math.round(((Number(prev.punchedQty) || 0) + punchedNow) * 1000) / 1000
          : (Number(prev.punchedQty) || 0);
        const nextRem = Math.max(0, Math.round((demandQty - nextPunched) * 1000) / 1000);
        const nextStatus = hasRealObd
          ? (nextRem <= 0.001 && nextPunched > 0 ? 'DONE' : (nextPunched > 0 ? 'PARTIAL' : (prev.lastStatus || 'PENDING')))
          : (prev.lastStatus || 'PENDING');
        ledger[key] = Object.assign({}, prev, {
          demandQty,
          punchedQty: nextPunched,
          remainingQty: nextRem,
          obds,
          splitObdTag: splitTag,
          isSplitSlice: Boolean(ln.isSplitSlice || splitTag),
          lastStatus: nextStatus,
          updatedAt: nowTs,
        });
        if (hasRealObd && punchedNow > 0) {
          const dUp = String(ln.demandId || '').trim().toUpperCase();
          const soUp = normSoBg(ln.salesOrder);
          if (dUp && soUp) {
            if (!punchedSoByDemand[dUp]) punchedSoByDemand[dUp] = {};
            punchedSoByDemand[dUp][soUp] = true;
          }
        }
      }
      const touchedDids = Object.keys(punchedSoByDemand);
      for (let i = 0; i < touchedDids.length; i++) {
        const dUp = touchedDids[i];
        const alert = newOrdMap[dUp];
        if (alert) {
          const list = Array.isArray(alert.newSalesOrders) ? alert.newSalesOrders : [];
          const remainingNew = list.filter((s) => !punchedSoByDemand[dUp][normSoBg(s)]);
          if (remainingNew.length === 0) {
            delete newOrdMap[dUp];
          } else {
            newOrdMap[dUp] = Object.assign({}, alert, { newSalesOrders: remainingNew });
          }
          newOrdChanged = true;
        }
      }
      const updates = { [KEY_SKU_LEDGER]: ledger };
      if (newOrdChanged) updates[KEY_NEW_ORDER_ALERTS] = newOrdMap;
      chrome.storage.local.set(updates, () => {
        broadcastToAllTabs({ type: 'STATE_UPDATED', reason: 'sku_ledger' });
        broadcastToAllTabs({ type: 'PUSH_SKU_LEDGER_TO_APP', ledger });
        if (newOrdChanged) broadcastToAllTabs({ type: 'PUSH_NEW_ORDER_ALERTS_TO_APP', map: newOrdMap });
        broadcastLiveStatusBg();
        sendResponse({ ok: true, count: Object.keys(ledger).length, ledger });
      });
    });
    return true;
  }

  if (msg.type === 'CLEAR_SKU_LEDGER') {
    chrome.storage.local.set({ [KEY_SKU_LEDGER]: {} }, () => {
      broadcastToAllTabs({ type: 'STATE_UPDATED', reason: 'sku_ledger' });
      broadcastToAllTabs({ type: 'PUSH_SKU_LEDGER_TO_APP', ledger: {}, replace: true });
      broadcastLiveStatusBg();
      sendResponse({ ok: true, ledger: {} });
    });
    return true;
  }

  if (msg.type === 'SEED_SKU_LEDGER_FROM_APP') {
    chrome.storage.local.get([KEY_SKU_LEDGER, KEY_REOBD_DEMANDS], (res) => {
      const ledger = (res[KEY_SKU_LEDGER] && typeof res[KEY_SKU_LEDGER] === 'object') ? Object.assign({}, res[KEY_SKU_LEDGER]) : {};
      const reObdMap = (res[KEY_REOBD_DEMANDS] && typeof res[KEY_REOBD_DEMANDS] === 'object') ? res[KEY_REOBD_DEMANDS] : {};
      const incoming = (msg.entries && typeof msg.entries === 'object') ? msg.entries : {};
      const skipList = Array.isArray(msg.skipDemandIds) ? msg.skipDemandIds : [];
      const skipSet = {};
      skipList.forEach((d) => { skipSet[String(d || '').trim().toUpperCase()] = true; });
      const keys = Object.keys(incoming);
      let mergedCount = 0;
      for (let i = 0; i < keys.length; i++) {
        const k = keys[i];
        const ent = incoming[k];
        if (!ent || !ent.demandId || !ent.materialCode) continue;
        const dUp = String(ent.demandId || '').trim().toUpperCase();
        if (skipSet[dUp] || reObdMap[dUp]) continue;
        const prev = ledger[k];
        if (prev && prev.lastStatus === 'PARTIAL' && Number(prev.remainingQty) > 0.001 && (!Array.isArray(ent.obds) || ent.obds.length === 0)) {
          continue;
        }
        const prevObds = (prev && Array.isArray(prev.obds)) ? prev.obds : [];
        const newObds = Array.isArray(ent.obds) ? ent.obds : [];
        const mergedObds = Array.from(new Set(prevObds.concat(newObds).filter(Boolean)));
        ledger[k] = Object.assign({}, prev || {}, ent, {
          obds: mergedObds,
          lastStatus: 'DONE',
          remainingQty: 0,
        });
        mergedCount += 1;
      }
      chrome.storage.local.set({ [KEY_SKU_LEDGER]: ledger }, () => {
        broadcastToAllTabs({ type: 'STATE_UPDATED', reason: 'sku_ledger' });
        broadcastToAllTabs({ type: 'PUSH_SKU_LEDGER_TO_APP', ledger });
        broadcastLiveStatusBg();
        sendResponse({ ok: true, mergedCount, totalCount: Object.keys(ledger).length, ledger });
      });
    });
    return true;
  }

  if (msg.type === 'CLEAR_SKU_LEDGER_FOR_DEMAND') {
    const wantD = String(msg.demandId || '').trim().toUpperCase();
    const wantS = msg.salesOrder ? normSoBg(msg.salesOrder) : '';
    const wantM = msg.materialCode ? stripSuffixBg(msg.materialCode) : '';
    const activateReObd = msg.activateReObd !== false;
    chrome.storage.local.get([KEY_SKU_LEDGER, KEY_REOBD_DEMANDS], (res) => {
      const ledger = (res[KEY_SKU_LEDGER] && typeof res[KEY_SKU_LEDGER] === 'object') ? Object.assign({}, res[KEY_SKU_LEDGER]) : {};
      const reObdMap = (res[KEY_REOBD_DEMANDS] && typeof res[KEY_REOBD_DEMANDS] === 'object') ? Object.assign({}, res[KEY_REOBD_DEMANDS]) : {};
      let removed = 0;
      if (wantD) {
        const keys = Object.keys(ledger);
        for (let i = 0; i < keys.length; i++) {
          const k = keys[i];
          const e = ledger[k];
          if (!e) continue;
          if (String(e.demandId || '').trim().toUpperCase() !== wantD) continue;
          if (wantS && normSoBg(e.salesOrder) !== wantS) continue;
          if (wantM && stripSuffixBg(e.materialNorm || e.materialCode) !== wantM) continue;
          delete ledger[k];
          removed += 1;
        }
        if (activateReObd) {
          reObdMap[wantD] = {
            demandId: wantD,
            vehicleNo: String(msg.vehicleNo || '').trim().toUpperCase(),
            reason: String(msg.reason || (wantS ? 'OBD Cancelled / Re-OBD (' + wantS + ')' : 'Re-OBD Activated')),
            type: 'REOBD_ACTIVE',
            forceOverrideArchive: Boolean(msg.forceOverrideArchive),
            ts: Date.now(),
          };
        }
      }
      const updates = { [KEY_SKU_LEDGER]: ledger };
      if (wantD && activateReObd) updates[KEY_REOBD_DEMANDS] = reObdMap;
      chrome.storage.local.set(updates, () => {
        broadcastToAllTabs({ type: 'STATE_UPDATED', reason: 'sku_ledger' });
        broadcastToAllTabs({ type: 'PUSH_SKU_LEDGER_TO_APP', ledger, replace: true });
        if (wantD && activateReObd) broadcastToAllTabs({ type: 'PUSH_REOBD_DEMANDS_TO_APP', map: reObdMap });
        broadcastLiveStatusBg();
        sendResponse({ ok: true, removed, ledger, reObdDemands: reObdMap });
      });
    });
    return true;
  }

  // Merge newer SKU ledger entries pushed from GaadiDispatch App / Cloud (2-way Mobile <-> Desktop <-> Bot sync)
  if (msg.type === 'MERGE_SKU_LEDGER_FROM_APP') {
    const incoming = (msg.ledger && typeof msg.ledger === 'object') ? msg.ledger : {};
    chrome.storage.local.get([KEY_SKU_LEDGER], (res) => {
      const ledger = (res[KEY_SKU_LEDGER] && typeof res[KEY_SKU_LEDGER] === 'object') ? Object.assign({}, res[KEY_SKU_LEDGER]) : {};
      let changed = false;
      const keys = Object.keys(incoming);
      for (let i = 0; i < keys.length; i++) {
        const k = keys[i];
        const inc = incoming[k];
        if (!inc || typeof inc !== 'object') continue;
        const prev = ledger[k];
        if (!prev) {
          ledger[k] = inc;
          changed = true;
          continue;
        }
        const prevTs = Number(prev.updatedAt || 0);
        const incTs = Number(inc.updatedAt || 0);
        const prevDone = prev.lastStatus === 'DONE' || Boolean(prev.manualBotDone);
        const incDone = inc.lastStatus === 'DONE' || Boolean(inc.manualBotDone);
        if (incTs > prevTs || (incTs === prevTs && incDone && !prevDone)) {
          const prevObds = Array.isArray(prev.obds) ? prev.obds : [];
          const incObds = Array.isArray(inc.obds) ? inc.obds : [];
          ledger[k] = Object.assign({}, prev, inc, {
            obds: Array.from(new Set(prevObds.concat(incObds).filter(Boolean))),
          });
          changed = true;
        }
      }
      if (!changed) {
        sendResponse({ ok: true, changed: false });
        return;
      }
      chrome.storage.local.set({ [KEY_SKU_LEDGER]: ledger }, () => {
        broadcastToAllTabs({ type: 'STATE_UPDATED', reason: 'sku_ledger' });
        broadcastLiveStatusBg();
        sendResponse({ ok: true, changed: true });
      });
    });
    return true;
  }

  // Mark all orders/lines (and existing ledger entries) of a demand complete AND sync 2-way to App / Cloud / Mobile!
  if (msg.type === 'MARK_DEMAND_DONE_BOT_ONLY') {
    const wantD = String(msg.demandId || '').trim().toUpperCase();
    if (!wantD) { sendResponse({ ok: false, error: 'Missing demandId' }); return false; }
    chrome.storage.local.get([KEY_SKU_LEDGER, KEY_QUEUE, KEY_REOBD_DEMANDS, KEY_NEW_ORDER_ALERTS], (res) => {
      const ledger = (res[KEY_SKU_LEDGER] && typeof res[KEY_SKU_LEDGER] === 'object') ? Object.assign({}, res[KEY_SKU_LEDGER]) : {};
      const reObdMap = (res[KEY_REOBD_DEMANDS] && typeof res[KEY_REOBD_DEMANDS] === 'object') ? Object.assign({}, res[KEY_REOBD_DEMANDS]) : {};
      const newOrdMap = (res[KEY_NEW_ORDER_ALERTS] && typeof res[KEY_NEW_ORDER_ALERTS] === 'object') ? Object.assign({}, res[KEY_NEW_ORDER_ALERTS]) : {};
      const nowTs = Date.now();
      let markedCount = 0;

      // 1) Close every existing ledger entry for this demand (including any balance/partial entries)
      const existingKeys = Object.keys(ledger);
      for (let i = 0; i < existingKeys.length; i++) {
        const k = existingKeys[i];
        const e = ledger[k];
        if (!e) continue;
        if (String(e.demandId || '').trim().toUpperCase() !== wantD) continue;
        const dQty = Math.max(Number(e.demandQty) || 0, Number(e.punchedQty) || 0, Number(e.remainingQty) || 0);
        const obds = Array.isArray(e.obds) && e.obds.length > 0 ? e.obds.slice() : ['MANUAL'];
        ledger[k] = Object.assign({}, e, {
          demandQty: Math.round(dQty * 1000) / 1000,
          punchedQty: Math.round(dQty * 1000) / 1000,
          remainingQty: 0,
          obds,
          lastStatus: 'DONE',
          manualBotDone: true,
          updatedAt: nowTs,
        });
        markedCount += 1;
      }

      // 2) Also ensure every order/line of the truck in queue has a DONE entry in bot ledger
      const q = res[KEY_QUEUE];
      const qTruck = (q && Array.isArray(q.trucks))
        ? q.trucks.find((t) => t && String(t.demandId || '').trim().toUpperCase() === wantD)
        : null;
      const truckObj = (msg.truck && typeof msg.truck === 'object') ? msg.truck : qTruck;
      if (truckObj && Array.isArray(truckObj.orders)) {
        for (let oi = 0; oi < truckObj.orders.length; oi++) {
          const ord = truckObj.orders[oi];
          if (!ord || !Array.isArray(ord.lines)) continue;
          const splitTag = makeSplitObdTagBg(ord);
          for (let li = 0; li < ord.lines.length; li++) {
            const ln = ord.lines[li];
            if (!ln) continue;
            const mat = String(ln.materialCode || ln.materialNorm || '').trim().toUpperCase();
            if (!mat) continue;
            const key = makeLedgerKeyBg(truckObj.demandId || wantD, ord.salesOrder, mat, ln.itemNo, splitTag, ord.drCode);
            const prev = ledger[key];
            const dQty = Math.max(
              prev ? (Number(prev.demandQty) || 0) : 0,
              Math.round((Number(ln.qty || ln.origDemandQty || 0)) * 1000) / 1000
            );
            const obds = prev && Array.isArray(prev.obds) && prev.obds.length > 0 ? prev.obds.slice() : ['MANUAL'];
            ledger[key] = Object.assign({}, prev || {}, {
              key,
              demandId: String(truckObj.demandId || wantD).trim(),
              vehicleNo: String(truckObj.vehicleNo || (prev && prev.vehicleNo) || '').trim(),
              salesOrder: String(ord.salesOrder || (prev && prev.salesOrder) || '').trim(),
              drCode: String(ord.drCode || (prev && prev.drCode) || '').trim(),
              partyName: String(ord.partyName || (prev && prev.partyName) || '').trim(),
              itemNo: String(ln.itemNo || (prev && prev.itemNo) || '').trim(),
              materialCode: mat,
              materialNorm: stripSuffixBg(mat),
              splitObdTag: splitTag,
              isSplitSlice: Boolean(splitTag),
              demandQty: dQty,
              punchedQty: dQty,
              remainingQty: 0,
              obds,
              lastStatus: 'DONE',
              manualBotDone: true,
              updatedAt: nowTs,
            });
            markedCount += 1;
          }
        }
      }

      const updates = { [KEY_SKU_LEDGER]: ledger };
      if (reObdMap[wantD]) {
        delete reObdMap[wantD];
        updates[KEY_REOBD_DEMANDS] = reObdMap;
      }
      if (newOrdMap[wantD]) {
        delete newOrdMap[wantD];
        updates[KEY_NEW_ORDER_ALERTS] = newOrdMap;
      }
      const hadReObd = Boolean(updates[KEY_REOBD_DEMANDS]);
      const hadNewOrd = Boolean(updates[KEY_NEW_ORDER_ALERTS]);
      chrome.storage.local.set(updates, () => {
        broadcastToAllTabs({ type: 'STATE_UPDATED', reason: 'sku_ledger' });
        broadcastToAllTabs({ type: 'PUSH_SKU_LEDGER_TO_APP', ledger });
        if (hadReObd) broadcastToAllTabs({ type: 'PUSH_REOBD_DEMANDS_TO_APP', map: reObdMap });
        if (hadNewOrd) broadcastToAllTabs({ type: 'PUSH_NEW_ORDER_ALERTS_TO_APP', map: newOrdMap });
        broadcastLiveStatusBg();
        sendResponse({ ok: true, markedCount, ledger, reObdDemands: reObdMap, newOrderAlerts: newOrdMap });
      });
    });
    return true;
  }

  // Mark selected pending SO(s) / slice(s) complete AND sync 2-way to App / Cloud / Mobile!
  if (msg.type === 'MARK_ORDERS_DONE_BOT_ONLY') {
    const items = Array.isArray(msg.items) ? msg.items : [];
    if (items.length === 0) { sendResponse({ ok: false, error: 'No items' }); return false; }
    chrome.storage.local.get([KEY_SKU_LEDGER, KEY_QUEUE, KEY_SKIPPED_LOG], (res) => {
      const ledger = (res[KEY_SKU_LEDGER] && typeof res[KEY_SKU_LEDGER] === 'object') ? Object.assign({}, res[KEY_SKU_LEDGER]) : {};
      const q = res[KEY_QUEUE];
      const trucks = (q && Array.isArray(q.trucks)) ? q.trucks : [];
      let skippedList = Array.isArray(res[KEY_SKIPPED_LOG]) ? res[KEY_SKIPPED_LOG].slice() : [];
      const nowTs = Date.now();
      let markedCount = 0;

      for (let ii = 0; ii < items.length; ii++) {
        const it = items[ii] || {};
        const wantD = String(it.demandId || '').trim().toUpperCase();
        const wantSo = normSoBg(it.salesOrder || '');
        const wantJobId = String(it.jobId || '').trim();
        for (let ti = 0; ti < trucks.length; ti++) {
          const tr = trucks[ti];
          if (!tr || !Array.isArray(tr.orders)) continue;
          const trDid = String(tr.demandId || '').trim().toUpperCase();
          if (wantD && trDid !== wantD) continue;
          for (let oi = 0; oi < tr.orders.length; oi++) {
            const ord = tr.orders[oi];
            if (!ord || !Array.isArray(ord.lines)) continue;
            if (wantSo && normSoBg(ord.salesOrder) !== wantSo) continue;
            if (wantJobId && String(ord.jobId || '').trim() !== wantJobId) continue;
            const splitTag = makeSplitObdTagBg(ord);
            for (let li = 0; li < ord.lines.length; li++) {
              const ln = ord.lines[li];
              if (!ln) continue;
              const mat = String(ln.materialCode || ln.materialNorm || '').trim().toUpperCase();
              if (!mat) continue;
              const key = makeLedgerKeyBg(tr.demandId || wantD, ord.salesOrder, mat, ln.itemNo, splitTag, ord.drCode);
              const prev = ledger[key];
              const dQty = Math.max(
                prev ? (Number(prev.demandQty) || 0) : 0,
                Math.round((Number(ln.qty || ln.origDemandQty || 0)) * 1000) / 1000
              );
              const obds = prev && Array.isArray(prev.obds) && prev.obds.length > 0 ? prev.obds.slice() : ['MANUAL'];
              ledger[key] = Object.assign({}, prev || {}, {
                key,
                demandId: String(tr.demandId || wantD).trim(),
                vehicleNo: String(tr.vehicleNo || (prev && prev.vehicleNo) || '').trim(),
                salesOrder: String(ord.salesOrder || (prev && prev.salesOrder) || '').trim(),
                drCode: String(ord.drCode || (prev && prev.drCode) || '').trim(),
                partyName: String(ord.partyName || (prev && prev.partyName) || '').trim(),
                itemNo: String(ln.itemNo || (prev && prev.itemNo) || '').trim(),
                materialCode: mat,
                materialNorm: stripSuffixBg(mat),
                splitObdTag: splitTag,
                isSplitSlice: Boolean(splitTag),
                demandQty: dQty,
                punchedQty: dQty,
                remainingQty: 0,
                obds,
                lastStatus: 'DONE',
                manualBotDone: true,
                updatedAt: nowTs,
              });
              markedCount += 1;
            }
            if (wantSo) {
              const ordDr = String(ord.drCode || '').trim().toUpperCase();
              const ordJobId = String(ord.jobId || '').trim().toUpperCase();
              skippedList = skippedList.filter((sk) => {
                if (!sk) return false;
                const sSo = normSoBg(sk.salesOrder);
                const sDid = String(sk.demandId || '').trim().toUpperCase();
                if (!(sSo === wantSo && (!wantD || !sDid || sDid === wantD))) return true;
                const sJobId = String(sk.jobId || '').trim().toUpperCase();
                const sDr = String(sk.drCode || '').trim().toUpperCase();
                if (ordJobId && sJobId) return ordJobId !== sJobId;
                if (ordDr || sDr) return ordDr !== sDr;
                return false;
              });
            }
          }
        }
      }

      chrome.storage.local.set({ [KEY_SKU_LEDGER]: ledger, [KEY_SKIPPED_LOG]: skippedList }, () => {
        broadcastToAllTabs({ type: 'STATE_UPDATED', reason: 'sku_ledger' });
        broadcastToAllTabs({ type: 'PUSH_SKU_LEDGER_TO_APP', ledger });
        broadcastLiveStatusBg();
        sendResponse({ ok: true, markedCount, ledger, skippedLog: skippedList });
      });
    });
    return true;
  }

  if (msg.type === 'SET_PAUSE_ON_SHORT') {
    const enabled = Boolean(msg.enabled);
    chrome.storage.local.set({ [KEY_PAUSE_ON_SHORT]: enabled }, () => {
      broadcastToAllTabs({ type: 'STATE_UPDATED', reason: 'pause_short_cfg', pauseOnShort: enabled });
      broadcastLiveStatusBg();
      sendResponse({ ok: true, pauseOnShort: enabled });
    });
    return true;
  }

  if (msg.type === 'RECORD_VARIANCE_ENTRIES') {
    const incoming = Array.isArray(msg.entries) ? msg.entries : [];
    if (incoming.length === 0) { sendResponse({ ok: true, count: 0 }); return false; }
    chrome.storage.local.get([KEY_VARIANCE_LOG], (res) => {
      const list = Array.isArray(res[KEY_VARIANCE_LOG]) ? res[KEY_VARIANCE_LOG].slice() : [];
      for (let i = 0; i < incoming.length; i++) {
        const item = incoming[i];
        if (!item || !item.key) continue;
        const idx = list.findIndex((x) => x && x.key === item.key);
        if (idx >= 0) list[idx] = Object.assign({}, list[idx], item);
        else list.unshift(item);
      }
      const trimmed = list.length > 250 ? list.slice(0, 250) : list;
      chrome.storage.local.set({ [KEY_VARIANCE_LOG]: trimmed }, () => {
        broadcastToAllTabs({ type: 'STATE_UPDATED', reason: 'variance_log' });
        broadcastLiveStatusBg();
        sendResponse({ ok: true, varianceLog: trimmed });
      });
    });
    return true;
  }

  if (msg.type === 'ACK_VARIANCE_ENTRY') {
    const key = String(msg.key || '');
    chrome.storage.local.get([KEY_VARIANCE_LOG], (res) => {
      const list = Array.isArray(res[KEY_VARIANCE_LOG]) ? res[KEY_VARIANCE_LOG] : [];
      const next = list.map((x) => (x && (!key || x.key === key)) ? Object.assign({}, x, { ack: true }) : x);
      chrome.storage.local.set({ [KEY_VARIANCE_LOG]: next }, () => {
        broadcastToAllTabs({ type: 'STATE_UPDATED', reason: 'variance_log' });
        broadcastLiveStatusBg();
        sendResponse({ ok: true, varianceLog: next });
      });
    });
    return true;
  }

  if (msg.type === 'CLEAR_VARIANCE_LOG') {
    chrome.storage.local.set({ [KEY_VARIANCE_LOG]: [] }, () => {
      broadcastToAllTabs({ type: 'STATE_UPDATED', reason: 'variance_log' });
      broadcastLiveStatusBg();
      sendResponse({ ok: true });
    });
    return true;
  }

  if (msg.type === 'SET_DEMAND_SIGNAL') {
    const sig = msg.signal || {};
    const dUp = String(sig.demandId || '').trim().toUpperCase();
    if (!dUp) { sendResponse({ ok: false }); return false; }
    const isReObd = sig.type === 'REOBD_ACTIVE';
    const targetKey = isReObd ? KEY_REOBD_DEMANDS : KEY_NEW_ORDER_ALERTS;
    const pushType = isReObd ? 'PUSH_REOBD_DEMANDS_TO_APP' : 'PUSH_NEW_ORDER_ALERTS_TO_APP';
    chrome.storage.local.get([targetKey], (res) => {
      const map = (res[targetKey] && typeof res[targetKey] === 'object') ? Object.assign({}, res[targetKey]) : {};
      if (sig.active === false) {
        delete map[dUp];
      } else {
        map[dUp] = {
          demandId: String(sig.demandId || dUp).trim(),
          vehicleNo: String(sig.vehicleNo || '').trim().toUpperCase(),
          reason: String(sig.reason || ''),
          type: isReObd ? 'REOBD_ACTIVE' : 'NEW_ORDER_ADDED',
          newSalesOrders: Array.isArray(sig.newSalesOrders) ? sig.newSalesOrders : undefined,
          forceOverrideArchive: Boolean(sig.forceOverrideArchive),
          ts: Number(sig.ts || Date.now()),
        };
      }
      chrome.storage.local.set({ [targetKey]: map }, () => {
        broadcastToAllTabs({ type: 'STATE_UPDATED', reason: 'demand_signal' });
        broadcastToAllTabs({ type: pushType, map });
        broadcastLiveStatusBg();
        sendResponse({ ok: true, map });
      });
    });
    return true;
  }

  if (msg.type === 'DISMISS_DEMAND_SIGNAL') {
    const dUp = String(msg.demandId || '').trim().toUpperCase();
    const kind = String(msg.kind || 'ALL').toUpperCase();
    chrome.storage.local.get([KEY_REOBD_DEMANDS, KEY_NEW_ORDER_ALERTS], (res) => {
      const reMap = (res[KEY_REOBD_DEMANDS] && typeof res[KEY_REOBD_DEMANDS] === 'object') ? Object.assign({}, res[KEY_REOBD_DEMANDS]) : {};
      const newMap = (res[KEY_NEW_ORDER_ALERTS] && typeof res[KEY_NEW_ORDER_ALERTS] === 'object') ? Object.assign({}, res[KEY_NEW_ORDER_ALERTS]) : {};
      const updates = {};
      if (dUp) {
        if (kind === 'REOBD' || kind === 'ALL') {
          delete reMap[dUp];
          updates[KEY_REOBD_DEMANDS] = reMap;
        }
        if (kind === 'NEW_ORDER' || kind === 'ALL') {
          delete newMap[dUp];
          updates[KEY_NEW_ORDER_ALERTS] = newMap;
        }
      }
      chrome.storage.local.set(updates, () => {
        broadcastToAllTabs({ type: 'STATE_UPDATED', reason: 'demand_signal' });
        if (updates[KEY_REOBD_DEMANDS]) broadcastToAllTabs({ type: 'PUSH_REOBD_DEMANDS_TO_APP', map: reMap });
        if (updates[KEY_NEW_ORDER_ALERTS]) broadcastToAllTabs({ type: 'PUSH_NEW_ORDER_ALERTS_TO_APP', map: newMap });
        broadcastLiveStatusBg();
        sendResponse({ ok: true });
      });
    });
    return true;
  }

  if (msg.type === 'ADD_OBD_LOG') {
    chrome.storage.local.get([KEY_LOG], (res) => {
      const log = Array.isArray(res[KEY_LOG]) ? res[KEY_LOG] : [];
      const entry = msg.entry;
      const existIdx = log.findIndex(
        (e) => e.salesOrder === entry.salesOrder && e.obdNo === entry.obdNo && String(e.splitTag || '') === String(entry.splitTag || '')
      );
      if (existIdx < 0) {
        log.push(entry);
      } else {
        const prevEnt = log[existIdx] || {};
        const prevMats = Array.isArray(prevEnt.materials) ? prevEnt.materials : [];
        const newMats = Array.isArray(entry.materials) ? entry.materials : [];
        const mergedMats = Array.from(new Set(prevMats.concat(newMats).filter(Boolean)));
        log[existIdx] = Object.assign({}, prevEnt, entry, {
          drCode: entry.drCode || prevEnt.drCode || '',
          splitTag: entry.splitTag || prevEnt.splitTag || '',
          materials: mergedMats,
        });
      }
      chrome.storage.local.set({ [KEY_LOG]: log }, () => {
        broadcastToActiveTab({ type: 'STATE_UPDATED', reason: 'obd', count: log.length, obd: entry.obdNo });
        broadcastToAllTabs({ type: 'PUSH_OBDS_TO_APP', entries: log });
        broadcastLiveStatusBg();
        sendResponse({ ok: true, count: log.length });
      });
    });
    return true;
  }

  if (msg.type === 'PUSH_OBDS_NOW') {
    chrome.storage.local.get([KEY_LOG, KEY_SKU_LEDGER], (res) => {
      const log = Array.isArray(res[KEY_LOG]) ? res[KEY_LOG] : [];
      const ledger = (res[KEY_SKU_LEDGER] && typeof res[KEY_SKU_LEDGER] === 'object') ? res[KEY_SKU_LEDGER] : {};
      broadcastToAllTabs({ type: 'PUSH_OBDS_TO_APP', entries: log, force: true });
      broadcastToAllTabs({ type: 'PUSH_SKU_LEDGER_TO_APP', ledger, replace: false });
      sendResponse({ ok: true, count: log.length });
    });
    return true;
  }

  if (msg.type === 'CLEAR_LOG') {
    chrome.storage.local.set({ [KEY_LOG]: [] }, () => {
      broadcastToActiveTab({ type: 'STATE_UPDATED', reason: 'clear_log' });
      broadcastLiveStatusBg();
      sendResponse({ ok: true });
    });
    return true;
  }

  if (msg.type === 'SAVE_CALIBRATION') {
    chrome.storage.local.get([KEY_CAL], (res) => {
      const allCal = res[KEY_CAL] || {};
      const host = msg.host || 'default';
      allCal[host] = Object.assign({}, allCal[host] || {}, msg.fields || {});
      chrome.storage.local.set({ [KEY_CAL]: allCal }, () => {
        broadcastToActiveTab({ type: 'STATE_UPDATED', reason: 'cal' });
        sendResponse({ ok: true, calibration: allCal });
      });
    });
    return true;
  }

  if (msg.type === 'RESET_CALIBRATION') {
    chrome.storage.local.get([KEY_CAL], (res) => {
      const allCal = res[KEY_CAL] || {};
      if (msg.host) delete allCal[msg.host];
      chrome.storage.local.set({ [KEY_CAL]: allCal }, () => {
        broadcastToActiveTab({ type: 'STATE_UPDATED', reason: 'cal' });
        sendResponse({ ok: true });
      });
    });
    return true;
  }

  if (msg.type === 'IMPORT_BACKUP') {
    const b = (msg.backup && typeof msg.backup === 'object') ? msg.backup : {};
    const updates = {};
    if (b.calibration && typeof b.calibration === 'object') updates[KEY_CAL] = b.calibration;
    if (b.stockPolicy === 'strict' || b.stockPolicy === 'skip_short' || b.stockPolicy === 'take_atp') updates[KEY_POLICY] = b.stockPolicy;
    if (typeof b.skipOnError === 'boolean') updates[KEY_SKIP_ERR] = b.skipOnError;
    if (typeof b.ignoreDoneSku === 'boolean') updates[KEY_IGNORE_DONE] = b.ignoreDoneSku;
    if (typeof b.pauseBeforePgi === 'boolean') {
      updates[KEY_PAUSE_BEFORE_PGI] = b.pauseBeforePgi;
      updates[KEY_PAUSE_BEFORE_PGI_TS] = Date.now();
    }
    if (typeof b.saveObdOnly === 'boolean') {
      updates[KEY_SAVE_OBD_ONLY] = b.saveObdOnly;
      updates[KEY_SAVE_OBD_ONLY_TS] = Date.now();
    }
    if (typeof b.pauseOnShort === 'boolean') updates[KEY_PAUSE_ON_SHORT] = b.pauseOnShort;
    if (b.batchSplitMode === 'button_only' || b.batchSplitMode === 'with_picking_plus') {
      updates[KEY_BATCH_MODE] = b.batchSplitMode;
      updates[KEY_BATCH_MODE_TS] = Date.now();
    }
    if (typeof b.soundAlerts === 'boolean') updates[KEY_SOUND_ALERTS] = b.soundAlerts;
    if (typeof b.autoContinueTruck === 'boolean') updates[KEY_AUTO_NEXT_TRUCK] = b.autoContinueTruck;
    if (b.speedProfile === 'turbo' || b.speedProfile === 'slow' || b.speedProfile === 'sync') updates[KEY_SPEED_PROFILE] = b.speedProfile;
    else if (b.speedProfile === 'normal') updates[KEY_SPEED_PROFILE] = 'sync';
    if (b.hudSize && typeof b.hudSize === 'object') updates[KEY_HUD_SIZE] = normalizeHudSizeBg(b.hudSize);
    if (b.hudStyle && typeof b.hudStyle === 'object') updates[KEY_HUD_STYLE] = normalizeHudStyleBg(b.hudStyle);
    if (Array.isArray(b.dc10SeparateSkus) && b.dc10SeparateSkus.length > 0) updates[KEY_DC10_SEPS] = normDc10SepsBg(b.dc10SeparateSkus);
    chrome.storage.local.set(updates, () => {
      broadcastToAllTabs({ type: 'STATE_UPDATED', reason: 'import_backup' });
      if (typeof updates[KEY_PAUSE_BEFORE_PGI] === 'boolean') {
        broadcastToAllTabs({ type: 'PUSH_PAUSE_BEFORE_PGI_TO_APP', enabled: updates[KEY_PAUSE_BEFORE_PGI], ts: updates[KEY_PAUSE_BEFORE_PGI_TS] });
      }
      if (typeof updates[KEY_SAVE_OBD_ONLY] === 'boolean') {
        broadcastToAllTabs({ type: 'PUSH_SAVE_OBD_ONLY_TO_APP', enabled: updates[KEY_SAVE_OBD_ONLY], ts: updates[KEY_SAVE_OBD_ONLY_TS] });
      }
      if (updates[KEY_BATCH_MODE]) {
        broadcastToAllTabs({ type: 'PUSH_BATCH_MODE_TO_APP', mode: updates[KEY_BATCH_MODE], ts: updates[KEY_BATCH_MODE_TS] });
      }
      sendResponse({ ok: true });
    });
    return true;
  }

  if (msg.type === 'TOGGLE_HUD') {
    const next = Boolean(msg.open);
    const closeAll = Boolean(msg.closeAll || (!next && msg.closeAll !== false));
    if (closeAll) {
      setVl01nTabHud(null, false, true, (v) => sendResponse({ ok: true, open: v }));
      return true;
    }
    const senderTid = (sender && sender.tab && sender.tab.id) ? sender.tab.id : (msg.tabId || null);
    if (senderTid) {
      setVl01nTabHud(senderTid, next, false, (v) => sendResponse({ ok: true, open: v }));
    } else {
      chrome.tabs.query({ active: true, currentWindow: true }, (tabs) => {
        const activeTid = (tabs && tabs[0] && tabs[0].id) ? tabs[0].id : null;
        setVl01nTabHud(activeTid, next, false, (v) => sendResponse({ ok: true, open: v }));
      });
    }
    return true;
  }

  if (msg.type === 'CLEAR_ALL') {
    chrome.storage.local.remove([KEY_QUEUE, KEY_CURSOR], () => {
      chrome.storage.local.set(
        {
          [KEY_AUTORUN]: { running: false, phase: 'IDLE', ts: Date.now() },
          [KEY_CLEARED_TS]: Date.now(),
        },
        () => {
          broadcastToAllTabs({ type: 'STATE_UPDATED', reason: 'clear_queue' });
          broadcastLiveStatusBg();
          sendResponse({ ok: true });
        }
      );
    });
    return true;
  }

  if (msg.type === 'GET_LIVE_STATUS') {
    chrome.storage.local.get(
      [KEY_QUEUE, KEY_CURSOR, KEY_LOG, KEY_AUTORUN, KEY_SKIPPED_LOG, KEY_SKU_LEDGER, KEY_PAUSE_BEFORE_PGI, KEY_SAVE_OBD_ONLY, KEY_PAUSE_ON_SHORT, KEY_VARIANCE_LOG, KEY_SPEED_PROFILE, KEY_REOBD_DEMANDS, KEY_NEW_ORDER_ALERTS, KEY_AUTO_NEXT_TRUCK, KEY_BATCH_MODE, KEY_IGNORE_DONE, KEY_SKIP_ERR, KEY_SAP_BASE_URL],
      (res) => {
        chrome.tabs.query({}, (tabs) => {
          const sapTabs = (tabs || []).filter((t) => t && /s4hana|sap\\.com|OutboundDelivery|sap-vl01n-demo=1/i.test(String(t.url || '')) && !/SalesOrder[-_]?(?:change|manage|display)|\\bVA0[23]\\b|ChangeSalesOrder/i.test(String(t.url || '')));
          if (sapTabs.length > 0) rememberSapBaseUrlBg(sapTabs[0].url);
          sendResponse({ ok: true, status: buildLiveStatusBg(Object.assign({}, res, { __sapTabOpen: sapTabs.length > 0 })) });
        });
      }
    );
    return true;
  }

  if (msg.type === 'REMOTE_STOP_AUTORUN') {
    chrome.storage.local.set({ [KEY_AUTORUN]: { running: false, phase: 'IDLE', ts: Date.now() } }, () => {
      broadcastToAllTabs({ type: 'FORCE_STOP', reason: msg.reason || 'Stopped from GaadiDispatch bar.' });
      broadcastLiveStatusBg();
      sendResponse({ ok: true });
    });
    return true;
  }

  if (msg.type === 'REMOTE_START_AUTORUN') {
    const wantFocus = msg.focusTab !== false;
    chrome.storage.local.get([KEY_SAP_BASE_URL], (st) => {
      const sapBase = String(st[KEY_SAP_BASE_URL] || DEFAULT_SAP_BASE_URL_BG);
      chrome.tabs.query({}, (tabs) => {
        let matched = false;
        let focused = false;
        (tabs || []).forEach((t) => {
          if (!t || !t.id) return;
          const u = String(t.url || '');
          if (/s4hana|sap\\.com|OutboundDelivery[-_]?create|sap-vl01n-demo=1/i.test(u) && !/BillingDocument|manageOutputItems|SalesOrder[-_]?(?:change|manage|display)|\\bVA0[23]\\b|ChangeSalesOrder/i.test(u)) {
            matched = true;
            rememberSapBaseUrlBg(u);
            if (wantFocus && !focused) {
              focused = true;
              try { chrome.tabs.update(t.id, { active: true }); } catch (e) {}
              try { if (t.windowId) chrome.windows.update(t.windowId, { focused: true }); } catch (e) {}
            }
            chrome.tabs.sendMessage(t.id, { type: 'FORCE_START' }).catch(() => {});
          }
        });
        if (!matched) {
          const openUrl = sapBase + '#OutboundDelivery-create';
          chrome.tabs.create({ url: openUrl, active: wantFocus }, () => {
            void chrome.runtime.lastError;
          });
        }
        sendResponse({ ok: true, focused, matched });
      });
    });
    return true;
  }

  if (msg.type === 'REMOTE_OPEN_SAP_APP') {
    const target = String(msg.target || 'vl01n');
    const hashMap = {
      vl01n: '#OutboundDelivery-create',
      billing: '#BillingDocument-manage',
      delivery_notes: '#OutboundDelivery-manageOutputItems',
      va05: '#SalesOrder-list',
      mb52: '#MaterialStock-displayMultipleMaterials',
      vl06o: '#OutboundDelivery-manage',
    };
    const matchMap = {
      vl01n: /OutboundDelivery[-_]?create|VL01N/i,
      billing: /BillingDocument[-_]?manage/i,
      delivery_notes: /manageOutputItems/i,
      va05: /SalesOrder[-_]?(list|manage|display)/i,
      mb52: /MaterialStock|displayMultipleMaterials|Stock/i,
      vl06o: /OutboundDelivery[-_]?(manage|list)/i,
    };
    const targetHash = hashMap[target] || '#OutboundDelivery-create';
    const targetRe = matchMap[target] || /s4hana|sap\\.com/i;
    chrome.storage.local.get([KEY_SAP_BASE_URL], (st) => {
      const sapBase = String(st[KEY_SAP_BASE_URL] || DEFAULT_SAP_BASE_URL_BG);
      chrome.tabs.query({}, (tabs) => {
        const list = Array.isArray(tabs) ? tabs : [];
        const exact = list.find((t) => t && t.id && targetRe.test(String(t.url || '')));
        const anySap = list.find((t) => t && t.id && /s4hana|sap\\.com/i.test(String(t.url || '')));
        if (anySap && anySap.url) rememberSapBaseUrlBg(anySap.url);
        if (exact && exact.id) {
          try { chrome.tabs.update(exact.id, { active: true }); } catch (e) {}
          try { if (exact.windowId) chrome.windows.update(exact.windowId, { focused: true }); } catch (e) {}
          sendResponse({ ok: true, focusedExisting: true, url: exact.url });
          return;
        }
        const openBase = (anySap && anySap.url && /^https?:/i.test(anySap.url))
          ? anySap.url.split('#')[0]
          : sapBase;
        chrome.tabs.create({ url: openBase + targetHash, active: true }, () => {
          void chrome.runtime.lastError;
          sendResponse({ ok: true, openedNew: true, url: openBase + targetHash });
        });
      });
    });
    return true;
  }

  if (msg.type === 'REMOTE_STEP_ORDER') {
    const delta = Number(msg.delta || 1) >= 0 ? 1 : -1;
    chrome.storage.local.get([KEY_QUEUE, KEY_CURSOR], (res) => {
      const q = res[KEY_QUEUE];
      const trucks = (q && Array.isArray(q.trucks)) ? q.trucks : [];
      if (trucks.length === 0) {
        sendResponse({ ok: false });
        return;
      }
      const cur = res[KEY_CURSOR] || { truckIdx: 0, orderIdx: 0 };
      let ti = Math.max(0, Math.min(trucks.length - 1, Number(cur.truckIdx) || 0));
      let oi = (Number(cur.orderIdx) || 0) + delta;
      const curOrders = Array.isArray(trucks[ti] && trucks[ti].orders) ? trucks[ti].orders : [];
      if (oi >= curOrders.length) {
        if (ti + 1 < trucks.length) { ti += 1; oi = 0; }
        else { oi = Math.max(0, curOrders.length - 1); }
      } else if (oi < 0) {
        if (ti > 0) {
          ti -= 1;
          const prevOrders = Array.isArray(trucks[ti] && trucks[ti].orders) ? trucks[ti].orders : [];
          oi = Math.max(0, prevOrders.length - 1);
        } else {
          oi = 0;
        }
      }
      const nextCur = { truckIdx: ti, orderIdx: oi };
      chrome.storage.local.set({ [KEY_CURSOR]: nextCur }, () => {
        broadcastToAllTabs({ type: 'STATE_UPDATED', reason: 'cursor' });
        broadcastLiveStatusBg();
        sendResponse({ ok: true, cursor: nextCur });
      });
    });
    return true;
  }

  if (msg.type === 'REMOTE_STEP_ACTION') {
    const stepAction = String(msg.stepAction || '');
    const wantFocus = msg.focusTab !== false;
    chrome.tabs.query({}, (tabs) => {
      let sent = false;
      (tabs || []).forEach((t) => {
        if (!t || !t.id) return;
        const u = String(t.url || '');
        if (/s4hana|sap\\.com|OutboundDelivery|sap-vl01n-demo=1/i.test(u) && !/BillingDocument|manageOutputItems/i.test(u)) {
          if (!sent) {
            sent = true;
            if (wantFocus) {
              try { chrome.tabs.update(t.id, { active: true }); } catch (e) {}
              try { if (t.windowId) chrome.windows.update(t.windowId, { focused: true }); } catch (e) {}
            }
          }
          chrome.tabs.sendMessage(t.id, { type: 'FORCE_STEP_ACTION', stepAction }).catch(() => {});
        }
      });
      if (!sent) broadcastToActiveTab({ type: 'FORCE_STEP_ACTION', stepAction });
      sendResponse({ ok: true, sent });
    });
    return true;
  }

  if (msg.type === 'OPEN_APP_VIEW') {
    const view = String(msg.view || 'fg_pipeline');
    chrome.tabs.query({}, (tabs) => {
      const list = Array.isArray(tabs) ? tabs : [];
      let done = false;
      let pending = list.length;
      if (pending === 0) {
        sendResponse({ ok: false });
        return;
      }
      const finish = (found) => {
        if (done) return;
        done = true;
        sendResponse({ ok: found });
      };
      const timer = setTimeout(() => finish(false), 900);
      list.forEach((t) => {
        if (!t || !t.id) {
          pending -= 1;
          if (pending <= 0) { clearTimeout(timer); finish(false); }
          return;
        }
        chrome.tabs.sendMessage(t.id, { type: 'OPEN_APP_VIEW_MSG', view }, (res) => {
          if (chrome.runtime.lastError) {
            pending -= 1;
            if (pending <= 0) { clearTimeout(timer); finish(false); }
            return;
          }
          if (res && res.ok && res.isApp && !done) {
            clearTimeout(timer);
            try { chrome.tabs.update(t.id, { active: true }); } catch (e) {}
            try { if (t.windowId) chrome.windows.update(t.windowId, { focused: true }); } catch (e) {}
            finish(true);
            return;
          }
          pending -= 1;
          if (pending <= 0) { clearTimeout(timer); finish(false); }
        });
      });
    });
    return true;
  }

  if (msg.type === 'RELAY_TO_FRAMES') {
    const tabId = (sender && sender.tab && sender.tab.id) ? sender.tab.id : null;
    const payload = Object.assign({ type: 'FRAME_ACTION' }, msg.payload || {});
    if (tabId) {
      chrome.tabs.sendMessage(tabId, payload).catch(() => {});
    } else {
      broadcastToActiveTab(payload);
    }
    sendResponse({ ok: true });
    return false;
  }

  if (msg.type === 'REPORT_TO_TOP') {
    const tabId = (sender && sender.tab && sender.tab.id) ? sender.tab.id : null;
    const payload = Object.assign({ type: 'FRAME_REPORT' }, msg.payload || {});
    if (tabId) {
      chrome.tabs.sendMessage(tabId, payload, { frameId: 0 }).catch(() => {});
    }
    sendResponse({ ok: true });
    return false;
  }

  return false;
});

function autoInjectIntoOpenTabs() {
  chrome.tabs.query({}, (tabs) => {
    if (!Array.isArray(tabs)) return;
    for (let i = 0; i < tabs.length; i++) {
      const t = tabs[i];
      if (!t || !t.id || !t.url) continue;
      if (!/^https?:\\/\\//i.test(t.url)) continue;
      try {
        chrome.scripting.executeScript({
          target: { tabId: t.id, allFrames: true },
          files: ['content.js'],
        }).catch(() => {});
      } catch (e) {}
    }
  });
}

function pullQueueOnStartup() {
  chrome.storage.local.get([KEY_QUEUE, KEY_CLEARED_TS], (st) => {
    if (st && st[KEY_QUEUE] && Array.isArray(st[KEY_QUEUE].trucks) && st[KEY_QUEUE].trucks.length > 0) return;
    const clearedTs = Number((st && st[KEY_CLEARED_TS]) || 0);
    chrome.tabs.query({}, (tabs) => {
      if (!Array.isArray(tabs) || tabs.length === 0) return;
      let best = null;
      let pending = tabs.length;
      const done = () => {
        if (best && best.queue && Array.isArray(best.queue.trucks) && best.queue.trucks.length > 0 && Number(best.ts || 0) > clearedTs) {
          chrome.storage.local.set(
            {
              [KEY_QUEUE]: best.queue,
              [KEY_CURSOR]: { truckIdx: 0, orderIdx: 0 },
              [KEY_HUD_FORCE]: false,
              [KEY_AUTORUN]: { running: false, phase: 'IDLE', ts: Date.now() },
              [KEY_CLEARED_TS]: 0,
            },
            () => broadcastToAllTabs({ type: 'STATE_UPDATED', reason: 'queue' })
          );
        }
      };
      const timer = setTimeout(done, 1100);
      for (let i = 0; i < tabs.length; i++) {
        const t = tabs[i];
        if (!t || !t.id) {
          pending -= 1;
          if (pending <= 0) { clearTimeout(timer); done(); }
          continue;
        }
        chrome.tabs.sendMessage(t.id, { type: 'READ_APP_LOCAL_QUEUE', force: false }, (resp) => {
          void chrome.runtime.lastError;
          if (resp && resp.ok && resp.queue && Array.isArray(resp.queue.trucks) && resp.queue.trucks.length > 0) {
            if (!best || Number(resp.ts || 0) >= Number(best.ts || 0)) {
              best = { ts: Number(resp.ts || 0), queue: resp.queue };
            }
          }
          pending -= 1;
          if (pending <= 0) { clearTimeout(timer); done(); }
        });
      }
    });
  });
}

if (chrome.runtime && chrome.runtime.onInstalled) {
  chrome.runtime.onInstalled.addListener(() => {
    autoInjectIntoOpenTabs();
    setTimeout(pullQueueOnStartup, 650);
  });
}

function broadcastToActiveTab(message) {
  chrome.tabs.query({ active: true, currentWindow: true }, (tabs) => {
    if (tabs && tabs[0] && tabs[0].id) {
      chrome.tabs.sendMessage(tabs[0].id, message).catch(() => {});
    }
  });
}

function broadcastToAllTabs(message) {
  chrome.tabs.query({}, (tabs) => {
    if (!Array.isArray(tabs)) return;
    for (let i = 0; i < tabs.length; i++) {
      if (tabs[i] && tabs[i].id) {
        chrome.tabs.sendMessage(tabs[i].id, message).catch(() => {});
      }
    }
  });
}
`;

const EXT_POPUP_HTML = `<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8" />
  <title>GaadiDispatch VL01N Workstation</title>
  <link rel="stylesheet" href="popup.css" />
</head>
<body>
  <div class="shell">
    <header class="hdr">
      <div class="hdr-left">
        <div class="title">GD · VL01N <span class="ver">v8.17</span></div>
        <div class="sub">SAP S/4HANA Delivery Workstation · Alt+Shift+B</div>
      </div>
      <span id="statusBadge" class="badge">IDLE</span>
    </header>

    <main class="main">
      <section class="card">
        <div class="sec-head">
          <span class="lbl">1. Queue Sync &amp; Import</span>
        </div>
        <div class="row gap">
          <button id="btnAutoPull" class="btn primary">Auto-Copy App Queue</button>
          <button id="btnPasteQueue" class="btn">Paste</button>
        </div>
        <textarea id="txtQueue" rows="2" placeholder='Optional: paste GaadiDispatch queue JSON...'></textarea>
        <div class="row gap">
          <button id="btnLoadText" class="btn">Load JSON</button>
          <button id="btnClearQueue" class="btn danger">Clear</button>
        </div>
      </section>

      <section id="activeCard" class="card hidden">
        <div class="sec-head">
          <span class="lbl">2. Active Dispatch Queue</span>
        </div>
        <div id="activeSummary" class="summary"></div>
        <div class="row gap">
          <button id="btnOpenHud" class="btn primary">Open SAP Workstation</button>
          <button id="btnHideHud" class="btn">Hide</button>
        </div>
      </section>

      <section class="card">
        <div class="sec-head">
          <span class="lbl">3. Captured OBDs (<span id="obdCount">0</span>)</span>
          <button id="btnCopyObds" class="btn mini primary">Copy OBDs</button>
        </div>
        <div id="obdList" class="obd-list">No OBDs captured yet.</div>
        <div class="row gap">
          <button id="btnClearObds" class="btn mini">Clear Log</button>
          <button id="btnResetCal" class="btn mini">Reset Calibration</button>
        </div>
      </section>

      <div id="msg" class="msg"></div>
    </main>
  </div>
  <script src="popup.js"></script>
</body>
</html>
`;

const EXT_POPUP_CSS = `* { box-sizing: border-box; }
body {
  margin: 0;
  font-family: "Segoe UI", system-ui, -apple-system, sans-serif;
  background: #f1f5f9;
  color: #0f172a;
  width: 348px;
  font-size: 12px;
  -webkit-font-smoothing: antialiased;
}
.shell {
  display: flex;
  flex-direction: column;
}
.hdr {
  background: #0f172a;
  color: #f8fafc;
  padding: 9px 12px;
  display: flex;
  align-items: center;
  justify-content: space-between;
  border-bottom: 1px solid #1e293b;
}
.hdr-left { display: flex; flex-direction: column; gap: 1px; }
.title { font-weight: 700; font-size: 12.5px; letter-spacing: -0.01em; display: flex; align-items: center; gap: 6px; }
.ver { font-family: Consolas, monospace; font-size: 10px; font-weight: 700; padding: 1px 5px; border-radius: 3px; background: #1e293b; color: #38bdf8; border: 1px solid #334155; }
.sub { font-size: 10px; color: #94a3b8; }
.badge {
  font-family: Consolas, monospace;
  font-size: 9.5px;
  font-weight: 700;
  padding: 2px 6px;
  border-radius: 3px;
  background: #1e293b;
  color: #cbd5e1;
  border: 1px solid #334155;
  letter-spacing: 0.04em;
}
.badge.ready { background: #065f46; color: #ecfdf5; border-color: #10b981; }
.main { padding: 10px; display: flex; flex-direction: column; gap: 8px; }
.card {
  background: #ffffff;
  border: 1px solid #cbd5e1;
  border-radius: 5px;
  padding: 8px 10px;
  display: flex;
  flex-direction: column;
  gap: 6px;
}
.hidden { display: none !important; }
.sec-head { display: flex; align-items: center; justify-content: space-between; gap: 6px; }
.lbl { font-size: 10.5px; font-weight: 700; color: #334155; text-transform: uppercase; letter-spacing: 0.04em; }
.row { display: flex; align-items: center; }
.row.gap { gap: 6px; }
textarea {
  width: 100%;
  border: 1px solid #cbd5e1;
  border-radius: 4px;
  padding: 5px 6px;
  font-family: Consolas, monospace;
  font-size: 10px;
  background: #f8fafc;
  color: #0f172a;
  resize: vertical;
}
textarea:focus { outline: none; border-color: #0f766e; background: #fff; }
.btn {
  flex: 1;
  padding: 6px 8px;
  border: 1px solid #cbd5e1;
  background: #f8fafc;
  color: #0f172a;
  border-radius: 4px;
  font-size: 11px;
  font-weight: 600;
  cursor: pointer;
  transition: background 0.12s ease;
}
.btn:hover { background: #e2e8f0; }
.btn.primary { background: #0f766e; color: #ffffff; border-color: #115e59; }
.btn.primary:hover { background: #115e59; }
.btn.success { background: #0f766e; color: #ffffff; border-color: #115e59; }
.btn.success:hover { background: #115e59; }
.btn.danger { flex: 0 0 auto; color: #991b1b; border-color: #fca5a5; background: #fef2f2; }
.btn.danger:hover { background: #fee2e2; }
.btn.mini { flex: 0 0 auto; padding: 3px 8px; font-size: 10px; }
.summary {
  font-size: 11px;
  font-family: Consolas, monospace;
  font-variant-numeric: tabular-nums;
  color: #0f172a;
  background: #f8fafc;
  border: 1px solid #cbd5e1;
  border-radius: 4px;
  padding: 6px 8px;
  line-height: 1.45;
  white-space: pre-wrap;
}
.obd-list {
  max-height: 110px;
  overflow-y: auto;
  font-family: Consolas, monospace;
  font-variant-numeric: tabular-nums;
  font-size: 10px;
  background: #f8fafc;
  border: 1px solid #e2e8f0;
  border-radius: 4px;
  padding: 6px;
  white-space: pre-wrap;
}
.msg {
  font-size: 10.5px;
  color: #065f46;
  font-weight: 600;
  min-height: 14px;
}
.msg.err { color: #b91c1c; }
`;

const EXT_POPUP_JS = `function send(msg) {
  return new Promise((resolve) => chrome.runtime.sendMessage(msg, resolve));
}

function showMsg(text, isErr) {
  const el = document.getElementById('msg');
  el.textContent = text || '';
  el.className = isErr ? 'msg err' : 'msg';
}

function parseAndLoadQueue(raw) {
  try {
    const data = JSON.parse(raw);
    if (!data || !Array.isArray(data.trucks) || data.trucks.length === 0) {
      showMsg('Valid GaadiDispatch queue JSON nahi mila.', true);
      return;
    }
    send({ type: 'SET_QUEUE', payload: data }).then(() => {
      document.getElementById('txtQueue').value = '';
      showMsg('Queue loaded! SAP Fiori VL01N tab par Bot Panel open ho gaya.', false);
      render();
    });
  } catch (e) {
    showMsg('JSON parse error: Pehle App se "Copy Queue" dabayein.', true);
  }
}

async function render() {
  const st = await send({ type: 'GET_STATE' });
  const badge = document.getElementById('statusBadge');
  const activeCard = document.getElementById('activeCard');
  const activeSummary = document.getElementById('activeSummary');
  const obdCount = document.getElementById('obdCount');
  const obdList = document.getElementById('obdList');

  if (st && st.queue && Array.isArray(st.queue.trucks) && st.queue.trucks.length > 0) {
    badge.textContent = 'Ready';
    badge.className = 'badge ready';
    activeCard.classList.remove('hidden');
    const ti = Math.min(st.cursor.truckIdx || 0, st.queue.trucks.length - 1);
    const truck = st.queue.trucks[ti];
    const totalOrders = st.queue.trucks.reduce((s, t) => s + (t.orders ? t.orders.length : 0), 0);
    const varArr = (st && Array.isArray(st.varianceLog)) ? st.varianceLog : [];
    const skipArr = (st && Array.isArray(st.skippedLog)) ? st.skippedLog : [];
    const shortLine = varArr.length > 0 ? (' | ⚠ Short/ATP Alerts: ' + varArr.length) : '';
    const skipLine = skipArr.length > 0 ? (' | Skipped: ' + skipArr.length) : '';
    activeSummary.textContent =
      'Trucks: ' + st.queue.trucks.length +
      ' | Total SOs: ' + totalOrders + shortLine + skipLine +
      '\\nActive: ' + (truck.vehicleNo || '-') +
      ' (' + (truck.colorCode || '-') + ') · SO ' +
      ((st.cursor.orderIdx || 0) + 1) + '/' + (truck.orders ? truck.orders.length : 0);
  } else {
    badge.textContent = 'Idle';
    badge.className = 'badge';
    activeCard.classList.add('hidden');
  }

  const log = (st && Array.isArray(st.log)) ? st.log : [];
  obdCount.textContent = String(log.length);
  if (log.length === 0) {
    obdList.textContent = 'No OBDs captured yet.';
  } else {
    obdList.textContent = log
      .map((e) => [e.demandId || '', e.vehicleNo || '', e.salesOrder || '', e.obdNo || ''].join('\\t'))
      .join('\\n');
  }
}

let triedAutoPull = false;
async function pullFromApp(force) {
  const res = await send({ type: 'PULL_QUEUE_FROM_APP', force: Boolean(force) });
  if (res && res.ok) {
    showMsg('Queue auto-copied from GaadiDispatch tab!', false);
    render();
    return true;
  }
  if (force) {
    try {
      const raw = await navigator.clipboard.readText();
      if (raw && raw.indexOf('GaadiDispatch-Fiori-VL01N') !== -1) {
        parseAndLoadQueue(raw);
        return true;
      }
    } catch (e) {}
    showMsg('Open GaadiDispatch tab me koi queue nahi mili — Demand banayein ya Copy Queue dabayein.', true);
  }
  return false;
}

document.getElementById('btnAutoPull').addEventListener('click', () => {
  void pullFromApp(true);
});

document.getElementById('btnPasteQueue').addEventListener('click', async () => {
  try {
    const raw = await navigator.clipboard.readText();
    parseAndLoadQueue(raw);
  } catch (e) {
    showMsg('Clipboard read blocked. Neeche box me Ctrl+V karke "Load Pasted JSON" dabayein.', true);
  }
});

document.getElementById('btnLoadText').addEventListener('click', () => {
  parseAndLoadQueue(document.getElementById('txtQueue').value.trim());
});

document.getElementById('btnClearQueue').addEventListener('click', async () => {
  await send({ type: 'CLEAR_ALL' });
  showMsg('Queue cleared.', false);
  render();
});

document.getElementById('btnOpenHud').addEventListener('click', async () => {
  await send({ type: 'TOGGLE_HUD', open: true });
  showMsg('Bot panel shown on SAP tab.', false);
  window.close();
});

document.getElementById('btnHideHud').addEventListener('click', async () => {
  await send({ type: 'TOGGLE_HUD', open: false, closeAll: true });
  showMsg('Bot panel hidden in ALL tabs.', false);
});

document.getElementById('btnCopyObds').addEventListener('click', async () => {
  const st = await send({ type: 'GET_STATE' });
  const log = (st && Array.isArray(st.log)) ? st.log : [];
  if (log.length === 0) {
    showMsg('Abhi koi OBD capture nahi hua hai.', true);
    return;
  }
  const text = log
    .map((e) => [e.demandId || '', e.vehicleNo || '', e.salesOrder || '', e.obdNo || ''].join('\\t'))
    .join('\\n');
  await navigator.clipboard.writeText(text);
  showMsg(log.length + ' OBDs copied! GaadiDispatch me paste karein.', false);
});

document.getElementById('btnClearObds').addEventListener('click', async () => {
  await send({ type: 'CLEAR_LOG' });
  showMsg('OBD log cleared.', false);
  render();
});

document.getElementById('btnResetCal').addEventListener('click', async () => {
  chrome.tabs.query({ active: true, currentWindow: true }, async (tabs) => {
    let host = 'default';
    try {
      if (tabs[0] && tabs[0].url) host = new URL(tabs[0].url).host;
    } catch (e) {}
    await send({ type: 'RESET_CALIBRATION', host });
    showMsg('Field calibration reset for ' + host, false);
  });
});

render().then(() => {
  if (!triedAutoPull) {
    triedAutoPull = true;
    send({ type: 'GET_STATE' }).then((st) => {
      if (!st || !st.queue || !Array.isArray(st.queue.trucks) || st.queue.trucks.length === 0) {
        void pullFromApp(false);
      }
    });
  }
});
`;

const EXT_CONTENT_JS = `// GaadiDispatch SAP Fiori VL01N Auto-Punch Engine v8.17
// Workstation HUD · Scope-Locked Auto Engine · Verified ATP Picking · Session-Safe Ledger
(function () {
  if (window.__GD_VL01N_BOT_V8_1__) return;
  window.__GD_VL01N_BOT_V8_1__ = true;

  const IS_TOP = window.self === window.top;
  const HOST_KEY = (() => {
    try { return window.location.host || 'default'; } catch (e) { return 'default'; }
  })();
  const IS_BILLING_PAGE = (() => {
    try {
      const u = String(window.location.href || '');
      return /BillingDocument-manage|CA_OC_OUTPUT_REQUEST_SRV/i.test(u);
    } catch (e) { return false; }
  })();
  const IS_SAP_PAGE = (() => {
    try {
      const u = String(window.location.href || '');
      return !IS_BILLING_PAGE && /s4hana|sap\\.com|sap\\.corp|fiori|webgui|vl01n|outbounddelivery/i.test(u);
    } catch (e) { return false; }
  })();
  const CAN_BRIDGE_APP = !IS_SAP_PAGE && (
    IS_TOP ||
    /run\\.app|localhost|127\\.0\\.0\\.1|gaadidispatch|firebaseapp\\.com|web\\.app|pages\\.dev|vercel\\.app/i.test(HOST_KEY) ||
    /GaadiDispatch/i.test(String(document.title || ''))
  );

  let currentState = {
    queue: null,
    cursor: { truckIdx: 0, orderIdx: 0 },
    log: [],
    calibration: {},
    hudOpen: false,
    hudForce: false,
    hudSize: { width: 348, maxHeight: 0, preset: 'M', fontScale: 1.0 },
    hudStyle: { theme: 'light', density: 'normal', opacity: 1, dock: 'right', collapsed: false, showCal: true, posLeft: null, posTop: null },
    autoRun: { running: false, phase: 'IDLE', ts: 0, balanceSweepMode: false, balanceSweepDemandId: '' },
    stockPolicy: 'take_atp',
    skipOnError: true,
    skippedLog: [],
    skuLedger: {},
    ignoreDoneSku: true,
    pauseBeforePgi: false,
    pauseBeforePgiTs: 0,
    saveObdOnly: false,
    saveObdOnlyTs: 0,
    pauseOnShort: false,
    varianceLog: [],
    batchSplitMode: 'with_picking_plus',
    batchSplitModeTs: 0,
    soundAlerts: true,
    autoContinueTruck: false,
    speedProfile: 'sync',
    dc10SeparateSkus: ['FG500012', 'FG500001', 'FG500023', 'FG500039', 'FG500014N*'],
    reObdDemands: {},
    newOrderAlerts: {},
  };
  let manualReObdDemands = {};
  let manualStopGuardUntil = 0;
  let autoRunSessionSeq = 0;
  let multiDemandOpen = false;
  let selectedDemandIds = {};
  let hudActiveTab = 'run';
  let pendingTableFilter = 'all';
  let selectedPendingKeys = {};
  let lastVarianceAlert = null;
  let awaitingCleanInitScreen = false;
  let autoNudgeTimer = null;
  let lastVerifiedPlan = null;
  let sharedAlertAudioCtx = null;
  let designDrawerOpen = false;

  function playBotAlertSound(kind) {
    if (currentState.soundAlerts === false) return;
    try {
      const Ctor = window.AudioContext || window.webkitAudioContext;
      if (!Ctor) return;
      if (!sharedAlertAudioCtx || sharedAlertAudioCtx.state === 'closed') {
        sharedAlertAudioCtx = new Ctor();
      }
      if (sharedAlertAudioCtx.state === 'suspended') {
        void sharedAlertAudioCtx.resume().catch(() => {});
      }
      const ctx = sharedAlertAudioCtx;
      const now = ctx.currentTime;
      const steps = kind === 'done'
        ? [{ f: 523.25, d: 0.11, o: 0 }, { f: 659.25, d: 0.11, o: 0.11 }, { f: 783.99, d: 0.18, o: 0.22 }]
        : (kind === 'pause'
          ? [{ f: 440, d: 0.12, o: 0 }, { f: 587.33, d: 0.16, o: 0.13 }]
          : [{ f: 440, d: 0.14, o: 0 }, { f: 349.23, d: 0.2, o: 0.15 }]);
      for (let i = 0; i < steps.length; i++) {
        const st = steps[i];
        const osc = ctx.createOscillator();
        const gain = ctx.createGain();
        osc.type = 'sine';
        osc.frequency.setValueAtTime(st.f, now + st.o);
        gain.gain.setValueAtTime(0.001, now + st.o);
        gain.gain.exponentialRampToValueAtTime(0.14, now + st.o + 0.02);
        gain.gain.exponentialRampToValueAtTime(0.001, now + st.o + st.d);
        osc.connect(gain);
        gain.connect(ctx.destination);
        osc.start(now + st.o);
        osc.stop(now + st.o + st.d + 0.02);
      }
    } catch (e) {}
  }

  function notifyBotEvent(kind, title, message) {
    if (currentState.soundAlerts === false) return;
    playBotAlertSound(kind);
    send({ type: 'NOTIFY_ALERT', kind, title, message });
  }

  let pickMode = null;
  let lastStatusMsg = 'Ready — Alt+Shift+B (Show/Hide) · Alt+S (Sync) · Esc (Stop)';
  let lastCapturedObd = '';
  let lastLineReport = [];
  let lineSelections = {}; // { [jobKey]: { [matNorm]: { checked, qty, origQty, itm, mat, openQty, source } } }
  let lineSelectionSigs = {}; // { [jobKey]: string } — auto-invalidates stale selections when Demand/Split changes!
  let dc10Draft = {}; // { [jobKey]: { count: number, assign: { [matNorm]: number } } }
  let activeSoLinesKey = '';
  let strictMatchMode = false;
  let lastStopWasStock = false;
  let autoLoopTimer = null;
  let autoBusy = false;
  let latestScreen = { screen: 'UNKNOWN', ts: 0, busyTs: 0, mainTs: 0, mainBusyTs: 0, savedBannerTs: 0, savedObd: '', savedJobKey: '', openId: null };
  let pgiLock = { jobKey: '', clicked: false, clickedAt: 0, stableInitCount: 0, obdNo: '' };
  let autoLoopLastSpeed = '';
  let lastObsScan = 0;
  let stopAfterCurrentSo = false;
  let dupConfirmKey = '';
  let dupConfirmTs = 0;
  let runProgress = { totalToRun: 0, completedCount: 0, totalElapsedMs: 0, soStartTs: 0 };
  let stepSyncBarrier = { active: false, action: '', reqId: '', jobKey: '', sentAt: 0, acked: false, lastBeatTs: 0 };
  let punchedJobsThisRun = {};
  let committedJobKeys = {};
  let capturedObdsSeen = {};
  let readyForNewObdCapture = false;
  let localSaveClickedAt = 0;
  let enqueueCooldownUntil = 0;
  let lastVerifiedVehJobKey = '';
  let step2AutoRetryMap = {};

  function normalizeValidVehicleNo(raw) {
    const compact = String(raw || '').replace(/\\s+/g, '').trim().toUpperCase();
    if (!compact) return '';
    if (/^(?:-|NA|N\\/A|NONE|NULL|TBA|PENDING|UNKNOWN|TRUCK|0+)$/i.test(compact)) return '';
    const alnum = compact.replace(/[^A-Z0-9]/g, '');
    if (alnum.length < 3) return '';
    return compact;
  }

  function resetStepBarrier() {
    stepSyncBarrier = { active: false, action: '', reqId: '', jobKey: '', sentAt: 0, acked: false, lastBeatTs: 0 };
  }

  function beginStepBarrier(action, reqId, jobKey) {
    const now = Date.now();
    stepSyncBarrier = {
      active: true,
      action: String(action || ''),
      reqId: String(reqId || ''),
      jobKey: String(jobKey || ''),
      sentAt: now,
      acked: false,
      lastBeatTs: now,
    };
  }

  function ackStepBarrier(reqId) {
    if (!stepSyncBarrier.active) return;
    if (!reqId || stepSyncBarrier.reqId === reqId) {
      stepSyncBarrier.acked = true;
      stepSyncBarrier.lastBeatTs = Date.now();
    }
  }

  function completeStepBarrier(reqId, action) {
    if (!stepSyncBarrier.active) return;
    if ((reqId && stepSyncBarrier.reqId === reqId) || (action && stepSyncBarrier.action === action)) {
      resetStepBarrier();
    }
  }

  function isStepBarrierBlocking() {
    if (!stepSyncBarrier.active) return false;
    const now = Date.now();
    const ageFromSent = now - (stepSyncBarrier.sentAt || now);
    const ageFromBeat = now - (stepSyncBarrier.lastBeatTs || stepSyncBarrier.sentAt || now);
    const isStep2 = stepSyncBarrier.action === 'RUN_STEP_2';
    const maxSilentWait = isStep2 ? 24000 : 10000;
    const maxTotalWait = isStep2 ? 85000 : 28000;
    if (ageFromBeat > maxSilentWait || ageFromSent > maxTotalWait) {
      resetStepBarrier();
      return false;
    }
    return true;
  }

  function getJobKey(job) {
    if (!job || !job.order) return '';
    return job.order.jobId || ((job.order.salesOrder || '') + '||' + (job.order.drCode || '') + '||' + (job.order.splitIndex || 1));
  }

  function normItmNum(raw) {
    const n = parseInt(String(raw || '').replace(/\\D+/g, ''), 10);
    return (Number.isNaN(n) || n <= 0) ? 0 : n;
  }

  function stripMatSuffix(raw) {
    const m = normMat(raw).replace(/\\*+$/g, '');
    if (!m) return '';
    const hit = m.match(/^([A-Z]*\\d{4,})(?:[-_]?[A-Z]+\\d*)?$/);
    return hit ? hit[1] : m;
  }

  function isMatMatch(planMatNorm, sapMatNorm) {
    const p = normMat(planMatNorm).replace(/\\*+$/g, '');
    const s = normMat(sapMatNorm).replace(/\\*+$/g, '');
    if (!p || !s) return false;
    if (p === s) return true;
    const pb = stripMatSuffix(p);
    const sb = stripMatSuffix(s);
    return Boolean(pb && sb && pb === sb);
  }

  function findPlanKeyForSapRow(row, allRows, selMap, activeKeys) {
    if (!row) return null;
    if (activeKeys.indexOf(row.matNorm) !== -1 && selMap[row.matNorm]) {
      return row.matNorm;
    }
    const rowClean = normMat(row.matNorm).replace(/\\*+$/g, '');
    const exactCleanKey = activeKeys.find((k) => selMap[k] && normMat(k).replace(/\\*+$/g, '') === rowClean);
    if (exactCleanKey) return exactCleanKey;

    const varKeys = activeKeys.filter((k) => selMap[k] && isMatMatch(k, row.matNorm));
    if (varKeys.length === 0) return null;

    const rowItmNum = normItmNum(row.itm);
    const isSubRow = /^9\\d{3,}/.test(String(row.itm || ''));
    if (varKeys.length > 1 && rowItmNum > 0) {
      const byItm = varKeys.find((k) => normItmNum(selMap[k].itm) === rowItmNum);
      if (byItm) return byItm;
    }
    const candidateKey = varKeys[0];
    // If SO contains BOTH exact SKU (FG500014) and suffix variant (FG500014N), keep exact and mark extra variant!
    if (!isSubRow && Array.isArray(allRows)) {
      const wantClean = normMat(candidateKey).replace(/\\*+$/g, '');
      const hasExactOnSo = allRows.some((x) => !/^9\\d{3,}/.test(String(x.itm || '')) && normMat(x.matNorm).replace(/\\*+$/g, '') === wantClean);
      if (hasExactOnSo && rowClean !== wantClean) {
        const wantNum = normItmNum(selMap[candidateKey].itm);
        if (!(wantNum > 0 && rowItmNum === wantNum)) return null;
      }
    }
    return candidateKey;
  }

  function matchSapRowsForPlan(rows, matNorm, planItm) {
    const cleanTarget = normMat(matNorm).replace(/\\*+$/g, '');
    const exactMat = rows.filter((r) => normMat(r.matNorm).replace(/\\*+$/g, '') === cleanTarget);
    const pool = exactMat.length > 0
      ? exactMat
      : rows.filter((r) => isMatMatch(matNorm, r.matNorm));
    const wantNum = normItmNum(planItm);
    if (pool.length > 1 && wantNum > 0) {
      const exactItm = pool.filter((r) => normItmNum(r.itm) === wantNum);
      if (exactItm.length > 0) {
        // When SAP Batch Structure is expanded (parent item 10 blank, 9000.. has 300/50), do not hide 9000.. behind blank parent 10!
        const exactHasPos = exactItm.some((r) => !Number.isNaN(r.delivQty) && r.delivQty > 0.001);
        if (!exactHasPos) {
          const batchSubs = pool.filter((r) => /^9\\d{3,}/.test(String(r.itm || '')) && !Number.isNaN(r.delivQty) && r.delivQty > 0.001);
          if (batchSubs.length > 0) return batchSubs;
        }
        return exactItm;
      }
    }
    return pool;
  }

  function computeSapEffectiveQty(sapRows, delivColVisible) {
    if (!Array.isArray(sapRows) || sapRows.length === 0) return { qty: 0, hasNumeric: false, isReliable: false, deduped: [] };
    const subRows = sapRows.filter((r) => isBatchSubRow(r) && !Number.isNaN(r.delivQty) && r.delivQty > 0.001);
    const rawPool = subRows.length > 0 ? subRows : sapRows.filter((r) => !isBatchSubRow(r));
    const usePool = rawPool.length > 0 ? rawPool : sapRows;

    // Deduplicate rows that represent the SAME SAP item across scroll hops (e.g. blank-itm vs itm 10!)
    const byItm = new Map();
    const blankRows = [];
    for (let i = 0; i < usePool.length; i++) {
      const r = usePool[i];
      if (!r) continue;
      const inum = normItmNum(r.itm);
      if (inum > 0) {
        const key = inum + '::' + normMat(r.matNorm).replace(/\\*+$/g, '');
        const prev = byItm.get(key);
        if (!prev || (Number.isNaN(prev.delivQty) && !Number.isNaN(r.delivQty))) {
          byItm.set(key, r);
        }
      } else {
        blankRows.push(r);
      }
    }
    const deduped = Array.from(byItm.values());
    // Only append blank-item rows if no numbered row already exists for that same material & qty
    for (let i = 0; i < blankRows.length; i++) {
      const br = blankRows[i];
      const brMat = normMat(br.matNorm).replace(/\\*+$/g, '');
      const hasNumberedSame = deduped.some((dr) => normMat(dr.matNorm).replace(/\\*+$/g, '') === brMat && (
        (!Number.isNaN(dr.delivQty) && !Number.isNaN(br.delivQty) && Math.abs(dr.delivQty - br.delivQty) < 0.001) ||
        (typeof dr.rowMidY === 'number' && typeof br.rowMidY === 'number' && Math.abs(dr.rowMidY - br.rowMidY) < 10)
      ));
      if (!hasNumberedSame) deduped.push(br);
    }

    let sum = 0;
    let hasNumeric = false;
    let allNumeric = deduped.length > 0;
    for (let i = 0; i < deduped.length; i++) {
      const r = deduped[i];
      if (!Number.isNaN(r.delivQty)) {
        sum += r.delivQty;
        hasNumeric = true;
      } else {
        allNumeric = false;
        if (!delivColVisible && !Number.isNaN(r.openQty)) {
          sum += r.openQty;
          hasNumeric = true;
        }
      }
    }
    return {
      qty: Math.round(sum * 1000) / 1000,
      hasNumeric,
      isReliable: Boolean(delivColVisible && hasNumeric && allNumeric && deduped.length > 0),
      deduped,
    };
  }

  function isRowExtraForActivePlan(row, allRows, selMap, activeKeys, opts) {
    if (!row || !row.matNorm) return false;
    if (!Array.isArray(activeKeys) || activeKeys.length === 0) return false;
    const isSharedSo = Boolean(opts && opts.sharedSo);
    const matchedKey = findPlanKeyForSapRow(row, allRows, selMap, activeKeys);
    if (!matchedKey) return true;
    const plan = selMap[matchedKey];
    if (!plan) return true;
    if (/^9\\d{3,}/.test(String(row.itm || ''))) return false;
    const refRows = (isSharedSo && opts && Array.isArray(opts.allScannedRows) && opts.allScannedRows.length > 0)
      ? opts.allScannedRows
      : allRows;
    const mainRows = refRows.filter((x) => !/^9\\d{3,}/.test(String(x.itm || '')));
    const sameMatRows = matchSapRowsForPlan(mainRows, matchedKey, 0);
    const wantNum = normItmNum(plan.itm);
    if (isSharedSo && wantNum === 0) return false;
    if (sameMatRows.length > 1 && wantNum > 0) {
      const hasExactMatch = sameMatRows.some((x) => normItmNum(x.itm) === wantNum);
      if (hasExactMatch && normItmNum(row.itm) !== wantNum) return true;
    }
    return false;
  }

  function isDc10Order(orderObj) {
    if (!orderObj) return false;
    const raw = String(orderObj.distChl || '').replace(/\\D+/g, '').replace(/^0+/, '');
    return raw === '10';
  }

  function isSharedSoInQueue(job) {
    if (!job || !job.order || !currentState.queue || !Array.isArray(currentState.queue.trucks)) return false;
    const wantSo = normSoKeyClient(job.order.salesOrder || '');
    if (!wantSo) return false;
    const parties = {};
    let partyCount = 0;
    const trucks = currentState.queue.trucks;
    for (let ti = 0; ti < trucks.length; ti++) {
      const tr = trucks[ti];
      const ords = (tr && Array.isArray(tr.orders)) ? tr.orders : [];
      for (let oi = 0; oi < ords.length; oi++) {
        const o = ords[oi];
        if (!o || normSoKeyClient(o.salesOrder || '') !== wantSo) continue;
        const pKey = String(o.drCode || '').trim().toUpperCase() + '||' + String(o.partyName || '').trim().toUpperCase().replace(/\\s+/g, ' ');
        if (!parties[pKey]) {
          parties[pKey] = true;
          partyCount += 1;
          if (partyCount >= 2) return true;
        }
      }
    }
    return false;
  }

  function isSkipEntryForJob(sk, demandId, salesOrder, drCode, jobId) {
    if (!sk) return false;
    const wantSo = normSoKeyClient(salesOrder || '');
    const xSo = normSoKeyClient(sk.salesOrder || '');
    if (!wantSo || !xSo || wantSo !== xSo) return false;
    const wantDid = String(demandId || '').trim().toUpperCase();
    const xDid = String(sk.demandId || '').trim().toUpperCase();
    if (wantDid && xDid && wantDid !== xDid) return false;
    const wantJobId = String(jobId || '').trim().toUpperCase();
    const xJobId = String(sk.jobId || '').trim().toUpperCase();
    if (wantJobId && xJobId) return wantJobId === xJobId;
    const wantDr = String(drCode || '').trim().toUpperCase();
    const xDr = String(sk.drCode || '').trim().toUpperCase();
    if (wantDr || xDr) return wantDr === xDr;
    return true;
  }

  const DEFAULT_DC10_SEP_PATS_CLIENT = ['FG500012', 'FG500001', 'FG500023', 'FG500039', 'FG500014N*'];

  function getDc10SepPatternsClient() {
    if (Array.isArray(currentState.dc10SeparateSkus) && currentState.dc10SeparateSkus.length > 0) {
      return currentState.dc10SeparateSkus;
    }
    const qPats = currentState.queue && Array.isArray(currentState.queue.dc10SeparateSkus) ? currentState.queue.dc10SeparateSkus : null;
    return (qPats && qPats.length > 0) ? qPats : DEFAULT_DC10_SEP_PATS_CLIENT;
  }

  function matchesSepRuleClient(matCode) {
    const raw = normMat(matCode);
    if (!raw) return false;
    const base = stripMatSuffix(raw);
    const pats = getDc10SepPatternsClient();
    for (let i = 0; i < pats.length; i++) {
      const p = String(pats[i] || '').trim().toUpperCase().replace(/\\s+/g, '');
      if (!p) continue;
      if (p.endsWith('*')) {
        const pref = p.replace(/\\*+$/g, '');
        const prefBase = stripMatSuffix(pref);
        if (pref && (raw.startsWith(pref) || base === pref || (prefBase && (raw === prefBase || base === prefBase)))) return true;
      } else {
        const pn = normMat(p);
        if (raw === pn || base === pn) return true;
      }
    }
    return false;
  }

  function getSplitAssignKey(ln, idx) {
    const mk = normMat(ln && ln.materialCode);
    const itm = normItmNum(ln && ln.itemNo);
    return mk + '||' + (itm > 0 ? itm : idx);
  }

  function buildSmartSoloPlusRestAssign(lines, n) {
    const assign = {};
    const soloSlots = Math.max(1, n - 1);
    let usedSolo = 0;
    const soloUsedIdx = {};
    // 1st pass: Nestle DC 10 rule-matched separate SKUs get OBD 1 .. OBD (n-1) solo
    lines.forEach((ln, idx) => {
      if (usedSolo < soloSlots && matchesSepRuleClient(ln.materialCode || ln.materialNorm)) {
        usedSolo += 1;
        soloUsedIdx[idx] = true;
        assign[getSplitAssignKey(ln, idx)] = usedSolo;
      }
    });
    // 2nd pass: fill remaining solo slots only if user explicitly chose a higher count
    lines.forEach((ln, idx) => {
      if (!soloUsedIdx[idx] && usedSolo < soloSlots) {
        usedSolo += 1;
        soloUsedIdx[idx] = true;
        assign[getSplitAssignKey(ln, idx)] = usedSolo;
      }
    });
    // 3rd pass: ALL remaining lines go into ONE combined OBD (OBD n)
    lines.forEach((ln, idx) => {
      if (!soloUsedIdx[idx]) {
        assign[getSplitAssignKey(ln, idx)] = n;
      }
    });
    return assign;
  }

  function computeAutoDc10SplitPlan(orderObj) {
    if (!orderObj || !isDc10Order(orderObj)) return null;
    if (orderObj.dc10ForceSingle === true) return null;
    if (Number(orderObj.splitTotal || 1) > 1) return null;
    const lines = Array.isArray(orderObj.lines) ? orderObj.lines : [];
    if (lines.length <= 1) return null;
    const separateBuckets = [];
    const sepCodes = [];
    const combinedOther = [];
    for (let i = 0; i < lines.length; i++) {
      const ln = lines[i];
      if (matchesSepRuleClient(ln.materialCode || ln.materialNorm)) {
        separateBuckets.push([ln]);
        sepCodes.push(String(ln.materialCode || ln.materialNorm || '').trim().toUpperCase());
      } else {
        combinedOther.push(ln);
      }
    }
    if (separateBuckets.length === 0) return null;
    const buckets = separateBuckets.slice();
    if (combinedOther.length > 0) buckets.push(combinedOther);
    if (buckets.length <= 1) return null;
    const summaryParts = sepCodes.map((c) => c + ' solo');
    if (combinedOther.length > 0) summaryParts.push(combinedOther.length + ' items 1 OBD');
    return {
      sepCodes,
      separateCount: separateBuckets.length,
      combinedCount: combinedOther.length,
      buckets,
      splitTotal: buckets.length,
      summary: summaryParts.join(' · '),
    };
  }

  function autoApplyNestleDc10RuleOnJob(job) {
    if (!job || !job.order || !currentState.queue || !Array.isArray(currentState.queue.trucks)) {
      return { applied: false };
    }
    const plan = computeAutoDc10SplitPlan(job.order);
    if (!plan) return { applied: false };
    const truck = currentState.queue.trucks[job.ti];
    if (!truck || !Array.isArray(truck.orders)) return { applied: false };
    const orderObj = job.order;
    const splitJobs = plan.buckets.map((bLines, idx) => {
      const totalQty = Math.round(bLines.reduce((s, l) => s + Number(l.qty || 0), 0) * 100) / 100;
      const partialLineCount = bLines.filter((l) => l.isPartial).length;
      const nums = bLines.map((l) => normItmNum(l.itemNo)).filter((n) => n > 0);
      const minItemNo = nums.length > 0 ? Math.min.apply(null, nums) : 0;
      const missingLine = orderObj.sapTotalLinesOnOrder > 0 && bLines.length < orderObj.sapTotalLinesOnOrder;
      return Object.assign({}, orderObj, {
        jobId: (orderObj.jobId || orderObj.salesOrder) + '__OBD' + (idx + 1) + 'OF' + plan.buckets.length,
        minItemNo,
        totalQty,
        partialLineCount,
        isPartialOrder: partialLineCount > 0 || missingLine || plan.buckets.length > 1,
        splitIndex: idx + 1,
        splitTotal: plan.buckets.length,
        splitConfirmed: true,
        lines: bLines,
      });
    });
    const nextOrders = truck.orders.slice();
    nextOrders.splice(job.oi, 1, ...splitJobs);
    const nextQueue = Object.assign({}, currentState.queue, {
      dc10SeparateSkus: getDc10SepPatternsClient(),
      trucks: currentState.queue.trucks.map((t, idx) => idx === job.ti ? Object.assign({}, t, { orders: nextOrders }) : t),
    });
    const jk = getJobKey(job);
    currentState.queue = nextQueue;
    delete dc10Draft[jk];
    lineSelections = {};
    activeSoLinesKey = '';
    lastCursorLocalTs = Date.now();
    send({ type: 'UPDATE_QUEUE_KEEP_CURSOR', payload: nextQueue, cursor: currentState.cursor, keepAutoRun: true });
    return { applied: true, splitTotal: plan.splitTotal, summary: plan.summary };
  }

  function isDc10PendingConfirm(job) {
    if (!job || !isDc10Order(job.order)) return false;
    if (job.order.splitConfirmed === false) return true;
    const jk = getJobKey(job);
    const draft = dc10Draft[jk];
    return Boolean(draft && Number(draft.count || 1) >= 2);
  }

  // Stable DOM References (NEVER destroyed on updates -> ZERO blinking!)
  let hudEl = null;
  let ui = null;

  function send(msg) {
    return new Promise((resolve) => {
      let done = false;
      const finish = (v) => {
        if (done) return;
        done = true;
        resolve(v);
      };
      const timer = setTimeout(() => finish(null), 7000);
      try {
        chrome.runtime.sendMessage(msg, (res) => {
          clearTimeout(timer);
          void chrome.runtime.lastError;
          finish(res);
        });
      } catch (e) {
        clearTimeout(timer);
        finish(null);
      }
    });
  }

  function getSpeedFactor() {
    const sp = currentState.speedProfile || 'sync';
    if (sp === 'turbo') return 0.68;
    if (sp === 'slow') return 1.45;
    return 0.92;
  }

  function getAutoTimings() {
    const sp = currentState.speedProfile || 'sync';
    if (sp === 'turbo') {
      return { tickMs: 95, ovwSettleMs: 65, hdrSettleMs: 55, pgiSettleMs: 210, pgiAckTimeoutMs: 15000, fireMissMs: 5000 };
    }
    if (sp === 'slow') {
      return { tickMs: 650, ovwSettleMs: 1100, hdrSettleMs: 800, pgiSettleMs: 1800, pgiAckTimeoutMs: 26000, fireMissMs: 10000 };
    }
    // Default ('sync'): Instant Barrier-Synced SAP Engine — advances right when SAP idle settles!
    return { tickMs: 120, ovwSettleMs: 90, hdrSettleMs: 75, pgiSettleMs: 260, pgiAckTimeoutMs: 22000, fireMissMs: 6500 };
  }

  function delay(ms) {
    const n = Number(ms) || 0;
    const scaled = n >= 90 ? Math.max(35, Math.round(n * getSpeedFactor())) : n;
    return new Promise((r) => setTimeout(r, scaled));
  }

  /* ---- ADAPTIVE SAP SPEED-SYNC ENGINE (FAST WHEN SAP IS FAST, WAITS WHEN SAP IS SLOW!) ---- */
  const SAP_BUSY_SEL = '#ur-loading, #ls-busy-indicator, #sapUiBusyIndicator, .urLoading, .lsBusyIndicator, .urBlockLayer, .lsBlockLayer, .urBL, .sapUiLocalBusyIndicator, .sapUiBusy, .sapMPageBusyIndicator, .sapMBusyDialog, .sapUiBlockLayer, .sapUiBLy, [data-sap-busy="true"], [role="progressbar"]';
  let lastHeartbeatTs = 0;

  function isSapBusy() {
    try {
      const body = document.body;
      const html = document.documentElement;
      if (body && (body.classList.contains('urBsy') || body.getAttribute('data-busy') === 'true')) return true;
      if (html && html.classList.contains('urBsy')) return true;
      if (body) {
        const bc = window.getComputedStyle(body).cursor;
        if (bc === 'wait' || bc === 'progress') return true;
      }
      if (html) {
        const hc = window.getComputedStyle(html).cursor;
        if (hc === 'wait' || hc === 'progress') return true;
      }
      const ignoreShellNonBlocking = IS_TOP && (Date.now() - (latestScreen.mainTs || 0) < 3200) && (Date.now() - (latestScreen.mainBusyTs || 0) >= 1400);
      const busyEls = document.querySelectorAll(SAP_BUSY_SEL);
      for (let i = 0; i < busyEls.length; i++) {
        const el = busyEls[i];
        if (!el || (hudEl && hudEl.contains(el))) continue;
        if (ignoreShellNonBlocking && el.getAttribute && el.getAttribute('role') === 'progressbar') continue;
        const r = el.getBoundingClientRect();
        if (r.width < 20 || r.height < 20) continue;
        const st = window.getComputedStyle(el);
        if (st.display === 'none' || st.visibility === 'hidden' || st.opacity === '0' || st.pointerEvents === 'none') continue;
        return true;
      }
      if (!ignoreShellNonBlocking) {
        const ariaBusy = document.querySelectorAll('[aria-busy="true"]');
        for (let i = 0; i < ariaBusy.length; i++) {
          const el = ariaBusy[i];
          if (!el || (hudEl && hudEl.contains(el))) continue;
          const r = el.getBoundingClientRect();
          if (r.width >= 80 && r.height >= 40) {
            const st = window.getComputedStyle(el);
            if (st.display !== 'none' && st.visibility !== 'hidden' && st.opacity !== '0') return true;
          }
        }
      }
    } catch (e) {}
    return false;
  }

  function emitStep2Beat(note, force) {
    const now = Date.now();
    if (!force && now - lastHeartbeatTs < 700) return;
    lastHeartbeatTs = now;
    try {
      postToTop('STEP2_HEARTBEAT', { note: note || '', busy: isSapBusy() });
    } catch (e) {}
  }

  async function waitForSapReady(maxMs, settleMs, beatNote) {
    const cap = typeof maxMs === 'number' ? maxMs : 20000;
    const settle = typeof settleMs === 'number' ? settleMs : 50;
    const start = Date.now();
    let idleSince = 0;
    while (Date.now() - start < cap) {
      try { autoAcceptSafeInfoDialog(); } catch (e) {}
      const busy = isSapBusy();
      if (busy) {
        idleSince = 0;
        if (beatNote) emitStep2Beat('[SAP Wait] ' + beatNote);
      } else {
        if (!idleSince) idleSince = Date.now();
        if (Date.now() - idleSince >= settle) return true;
      }
      await delay(30);
    }
    return false;
  }

  function normMat(code) {
    const raw = String(code || '').trim().toUpperCase().replace(/\\s+/g, '');
    if (!raw) return '';
    if (/^\\d+$/.test(raw)) return raw.replace(/^0+/, '') || '0';
    return raw;
  }

  function getCal() {
    return (currentState.calibration && currentState.calibration[HOST_KEY]) || {};
  }

  function isVisible(el) {
    if (!el || !el.getBoundingClientRect) return false;
    const rect = el.getBoundingClientRect();
    if (rect.width <= 0 || rect.height <= 0) return false;
    const st = window.getComputedStyle(el);
    return st.visibility !== 'hidden' && st.display !== 'none' && st.opacity !== '0';
  }

  function isEditableInput(inp) {
    if (!inp || !isVisible(inp)) return false;
    if (inp.disabled || inp.readOnly) return false;
    const type = (inp.getAttribute('type') || 'text').toLowerCase();
    return type !== 'hidden' && type !== 'checkbox' && type !== 'radio' && type !== 'button' && type !== 'submit';
  }

  function isForbiddenNavEl(el) {
    if (!el || (hudEl && hudEl.contains(el))) return false;
    try {
      const link = (el.tagName === 'A' || (el.getAttribute && el.getAttribute('role') === 'link'))
        ? el
        : (el.closest ? el.closest('a, [role="link"]') : null);
      const checkNode = link || el;
      const nid = String(checkNode.id || '');
      const lbl = getElLabel(checkNode);
      if (nid === 'backBtn' || /-backBtn$/i.test(nid) || /^(?:back|exit|cancel|ok|close|continue|yes|no)$/i.test(cleanHdrText(lbl))) {
        return false;
      }
      const href = String((checkNode.getAttribute && checkNode.getAttribute('href')) || '').trim();
      const target = String((checkNode.getAttribute && checkNode.getAttribute('target')) || '').toLowerCase();
      const cls = String(checkNode.className || '');
      const isRealHref = Boolean(href && !/^#|javascript:/i.test(href));
      if (target === '_blank' && (isRealHref || /sales\\s*order|va0[23]|vl0[23]n/i.test(lbl))) return true;
      if (/salesorder[-_]?(?:change|manage|display)|va0[23]|billingdocument|outbounddelivery[-_]?(?:display|change|manageoutput)/i.test(href)) return true;
      if (/change\\s*sales\\s*order|display\\s*sales\\s*order|manage\\s*sales\\s*order|\\bva0[23]\\b|\\bvl0[23]n\\b|related\\s*apps/i.test(lbl)) return true;
      if (link) {
        const lRole = String((link.getAttribute && link.getAttribute('role')) || '').toLowerCase();
        const lCt = String((link.getAttribute && link.getAttribute('ct')) || '').toUpperCase();
        const lLabel = cleanHdrText(getElLabel(link));
        const safeUiLink = lRole === 'button' || lRole === 'tab' || lRole === 'menuitem' || lCt === 'B' || lCt === 'TS' ||
          /^(?:save|post\\s*goods\\s*issue|delete|picking|batch\\s*split|header|custom|item\\s*overview|all\\s*items|main\\s*items|back|yes|no|cancel|ok|continue|edit|close)$/i.test(lLabel);
        const looksLikeDocNavLink = /^\\d{6,10}$/.test(lLabel) || (isRealHref && !/outbounddelivery[-_]?create|vl01n/i.test(href));
        if (!safeUiLink && (/sapMLnk|sapUiLnk|urLnk|lsLink/i.test(cls) || isRealHref) && looksLikeDocNavLink) {
          return true;
        }
      }
    } catch (e) {}
    return false;
  }

  document.addEventListener('click', (e) => {
    if (pickMode) return;
    if (!(currentState.autoRun && currentState.autoRun.running)) return;
    if (!e || !e.target || (hudEl && hudEl.contains(e.target))) return;
    if (isForbiddenNavEl(e.target)) {
      try {
        e.preventDefault();
        e.stopPropagation();
        if (e.stopImmediatePropagation) e.stopImmediatePropagation();
      } catch (err) {}
    }
  }, true);

  function closestClickable(el) {
    if (!el || !el.closest) return el;
    const pref = el.closest('[ct="B"], [role="button"], [role="tab"], button, [class*="lsButton"], [class*="urBtn"]');
    if (pref) return pref;
    const anc = el.closest('a, [role="link"]');
    if (anc && !isForbiddenNavEl(anc)) return anc;
    return el;
  }

  function sapClick(el) {
    if (!el || isForbiddenNavEl(el)) return;
    const target = closestClickable(el);
    if (!target || isForbiddenNavEl(target)) return;
    try { target.focus(); } catch (e) {}
    const rect = target.getBoundingClientRect();
    const cx = rect.left + rect.width / 2;
    const cy = rect.top + rect.height / 2;
    const opts = { bubbles: true, cancelable: true, view: window, clientX: cx, clientY: cy, button: 0, buttons: 1 };
    try {
      target.dispatchEvent(new PointerEvent('pointerdown', opts));
      target.dispatchEvent(new MouseEvent('mousedown', opts));
      target.dispatchEvent(new PointerEvent('pointerup', Object.assign({}, opts, { buttons: 0 })));
      target.dispatchEvent(new MouseEvent('mouseup', Object.assign({}, opts, { buttons: 0 })));
    } catch (e) {}
    try { target.click(); } catch (e) {}
  }

  function sapClickPoint(cx, cy) {
    if (typeof cx !== 'number' || typeof cy !== 'number' || Number.isNaN(cx) || Number.isNaN(cy)) return null;
    if (cx < 0 || cy < 0 || cx > (window.innerWidth || 9999) || cy > (window.innerHeight || 9999)) return null;
    let hit = null;
    try { hit = document.elementFromPoint(cx, cy); } catch (e) {}
    if (!hit || (hudEl && hudEl.contains(hit)) || isForbiddenNavEl(hit)) return null;
    const opts = { bubbles: true, cancelable: true, view: window, clientX: cx, clientY: cy, button: 0, buttons: 1 };
    try { if (hit.focus) hit.focus(); } catch (e) {}
    try {
      hit.dispatchEvent(new PointerEvent('pointerdown', opts));
      hit.dispatchEvent(new MouseEvent('mousedown', opts));
      hit.dispatchEvent(new PointerEvent('pointerup', Object.assign({}, opts, { buttons: 0 })));
      hit.dispatchEvent(new MouseEvent('mouseup', Object.assign({}, opts, { buttons: 0 })));
    } catch (e) {}
    try { if (hit.click) hit.click(); } catch (e) {}
    const wrap = closestClickable(hit);
    if (wrap && wrap !== hit && !(hudEl && hudEl.contains(wrap)) && !isForbiddenNavEl(wrap)) {
      try {
        wrap.dispatchEvent(new MouseEvent('mousedown', opts));
        wrap.dispatchEvent(new MouseEvent('mouseup', Object.assign({}, opts, { buttons: 0 })));
      } catch (e) {}
      try { if (wrap.click) wrap.click(); } catch (e) {}
    }
    return hit;
  }

  function buildUniqueSelector(el) {
    if (!el || !el.tagName) return '';
    if (el.id) return '#' + CSS.escape(el.id);
    const nameAttr = el.getAttribute('name');
    if (nameAttr) return el.tagName.toLowerCase() + '[name="' + nameAttr.replace(/"/g, '') + '"]';
    if (el.getAttribute('title')) {
      return el.tagName.toLowerCase() + '[title="' + el.getAttribute('title').replace(/"/g, '') + '"]';
    }
    const parts = [];
    let cur = el;
    while (cur && cur.nodeType === 1 && parts.length < 5) {
      let seg = cur.tagName.toLowerCase();
      if (cur.id) { seg = '#' + CSS.escape(cur.id); parts.unshift(seg); break; }
      const sibs = cur.parentElement ? Array.from(cur.parentElement.children).filter((c) => c.tagName === cur.tagName) : [];
      if (sibs.length > 1) seg += ':nth-of-type(' + (sibs.indexOf(cur) + 1) + ')';
      parts.unshift(seg);
      cur = cur.parentElement;
    }
    return parts.join(' > ');
  }

  function getCalEl(calKey) {
    const cal = getCal();
    if (!cal[calKey]) return null;
    try {
      const hit = document.querySelector(cal[calKey]);
      if (hit && isVisible(hit)) return hit;
    } catch (e) {}
    return null;
  }

  function getElLabel(el) {
    if (!el) return '';
    const parts = [
      el.getAttribute ? (el.getAttribute('title') || '') : '',
      el.getAttribute ? (el.getAttribute('aria-label') || '') : '',
      el.getAttribute ? (el.getAttribute('alt') || '') : '',
      el.getAttribute ? (el.getAttribute('value') || '') : '',
      (el.textContent || ''),
    ];
    if (el.querySelectorAll) {
      const nested = el.querySelectorAll('img, span, bdi, svg, [title], [aria-label], [alt]');
      for (let i = 0; i < nested.length && i < 6; i++) {
        const c = nested[i];
        if (c.getAttribute) {
          const t = c.getAttribute('title'); if (t) parts.push(t);
          const al = c.getAttribute('aria-label'); if (al) parts.push(al);
          const alt = c.getAttribute('alt'); if (alt) parts.push(alt);
        }
      }
    }
    return parts.join(' ').replace(/\\s+/g, ' ').trim();
  }

  /* ---- LIGHTWEIGHT NARROW FINDERS (NO querySelectorAll('*') -> ZERO FREEZE!) ---- */
  function findInputRightOfLabel(labelPatterns, rejectPatterns) {
    const labelNodes = document.querySelectorAll('label, span, td, th, div, bdi');
    for (let p = 0; p < labelPatterns.length; p++) {
      const pat = labelPatterns[p];
      for (let i = 0; i < labelNodes.length; i++) {
        const lbl = labelNodes[i];
        if (hudEl && hudEl.contains(lbl)) continue;
        if (lbl.children.length > 3) continue;
        if (!isVisible(lbl)) continue;
        const txt = (lbl.textContent || '').replace(/\\u00a0/g, ' ').replace(/\\s+/g, ' ').trim();
        if (!txt || txt.length > 36) continue;
        if (rejectPatterns && rejectPatterns.some((rp) => rp.test(txt))) continue;
        if (!pat.test(txt)) continue;

        const forId = lbl.getAttribute('for');
        if (forId) {
          const byFor = document.getElementById(forId);
          if (byFor && isEditableInput(byFor)) return byFor;
        }

        const cell = lbl.closest('td, th') || lbl;
        let sib = cell.nextElementSibling;
        for (let hops = 0; hops < 4 && sib; hops++) {
          const inp = sib.tagName === 'INPUT' ? sib : (sib.querySelector ? sib.querySelector('input') : null);
          if (inp && isEditableInput(inp)) return inp;
          sib = sib.nextElementSibling;
        }

        const lRect = lbl.getBoundingClientRect();
        const lMidY = lRect.top + lRect.height / 2;
        const allInputs = document.querySelectorAll('input');
        let best = null;
        let bestDist = Infinity;
        for (let k = 0; k < allInputs.length; k++) {
          const inp = allInputs[k];
          if (!isEditableInput(inp)) continue;
          const iRect = inp.getBoundingClientRect();
          if (Math.abs((iRect.top + iRect.height / 2) - lMidY) > 22) continue;
          const dx = iRect.left - lRect.right;
          if (dx < -4 || dx > 340) continue;
          if (dx < bestDist) { bestDist = dx; best = inp; }
        }
        if (best) return best;
      }
    }
    return null;
  }

  function findSoField() {
    const cal = getCalEl('soField');
    if (cal) return cal;

    const inputs = document.querySelectorAll('input');
    for (let i = 0; i < inputs.length; i++) {
      const inp = inputs[i];
      if (!isEditableInput(inp)) continue;
      if (hudEl && hudEl.contains(inp)) continue;
      const meta = [
        inp.getAttribute('aria-label') || '',
        inp.getAttribute('title') || '',
        inp.getAttribute('name') || '',
        inp.getAttribute('id') || '',
      ].join(' ');
      if (/lv50c.*vbeln|sales\\s*order|\\border\\b/i.test(meta) && !/shipping|date|type|from|to\\s*item/i.test(meta)) {
        return inp;
      }
    }
    return findInputRightOfLabel(
      [/^order\\s*:\\*?$/i, /^order\\s*\\*?$/i, /^sales\\s*order\\s*:?\\*?$/i],
      [/from|to\\s*item|type|date|reference|shipping/i]
    );
  }

  function findVehicleOutField() {
    const cal = getCalEl('vehicleField');
    if (cal) return cal;

    const inputs = document.querySelectorAll('input');
    for (let i = 0; i < inputs.length; i++) {
      const inp = inputs[i];
      if (!isEditableInput(inp)) continue;
      if (hudEl && hudEl.contains(inp)) continue;
      const meta = [
        inp.getAttribute('aria-label') || '',
        inp.getAttribute('title') || '',
        inp.getAttribute('name') || '',
        inp.getAttribute('id') || '',
      ].join(' ');
      if (/veh.*out|vehicle\\s*no\\.?\\s*out|actual\\s*vehicle/i.test(meta) && !/veh.*in\\b|incoming/i.test(meta)) {
        return inp;
      }
    }
    return findInputRightOfLabel(
      [/vehicle\\s*no\\.?\\s*out\\s*:?\\*?$/i, /veh\\.?\\s*no\\.?\\s*out/i, /actual\\s*vehicle/i],
      [/\\bin\\b/i, /incoming/i, /date/i, /bill/i, /challan/i, /driver/i, /gate/i, /gr\\//i, /mge/i, /mrn/i, /slip/i]
    );
  }

  const DRIVER_CONTACT_REJECT_RE = /actual\\s*vehicle|vehicle\\s*no|\\bveh\\b|security|supervisor|remarks|exchange|gate\\s*entry|gr\\/|mge|mrn|unloading\\s*slip|bill\\s*no|challan|driver\\s*name|\\bin\\b|incoming|date|time/i;

  function getNearestLeftLabelText(inp) {
    if (!inp || !isVisible(inp)) return '';
    const iRect = inp.getBoundingClientRect();
    const iMidY = iRect.top + iRect.height / 2;
    const nodes = document.querySelectorAll('label, span, td, th, div, bdi');
    let bestTxt = '';
    let bestDist = Infinity;
    for (let i = 0; i < nodes.length; i++) {
      const n = nodes[i];
      if (!n || (hudEl && hudEl.contains(n)) || n.contains(inp) || n.children.length > 2) continue;
      if (!isVisible(n)) continue;
      const txt = (n.textContent || '').replace(/\\u00a0/g, ' ').replace(/\\s+/g, ' ').trim();
      if (!txt || txt.length > 40 || !/[a-z]{2,}/i.test(txt)) continue;
      const r = n.getBoundingClientRect();
      if (Math.abs((r.top + r.height / 2) - iMidY) > 18) continue;
      const dx = iRect.left - r.right;
      if (dx < -6 || dx > 190) continue;
      if (dx < bestDist) {
        bestDist = dx;
        bestTxt = txt;
      }
    }
    return bestTxt;
  }

  function getInputFullLabelMeta(inp) {
    if (!inp) return '';
    const parts = [
      inp.getAttribute ? (inp.getAttribute('aria-label') || '') : '',
      inp.getAttribute ? (inp.getAttribute('title') || '') : '',
      inp.getAttribute ? (inp.getAttribute('name') || '') : '',
      inp.getAttribute ? (inp.getAttribute('id') || '') : '',
    ];
    try {
      const labelledBy = inp.getAttribute ? (inp.getAttribute('aria-labelledby') || '') : '';
      if (labelledBy) {
        labelledBy.split(/\\s+/).forEach((lid) => {
          const ln = lid ? document.getElementById(lid) : null;
          if (ln && ln.textContent) parts.push(ln.textContent);
        });
      }
      if (inp.id) {
        const forLbl = document.querySelector('label[for="' + CSS.escape(inp.id) + '"]');
        if (forLbl && forLbl.textContent) parts.push(forLbl.textContent);
      }
    } catch (e) {}
    return parts.join(' ').replace(/\\u00a0/g, ' ').replace(/\\s+/g, ' ').trim();
  }

  function isDriverContactCandidateInvalid(inp) {
    if (!inp || !isEditableInput(inp)) return true;
    const meta = getInputFullLabelMeta(inp);
    const leftLbl = getNearestLeftLabelText(inp);
    if (leftLbl && DRIVER_CONTACT_REJECT_RE.test(leftLbl)) return true;
    if (meta && /actual\\s*vehicle|vehicle\\s*no|security|supervisor|remarks|driver\\s*name|bill\\s*no|challan|gate\\s*entry|unloading\\s*slip|mrn|mge|gr\\//i.test(meta)) return true;
    if (leftLbl && /\\bin\\b|incoming/i.test(leftLbl) && !/\\bout\\b/i.test(leftLbl)) return true;
    if (meta && /contact.*\\bin\\b|mob.*\\bin\\b|incoming/i.test(meta) && !/out/i.test(meta)) return true;
    return false;
  }

  function hasInterveningLabelBetween(leftRect, rightRect, midY) {
    const nodes = document.querySelectorAll('label, span, td, th, div, bdi');
    for (let i = 0; i < nodes.length; i++) {
      const n = nodes[i];
      if (!n || (hudEl && hudEl.contains(n)) || n.children.length > 2) continue;
      if (!isVisible(n)) continue;
      const txt = (n.textContent || '').replace(/\\u00a0/g, ' ').replace(/\\s+/g, ' ').trim();
      if (!txt || txt.length < 3 || txt.length > 40 || !/[a-z]{3,}/i.test(txt)) continue;
      const r = n.getBoundingClientRect();
      if (Math.abs((r.top + r.height / 2) - midY) > 16) continue;
      if (r.left >= leftRect.right - 2 && r.right <= rightRect.left + 4) return true;
    }
    return false;
  }

  function findDriverContactOutField() {
    const cal = getCalEl('driverContactField');
    if (cal && !isDriverContactCandidateInvalid(cal)) return cal;

    const inputs = document.querySelectorAll('input');
    for (let i = 0; i < inputs.length; i++) {
      const inp = inputs[i];
      if (!isEditableInput(inp)) continue;
      if (hudEl && hudEl.contains(inp)) continue;
      const meta = getInputFullLabelMeta(inp);
      if (/driver.*contact.*out|contact.*no\\.?\\s*out|driver.*mob.*out/i.test(meta) && !isDriverContactCandidateInvalid(inp)) {
        return inp;
      }
    }

    const labelPatterns = [/^driver\\s*contact\\s*no\\.?\\s*out\\s*:?\\*?$/i, /^contact\\s*no\\.?\\s*out\\s*:?\\*?$/i];
    const labelNodes = document.querySelectorAll('label, span, td, th, div, bdi');
    for (let p = 0; p < labelPatterns.length; p++) {
      const pat = labelPatterns[p];
      for (let i = 0; i < labelNodes.length; i++) {
        const lbl = labelNodes[i];
        if (hudEl && hudEl.contains(lbl)) continue;
        if (lbl.children.length > 3) continue;
        if (!isVisible(lbl)) continue;
        const txt = (lbl.textContent || '').replace(/\\u00a0/g, ' ').replace(/\\s+/g, ' ').trim();
        if (!txt || txt.length > 36) continue;
        if (DRIVER_CONTACT_REJECT_RE.test(txt)) continue;
        if (!pat.test(txt)) continue;

        const forId = lbl.getAttribute('for');
        if (forId) {
          const byFor = document.getElementById(forId);
          if (byFor && !isDriverContactCandidateInvalid(byFor)) return byFor;
        }

        const cell = lbl.closest('td, th') || lbl;
        let sib = cell.nextElementSibling;
        for (let hops = 0; hops < 2 && sib; hops++) {
          const inp = sib.tagName === 'INPUT' ? sib : (sib.querySelector ? sib.querySelector('input') : null);
          if (inp && isEditableInput(inp)) {
            if (!isDriverContactCandidateInvalid(inp)) return inp;
            break;
          }
          const sibTxt = (sib.textContent || '').replace(/\\u00a0/g, ' ').replace(/\\s+/g, ' ').trim();
          if (sibTxt && /[a-z]{3,}/i.test(sibTxt)) break;
          sib = sib.nextElementSibling;
        }

        const lRect = lbl.getBoundingClientRect();
        const lMidY = lRect.top + lRect.height / 2;
        let best = null;
        let bestDist = Infinity;
        for (let k = 0; k < inputs.length; k++) {
          const inp = inputs[k];
          if (!isEditableInput(inp) || (hudEl && hudEl.contains(inp))) continue;
          const iRect = inp.getBoundingClientRect();
          if (Math.abs((iRect.top + iRect.height / 2) - lMidY) > 18) continue;
          const dx = iRect.left - lRect.right;
          if (dx < -4 || dx > 160) continue;
          if (hasInterveningLabelBetween(lRect, iRect, lMidY)) continue;
          if (isDriverContactCandidateInvalid(inp)) continue;
          if (dx < bestDist) { bestDist = dx; best = inp; }
        }
        if (best) return best;
      }
    }
    return null;
  }

  const SAP_BTN_SEL = 'button, a, div[role="button"], span[role="button"], td[role="button"], [ct="B"], [class*="lsButton"], [class*="urBtn"], input[type="button"], input[type="submit"], span.lsButton--content';

  function findSaveObdButton() {
    const calSave = getCalEl('saveBtn');
    if (calSave) {
      const target = closestClickable(calSave);
      if (target && !isButtonDisabled(target) && !target.closest('[role="dialog"], [role="alertdialog"], .lsPopup, .urPW, .urMbox')) {
        return target;
      }
    }
    const candidates = [];
    const btns = document.querySelectorAll(SAP_BTN_SEL);
    for (let i = 0; i < btns.length; i++) {
      const raw = btns[i];
      if (!raw || (hudEl && hudEl.contains(raw)) || isForbiddenNavEl(raw)) continue;
      if (raw.closest && raw.closest('[role="dialog"], [role="alertdialog"], .lsPopup, .urPW, .urMbox, [ct="PW"], [ct="MBOX"], #shell-header, #shell-hdr, .sapUshellShellHead')) continue;
      const el = closestClickable(raw);
      if (!el || (hudEl && hudEl.contains(el)) || isForbiddenNavEl(el) || !isVisible(el) || isButtonDisabled(el)) continue;
      const visText = cleanHdrText(el.textContent || '');
      const lbl = cleanHdrText(getElLabel(el));
      if (!lbl || lbl.length > 48) continue;
      if (/layout|variant|do\\s*not\\s*save|don'?t\\s*save|without\\s*sav|post\\s*goods\\s*issue/i.test(lbl)) continue;
      if (/^save(?:\\s*\\(ctrl\\+s\\))?$/i.test(visText) || /^save(?:\\s*\\(ctrl\\+s\\))?$/i.test(lbl)) {
        const r = el.getBoundingClientRect();
        let score = 100;
        if (/^save$/i.test(visText)) score += 60;
        if (r.top >= 250) score += 40;
        if (r.top >= window.innerHeight - 90) score += 30;
        candidates.push({ el, score });
      }
    }
    const spans = document.querySelectorAll('span, bdi, a, button');
    for (let i = 0; i < spans.length; i++) {
      const raw = spans[i];
      if (!raw || (hudEl && hudEl.contains(raw)) || raw.children.length > 2 || isForbiddenNavEl(raw)) continue;
      if (raw.closest && raw.closest('[role="dialog"], [role="alertdialog"], .lsPopup, .urPW, .urMbox, [ct="PW"], [ct="MBOX"]')) continue;
      const txt = cleanHdrText(raw.textContent || '');
      if (/^save(?:\\s*\\(ctrl\\+s\\))?$/i.test(txt)) {
        const el = closestClickable(raw);
        if (el && !(hudEl && hudEl.contains(el)) && !isForbiddenNavEl(el) && isVisible(el) && !isButtonDisabled(el) && !candidates.some((c) => c.el === el)) {
          const r = el.getBoundingClientRect();
          candidates.push({ el, score: 80 + (r.top >= 250 ? 30 : 0) });
        }
      }
    }
    candidates.sort((a, b) => b.score - a.score);
    return candidates.length > 0 ? candidates[0].el : null;
  }

  function findPgiButton() {
    const cal = getCalEl('pgiBtn');
    if (cal && !isForbiddenNavEl(cal)) return closestClickable(cal);

    const btns = document.querySelectorAll(SAP_BTN_SEL);
    for (let i = 0; i < btns.length; i++) {
      const el = btns[i];
      if (hudEl && hudEl.contains(el)) continue;
      if (!isVisible(el) || isForbiddenNavEl(el)) continue;
      const t = getElLabel(el);
      if (t.length <= 80 && /post\\s*goods\\s*issue/i.test(t)) return closestClickable(el);
    }
    // Lightweight fallback: short <b>/<span>/<bdi> matching exact "Post Goods Issue"
    const spans = document.querySelectorAll('span, bdi, a, button');
    for (let i = 0; i < spans.length; i++) {
      const el = spans[i];
      if (hudEl && hudEl.contains(el)) continue;
      if (el.children.length > 2) continue;
      if (!isVisible(el) || isForbiddenNavEl(el)) continue;
      const txt = (el.textContent || '').replace(/\\s+/g, ' ').trim();
      if (/^post\\s*goods\\s*issue$/i.test(txt)) return closestClickable(el);
    }
    return null;
  }

  function findHeaderButton() {
    const cal = getCalEl('headerBtn');
    if (cal && !isForbiddenNavEl(cal)) return closestClickable(cal);

    const btns = document.querySelectorAll(SAP_BTN_SEL);
    for (let i = 0; i < btns.length; i++) {
      const el = btns[i];
      if (hudEl && hudEl.contains(el)) continue;
      if (!isVisible(el) || isForbiddenNavEl(el)) continue;
      const t = getElLabel(el);
      if (t.length <= 60 && /display\\s*header|header\\s*details|goto.*header|\\bheader\\b/i.test(t) && !/item|overview|status/i.test(t)) {
        return closestClickable(el);
      }
    }

    // Exact SAP WebGUI toolbar fallback: 2nd icon from left before [Post Goods Issue] = Header (hat icon)
    const pgi = findPgiButton();
    if (pgi) {
      const pRect = pgi.getBoundingClientRect();
      const pMidY = pRect.top + pRect.height / 2;
      const seen = [];
      const rowIcons = [];
      for (let i = 0; i < btns.length; i++) {
        const b = closestClickable(btns[i]);
        if (!b || b === pgi || seen.indexOf(b) !== -1) continue;
        if (hudEl && hudEl.contains(b)) continue;
        if (!isVisible(b) || isButtonDisabled(b) || isForbiddenNavEl(b)) continue;
        const bId = String(b.id || '');
        const bLbl = cleanHdrText(getElLabel(b));
        if (bId === 'backBtn' || /-backBtn$/i.test(bId) || /\\b(back|exit|cancel|navigate\\s*back|delete|remove|log\\s*off|sign\\s*out|save|post\\s*goods\\s*issue|print|home)\\b/i.test(bLbl)) continue;
        seen.push(b);
        const r = b.getBoundingClientRect();
        if (Math.abs((r.top + r.height / 2) - pMidY) <= 18 && r.right <= pRect.left + 2 && r.width >= 16 && r.width <= 54) {
          rowIcons.push(b);
        }
      }
      rowIcons.sort((a, b) => a.getBoundingClientRect().left - b.getBoundingClientRect().left);
      if (rowIcons.length >= 2) return rowIcons[1];
    }
    return null;
  }

  function findCustomTab() {
    const cal = getCalEl('customTab');
    if (cal) return closestClickable(cal);

    const tabs = document.querySelectorAll('div[role="tab"], span[role="tab"], td[role="tab"], a[role="tab"], [ct="TS"], [class*="lsTabStrip"]');
    for (let i = 0; i < tabs.length; i++) {
      const el = tabs[i];
      if (!isVisible(el)) continue;
      const t = (el.textContent || '').replace(/\\s+/g, ' ').trim();
      if (/^custom(\\s*data|\\s*tab|\\s*fields)?$/i.test(t) || /^additional\\s*data/i.test(t) || /vehicle\\s*details/i.test(t)) {
        return closestClickable(el);
      }
    }
    return null;
  }

  function isSapSessionExpiredScreen() {
    try {
      const pw = document.querySelector('input[type="password"]');
      if (pw && isVisible(pw)) return true;
      const dlgs = document.querySelectorAll('[role="dialog"], [role="alertdialog"], .sapMMessageBox, .sapMDialog, .urMbox');
      for (let i = 0; i < dlgs.length; i++) {
        const d = dlgs[i];
        if (!d || (hudEl && hudEl.contains(d)) || !isVisible(d)) continue;
        const t = cleanHdrText(d.textContent || '');
        if (/session\\s*(has\\s*)?(timed\\s*out|expired)|please\\s*log\\s*on|log\\s*on\\s*to\\s*sap|session\\s*ended|system\\s*log\\s*off/i.test(t)) {
          return true;
        }
      }
      const bodyTxt = (document.body && document.body.innerText) ? document.body.innerText.slice(0, 1200) : '';
      if (/session\\s*(has\\s*)?(timed\\s*out|expired)|log\\s*on\\s*with\\s*user/i.test(bodyTxt) && !findSoField() && !findPgiButton() && !detectItemTable()) {
        return true;
      }
    } catch (e) {}
    return false;
  }

  function isForbiddenVa02Page() {
    try {
      const h = String(window.location.href || '');
      const t = String(document.title || '');
      let shellTitle = '';
      try {
        const sh = document.querySelector('#shellAppTitle, .sapUshellAppTitleText, [id*="shellAppTitle"]');
        if (sh) shellTitle = String(sh.textContent || '');
      } catch (e2) {}
      if (/OutboundDelivery[-_]?create|\\bVL01N\\b/i.test(h) && !/Change\\s*Sales\\s*Order|Display\\s*Sales\\s*Order/i.test(shellTitle)) {
        return false;
      }
      if (/SalesOrder[-_]?(?:change|manage|display)|\\bVA0[23]\\b|ChangeSalesOrder/i.test(h)) return true;
      if (/Change\\s*Sales\\s*Order|Display\\s*Sales\\s*Order/i.test(t)) return true;
      if (/Change\\s*Sales\\s*Order|Display\\s*Sales\\s*Order/i.test(shellTitle)) return true;
    } catch (e) {}
    return false;
  }

  function detectLocalScreen() {
    if (isForbiddenVa02Page()) return 'FORBIDDEN_VA02';
    if (findVehicleOutField()) return 'HEADER';
    const so = findSoField();
    const pgi = findPgiButton() || findSaveObdButton();
    if (so && !pgi) return 'INITIAL';
    if (pgi) {
      if (findCustomTab()) return 'HEADER_TAB';
      return 'OVERVIEW';
    }
    if (detectItemTable()) return 'OVERVIEW';
    if (isSapSessionExpiredScreen()) return 'SESSION_EXPIRED';
    return 'UNKNOWN';
  }

  function setSapInputValue(el, value, pressEnter) {
    el.focus();
    try { el.select(); } catch (e) {}
    const proto = el.tagName === 'TEXTAREA' ? HTMLTextAreaElement.prototype : HTMLInputElement.prototype;
    const setter = Object.getOwnPropertyDescriptor(proto, 'value');
    const setRaw = (v) => {
      if (setter && setter.set) setter.set.call(el, String(v));
      else el.value = String(v);
    };
    setRaw('');
    el.dispatchEvent(new Event('input', { bubbles: true }));
    setRaw(value);
    el.dispatchEvent(new Event('input', { bubbles: true }));
    el.dispatchEvent(new Event('change', { bubbles: true }));
    if (pressEnter) {
      const opts = { key: 'Enter', code: 'Enter', keyCode: 13, which: 13, bubbles: true, cancelable: true };
      el.dispatchEvent(new KeyboardEvent('keydown', opts));
      el.dispatchEvent(new KeyboardEvent('keypress', opts));
      el.dispatchEvent(new KeyboardEvent('keyup', opts));
    } else {
      el.dispatchEvent(new Event('blur', { bubbles: true }));
    }
  }

  function flashEl(el, color) {
    if (!el) return;
    el.style.outline = '2px solid ' + (color || '#059669');
    el.style.backgroundColor = color === '#d97706' ? '#fef3c7' : color === '#1d4ed8' ? '#dbeafe' : '#d1fae5';
  }

  function getActiveJob() {
    const q = currentState.queue;
    if (!q || !Array.isArray(q.trucks) || q.trucks.length === 0) return null;
    const ti = Math.max(0, Math.min(currentState.cursor.truckIdx || 0, q.trucks.length - 1));
    const truck = q.trucks[ti];
    if (!truck || !Array.isArray(truck.orders) || truck.orders.length === 0) return null;
    const oi = Math.max(0, Math.min(currentState.cursor.orderIdx || 0, truck.orders.length - 1));
    return { truck, order: truck.orders[oi], ti, oi };
  }

  function setStatus(msg) {
    if (msg === lastStatusMsg) return;
    lastStatusMsg = msg;
    if (IS_TOP && ui && ui.statusBar) {
      ui.statusBar.textContent = msg;
    }
  }

  function findFromItemField() {
    const inputs = document.querySelectorAll('input');
    for (let i = 0; i < inputs.length; i++) {
      const inp = inputs[i];
      if (!isEditableInput(inp) || (hudEl && hudEl.contains(inp))) continue;
      const meta = [
        inp.getAttribute('aria-label') || '',
        inp.getAttribute('title') || '',
        inp.getAttribute('name') || '',
        inp.getAttribute('id') || '',
      ].join(' ');
      if (/from\\s*item|posnr.*from|abpos/i.test(meta)) return inp;
      const lblId = inp.getAttribute('aria-labelledby');
      if (lblId) {
        const refEl = document.getElementById(lblId.split(/\\s+/)[0]);
        if (refEl && /from\\s*item/i.test(refEl.textContent || '')) return inp;
      }
    }
    const byLabel = findInputRightOfLabel([/^from\\s*item\\s*:?\\*?$/i], [/to\\s*item|order|date|shipping|type/i]);
    if (byLabel) return byLabel;

    // Geometric fallback on VL01N initial screen: From Item sits directly below Order:*!
    const soField = findSoField();
    if (soField) {
      const sRect = soField.getBoundingClientRect();
      let best = null;
      let bestTop = Infinity;
      for (let i = 0; i < inputs.length; i++) {
        const inp = inputs[i];
        if (inp === soField || !isEditableInput(inp) || (hudEl && hudEl.contains(inp))) continue;
        const meta = (inp.getAttribute('aria-label') || '') + ' ' + (inp.getAttribute('title') || '') + ' ' + (inp.getAttribute('id') || '');
        if (/to\\s*item|delivery\\s*type|shipping|date/i.test(meta)) continue;
        const r = inp.getBoundingClientRect();
        if (Math.abs(r.left - sRect.left) <= 28 && r.top >= sRect.bottom - 2 && r.top <= sRect.bottom + 48 && r.width <= sRect.width + 20) {
          if (r.top < bestTop) { bestTop = r.top; best = inp; }
        }
      }
      if (best) return best;
    }
    return null;
  }

  function getMinDemandItemNo(job) {
    if (!job || !job.order || !Array.isArray(job.order.lines)) return 0;
    const nums = job.order.lines
      .map((ln) => parseInt(String(ln.itemNo || '').replace(/\\D+/g, ''), 10))
      .filter((n) => !Number.isNaN(n) && n > 0);
    if (nums.length > 0) return Math.min.apply(null, nums);
    return Number(job.order.minItemNo || 0) || 0;
  }

  function getSafeSharedSoItemBounds(job) {
    if (!job || !job.order || !Array.isArray(job.order.lines) || job.order.lines.length === 0) return null;
    if (!isSharedSoInQueue(job)) return null;
    const nums = [];
    for (let i = 0; i < job.order.lines.length; i++) {
      const n = parseInt(String(job.order.lines[i].itemNo || '').replace(/\\D+/g, ''), 10);
      if (Number.isNaN(n) || n <= 0) return null;
      nums.push(n);
    }
    const minItm = Math.min.apply(null, nums);
    const maxItm = Math.max.apply(null, nums);
    const wantSo = normSoKeyClient(job.order.salesOrder || '');
    const wantParty = String(job.order.drCode || '').trim().toUpperCase() + '||' + String(job.order.partyName || '').trim().toUpperCase().replace(/\\s+/g, ' ');
    const trucks = (currentState.queue && Array.isArray(currentState.queue.trucks)) ? currentState.queue.trucks : [];
    for (let ti = 0; ti < trucks.length; ti++) {
      const ords = (trucks[ti] && Array.isArray(trucks[ti].orders)) ? trucks[ti].orders : [];
      for (let oi = 0; oi < ords.length; oi++) {
        const o = ords[oi];
        if (!o || normSoKeyClient(o.salesOrder || '') !== wantSo) continue;
        const pKey = String(o.drCode || '').trim().toUpperCase() + '||' + String(o.partyName || '').trim().toUpperCase().replace(/\\s+/g, ' ');
        if (pKey === wantParty) continue;
        const oLines = Array.isArray(o.lines) ? o.lines : [];
        for (let li = 0; li < oLines.length; li++) {
          const on = parseInt(String(oLines[li].itemNo || '').replace(/\\D+/g, ''), 10);
          if (!Number.isNaN(on) && on > 0 && on >= minItm && on <= maxItm) {
            return null;
          }
        }
      }
    }
    return { minItm, maxItm };
  }

  function findToItemField() {
    const inputs = document.querySelectorAll('input');
    for (let i = 0; i < inputs.length; i++) {
      const inp = inputs[i];
      if (!isEditableInput(inp) || (hudEl && hudEl.contains(inp))) continue;
      const meta = [
        inp.getAttribute('aria-label') || '',
        inp.getAttribute('title') || '',
        inp.getAttribute('name') || '',
        inp.getAttribute('id') || '',
      ].join(' ');
      if (/to\\s*item|posnr.*to|bispos/i.test(meta)) return inp;
      const lblId = inp.getAttribute('aria-labelledby');
      if (lblId) {
        const refEl = document.getElementById(lblId.split(/\\s+/)[0]);
        if (refEl && /^to\\s*item/i.test((refEl.textContent || '').trim())) return inp;
      }
    }
    return findInputRightOfLabel([/^to\\s*item\\s*:?\\*?$/i], [/from\\s*item|order|date|shipping|type/i]);
  }

  function normPartyCode(raw) {
    const s = String(raw || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
    if (!s) return '';
    const drHit = s.match(/DR0*(\\d{3,})/);
    if (drHit && drHit[1]) return 'DR' + drHit[1];
    return s;
  }

  function readAnyValueRightOfLabel(labelPatterns) {
    const isJunkSepText = (t) => !t || /^[:\\*\\s\\u00a0\\-–—\\.\\/\\|\\(\\)\\[\\]]+$/.test(t);
    const labelNodes = document.querySelectorAll('label, span, td, th, div, bdi');
    for (let p = 0; p < labelPatterns.length; p++) {
      const pat = labelPatterns[p];
      for (let i = 0; i < labelNodes.length; i++) {
        const lbl = labelNodes[i];
        if (hudEl && hudEl.contains(lbl)) continue;
        if (lbl.children.length > 3 || !isVisible(lbl)) continue;
        const txt = (lbl.textContent || '').replace(/\\u00a0/g, ' ').replace(/\\s+/g, ' ').trim();
        if (!txt || txt.length > 36 || !pat.test(txt)) continue;

        const forId = lbl.getAttribute('for');
        if (forId) {
          const byFor = document.getElementById(forId);
          if (byFor && isVisible(byFor)) {
            const v = String(byFor.value !== undefined ? byFor.value : (byFor.textContent || '')).replace(/\\u00a0/g, ' ').trim();
            if (!isJunkSepText(v)) return v;
          }
        }
        const cell = lbl.closest('td, th') || lbl;
        let sib = cell.nextElementSibling;
        for (let hops = 0; hops < 6 && sib; hops++) {
          const inp = sib.tagName === 'INPUT' ? sib : (sib.querySelector ? sib.querySelector('input') : null);
          if (inp && isVisible(inp)) {
            const iv = String(inp.value || '').replace(/\\u00a0/g, ' ').trim();
            if (!isJunkSepText(iv)) return iv;
          }
          const stxt = (sib.textContent || '').replace(/\\u00a0/g, ' ').replace(/\\s+/g, ' ').trim();
          if (!isJunkSepText(stxt) && stxt.length <= 48) return stxt;
          sib = sib.nextElementSibling;
        }
        const lRect = lbl.getBoundingClientRect();
        const lMidY = lRect.top + lRect.height / 2;
        const allInputs = document.querySelectorAll('input');
        let bestVal = '';
        let bestDist = Infinity;
        for (let k = 0; k < allInputs.length; k++) {
          const inp = allInputs[k];
          if ((hudEl && hudEl.contains(inp)) || !isVisible(inp)) continue;
          const v = String(inp.value || '').replace(/\\u00a0/g, ' ').trim();
          if (isJunkSepText(v)) continue;
          const iRect = inp.getBoundingClientRect();
          if (Math.abs((iRect.top + iRect.height / 2) - lMidY) > 24) continue;
          const dx = iRect.left - lRect.right;
          if (dx < -4 || dx > 380) continue;
          if (dx < bestDist) { bestDist = dx; bestVal = v; }
        }
        if (bestVal) return bestVal;
        // Fallback: text spans/bdi directly right of the label on same row (read-only WebGUI fields)
        const textCands = document.querySelectorAll('span, bdi, div');
        let bestTxt = '';
        let bestTxtDist = Infinity;
        for (let k = 0; k < textCands.length; k++) {
          const tc = textCands[k];
          if ((hudEl && hudEl.contains(tc)) || tc.children.length > 0 || !isVisible(tc)) continue;
          const tv = (tc.textContent || '').replace(/\\u00a0/g, ' ').replace(/\\s+/g, ' ').trim();
          if (isJunkSepText(tv) || tv.length > 48) continue;
          const tRect = tc.getBoundingClientRect();
          if (Math.abs((tRect.top + tRect.height / 2) - lMidY) > 18) continue;
          const dx = tRect.left - lRect.right;
          if (dx < 2 || dx > 340) continue;
          if (dx < bestTxtDist) { bestTxtDist = dx; bestTxt = tv; }
        }
        if (bestTxt) return bestTxt;
      }
    }
    return '';
  }

  function detectOpenOrderIdentity() {
    const rawShipTo = readAnyValueRightOfLabel([/^ship[\\s\\-]*to\\s*party\\s*:?\\*?$/i, /^ship[\\s\\-]*to\\s*:?\\*?$/i]);
    const drMatch = String(rawShipTo || '').toUpperCase().match(/\\b(DR\\d{3,8})\\b/);
    const shipToCode = drMatch ? drMatch[1] : (rawShipTo ? rawShipTo.split(/[\\s\\/\\-]+/)[0].toUpperCase().replace(/[^A-Z0-9]/g, '') : '');
    const rawSo = readAnyValueRightOfLabel([
      /^(?:sales\\s*order|order|ref(?:erence)?\\s*doc(?:ument)?|preceding\\s*doc(?:ument)?)\\s*:?\\*?$/i,
    ]);
    let salesOrder = '';
    const soHit = String(rawSo || '').toUpperCase().match(/\\b(PNL\\d{6,10}|[A-Z]{2,4}\\d{6,10})\\b/);
    if (soHit && soHit[1] && !/^8\\d{7,9}$/.test(soHit[1])) {
      salesOrder = soHit[1];
    }
    if (!shipToCode && !salesOrder) return null;
    return {
      shipToCode: shipToCode && shipToCode.length >= 4 && shipToCode.length <= 14 ? shipToCode : '',
      salesOrder,
    };
  }

  function checkOpenOrderMatchesJob(openId, job) {
    if (!openId || !job || !job.order) return { status: 'UNKNOWN', reason: '', openLabel: '' };
    const openSoNorm = normSoKeyClient(openId.salesOrder || '');
    const jobSoNorm = normSoKeyClient(job.order.salesOrder || '');
    const openDrNorm = normPartyCode(openId.shipToCode || '');
    const jobDrNorm = normPartyCode(job.order.drCode || '');
    const openLabel = [openId.salesOrder || '', openId.shipToCode || ''].filter(Boolean).join(' / ');

    if (openSoNorm && jobSoNorm && openSoNorm !== jobSoNorm) {
      return {
        status: 'MISMATCH',
        openLabel,
        reason: 'SAP par SO ' + openId.salesOrder + (openId.shipToCode ? ' (' + openId.shipToCode + ')' : '') + ' khula hai, queue me SO ' + job.order.salesOrder + (job.order.drCode ? ' (' + job.order.drCode + ')' : '') + ' hai.',
      };
    }
    if (openDrNorm && jobDrNorm && /^DR\\d+/.test(openDrNorm) && /^DR\\d+/.test(jobDrNorm) && openDrNorm !== jobDrNorm) {
      return {
        status: 'MISMATCH',
        openLabel,
        reason: 'SAP par party ' + openId.shipToCode + ' khuli hai, queue me SO ' + job.order.salesOrder + ' (' + job.order.drCode + ') hai.',
      };
    }
    if ((openSoNorm && jobSoNorm && openSoNorm === jobSoNorm) || (openDrNorm && jobDrNorm && openDrNorm === jobDrNorm)) {
      return { status: 'MATCH', openLabel, reason: '' };
    }
    return { status: 'UNKNOWN', openLabel, reason: '' };
  }

  function findQueueMatchNoteForOpenId(openId) {
    if (!openId || !currentState.queue || !Array.isArray(currentState.queue.trucks)) return '';
    const openSoNorm = normSoKeyClient(openId.salesOrder || '');
    const openDrNorm = normPartyCode(openId.shipToCode || '');
    for (let ti = 0; ti < currentState.queue.trucks.length; ti++) {
      const ords = currentState.queue.trucks[ti].orders || [];
      for (let oi = 0; oi < ords.length; oi++) {
        const o = ords[oi];
        if (!o) continue;
        if (openSoNorm && normSoKeyClient(o.salesOrder) === openSoNorm) {
          return ' (Queue me ' + o.salesOrder + ' #' + (oi + 1) + '/' + ords.length + ' par hai)';
        }
        if (!openSoNorm && openDrNorm && /^DR\\d+/.test(openDrNorm) && normPartyCode(o.drCode) === openDrNorm) {
          return ' (Queue me ' + o.salesOrder + ' / ' + o.drCode + ' #' + (oi + 1) + '/' + ords.length + ' par hai)';
        }
      }
    }
    return '';
  }

  /* ---- STEP ACTIONS ---- */
  async function runStep1PasteSo() {
    const job = getActiveJob();
    if (!job) return { ok: false, msg: 'No active SO in queue.' };
    const jk = getJobKey(job);
    if (currentState.autoRun && currentState.autoRun.running && jk && punchedJobsThisRun[jk]) {
      return { ok: false, alreadyPunched: true, msg: 'Duplicate Guard: SO ' + job.order.salesOrder + ' already punched in this run!' };
    }
    const soField = findSoField();
    if (!soField) return { ok: false, msg: 'Order:* field not visible.' };

    lastCapturedObd = '';
    lastVerifiedVehJobKey = '';
    readyForNewObdCapture = true;
    const isSplitJob = Boolean(job.order && Number(job.order.splitTotal || 1) > 1);
    const minItm = getMinDemandItemNo(job);
    const fromField = findFromItemField();
    const toField = findToItemField();
    flashEl(soField, '#1d4ed8');

    // Always clear To Item if SAP left a sticky upper bound
    if (toField && String(toField.value || '').trim()) {
      setSapInputValue(toField, '', false);
      await delay(45);
    }

    // CRITICAL v7.8 FIX: For Multi-OBD split slices (e.g. DC-10 3 OBDs on same SO), NEVER set From Item!
    // Otherwise a sticky From Item (e.g. 30 from OBD 2/3) silently hides earlier items (e.g. #10 FG500015 on OBD 3/3)!
    if (isSplitJob) {
      if (fromField && String(fromField.value || '').trim()) {
        setSapInputValue(fromField, '', false);
        await delay(60);
        if (String(fromField.value || '').trim()) {
          setSapInputValue(fromField, '', false);
          await delay(60);
        }
      }
      setSapInputValue(soField, job.order.salesOrder, false);
      await delay(45);
      if (normSoKeyClient(soField.value) !== normSoKeyClient(job.order.salesOrder)) {
        setSapInputValue(soField, job.order.salesOrder, false);
        await delay(55);
      }
      if (normSoKeyClient(soField.value) !== normSoKeyClient(job.order.salesOrder)) {
        return { ok: false, msg: 'Order field SO verify fail (' + soField.value + ' != ' + job.order.salesOrder + ')' };
      }
      setSapInputValue(soField, job.order.salesOrder, true);
      return { ok: true, msg: 'SO ' + job.order.salesOrder + ' (OBD ' + (job.order.splitIndex || 1) + '/' + job.order.splitTotal + ' · Full SO Load) + Enter!' };
    }

    const sharedBounds = getSafeSharedSoItemBounds(job);
    if (sharedBounds && fromField && toField) {
      flashEl(fromField, '#1d4ed8');
      setSapInputValue(fromField, String(sharedBounds.minItm), false);
      await delay(60);
      flashEl(toField, '#1d4ed8');
      setSapInputValue(toField, String(sharedBounds.maxItm), false);
      await delay(60);
    } else if (fromField && minItm > 10) {
      flashEl(fromField, '#1d4ed8');
      setSapInputValue(fromField, String(minItm), false);
      await delay(70);
    } else if (fromField && String(fromField.value || '').trim()) {
      setSapInputValue(fromField, '', false);
      await delay(55);
      if (String(fromField.value || '').trim()) {
        setSapInputValue(fromField, '', false);
        await delay(55);
      }
    }
    setSapInputValue(soField, job.order.salesOrder, false);
    await delay(45);
    if (normSoKeyClient(soField.value) !== normSoKeyClient(job.order.salesOrder)) {
      setSapInputValue(soField, job.order.salesOrder, false);
      await delay(55);
    }
    if (normSoKeyClient(soField.value) !== normSoKeyClient(job.order.salesOrder)) {
      return { ok: false, msg: 'Order field SO verify fail (' + soField.value + ' != ' + job.order.salesOrder + ')' };
    }
    setSapInputValue(soField, job.order.salesOrder, true);
    return {
      ok: true,
      msg: 'SO ' + job.order.salesOrder + (sharedBounds ? ' (Items ' + sharedBounds.minItm + '-' + sharedBounds.maxItm + ')' : (minItm > 10 ? ' + From Item ' + minItm : ' pasted')) + ' + Enter!',
    };
  }

  function isDateOrTimeText(str) {
    const t = String(str || '').replace(/\\u00a0/g, ' ').trim();
    if (!t) return false;
    return /^\\d{1,2}[\\.\\/\\-]\\d{1,2}[\\.\\/\\-]\\d{2,4}$/.test(t) ||
           /^\\d{4}[\\.\\/\\-]\\d{1,2}[\\.\\/\\-]\\d{1,2}$/.test(t) ||
           /^\\d{1,2}:\\d{2}(:\\d{2})?/.test(t);
  }

  function parseSapQty(str) {
    const clean = String(str || '').replace(/\\u00a0/g, ' ').replace(/,/g, '').trim();
    if (!clean) return NaN;
    if (isDateOrTimeText(clean)) return NaN;
    if (/\\d{1,2}\\.\\d{1,2}\\.\\d{2,4}/.test(clean)) return NaN;
    if (/^-?\\d+(?:\\.\\d{1,3})?(?:\\s*(?:BAG|BAGS|KG|KGS|EA|PC|PCS|MT|BOX|NOS|SET|LTR|UN|TO))?$/i.test(clean)) {
      const m = clean.match(/-?\\d+(?:\\.\\d{1,3})?/);
      return m ? Number(m[0]) : NaN;
    }
    return NaN;
  }

  function isInvalidMatAnchor(el, raw, toolbarY, extraMode) {
    if (!raw || raw.length < 4 || raw.length > 20) return true;
    if (/^(MATERIAL|BATCH|BATCHSPLIT|MAINITEMS|ALLITEMS|ITEM|ITM|POS|DESCRIPTION|ITCA|OPENQTY|OPENQUANTITY|DELIV\\.?QTY|DELIVERYQUANTITY|PICKEDQTY|POSTGOODSISSUE|ITEMOVERVIEW|PICKING|LOADING|SHIPMENT|STATUSOVERVIEW|DELETE|DELETEITEMS|CANCEL|SAVE|HEADER|YES|NO|STAGDATE|VOLUME|WEIGHT|VALUE|INDIVIDUAL|TOTAL)$/.test(raw)) {
      return true;
    }
    if (isDateOrTimeText(raw)) return true;
    if (el && el.closest && el.closest('button, [role="button"], [role="tab"], [ct="B"], [class*="lsButton"], [class*="urBtn"], [role="dialog"], [role="alertdialog"], .lsPopup, .urPW, .urMbox')) {
      return true;
    }
    if (toolbarY && el && el.getBoundingClientRect) {
      const r = el.getBoundingClientRect();
      if ((r.top + r.height / 2) >= toolbarY - 6) return true;
    }
    if (extraMode !== 'batch') {
      // Every real SAP Material SKU (e.g. FG500015, 1000234) contains at least one digit!
      if (!/\\d/.test(raw)) return true;
    }
    return false;
  }

  function getBottomToolbarY() {
    const btns = document.querySelectorAll(SAP_BTN_SEL);
    let minY = 0;
    for (let i = 0; i < btns.length; i++) {
      const b = btns[i];
      if (hudEl && hudEl.contains(b)) continue;
      if (!isVisible(b)) continue;
      const t = cleanHdrText(b.textContent);
      if (/^(batch\\s*split|main\\s*items|all\\s*items)$/i.test(t)) {
        const y = b.getBoundingClientRect().top;
        if (y > 160 && (!minY || y < minY)) minY = y;
      }
    }
    return minY;
  }

  function scrollAllItemsTableLeft() {
    let scrolled = false;
    const scrollers = document.querySelectorAll('div, [role="grid"], [class*="urST"], [class*="lsTbl"]');
    for (let i = 0; i < scrollers.length; i++) {
      const s = scrollers[i];
      if (hudEl && hudEl.contains(s)) continue;
      if (s.scrollWidth > s.clientWidth + 10 && s.scrollLeft > 0) {
        s.scrollLeft = 0;
        try { s.dispatchEvent(new Event('scroll', { bubbles: true })); } catch (e) {}
        scrolled = true;
      }
    }
    return scrolled;
  }

  function getCellDisplayText(cell) {
    if (!cell) return '';
    if ((cell.tagName === 'INPUT' || cell.tagName === 'TEXTAREA') && typeof cell.value === 'string') {
      return cell.value.replace(/\\u00a0/g, ' ').trim();
    }
    const inp = cell.querySelector ? cell.querySelector('input, textarea') : null;
    if (inp && typeof inp.value === 'string' && inp.value.trim()) {
      return inp.value.replace(/\\u00a0/g, ' ').trim();
    }
    return (cell.textContent || '').replace(/\\u00a0/g, ' ').replace(/\\s+/g, ' ').trim();
  }

  function getItemNoCellText(cell) {
    const raw = getCellDisplayText(cell);
    if (raw && !/(?:\\.{2,}|…)$/.test(raw)) return raw;
    if (cell && cell.getAttribute) {
      const attrs = [cell.getAttribute('title'), cell.getAttribute('aria-label')];
      for (let i = 0; i < attrs.length; i++) {
        const a = String(attrs[i] || '').replace(/\\u00a0/g, ' ').trim();
        const m = a.match(/\\b(9\\d{3,}|\\d{1,6})\\b/);
        if (m) return m[1];
      }
      const child = cell.querySelector ? cell.querySelector('[title], [aria-label]') : null;
      if (child && child.getAttribute) {
        const ca = String(child.getAttribute('title') || child.getAttribute('aria-label') || '').trim();
        const m2 = ca.match(/\\b(9\\d{3,}|\\d{1,6})\\b/);
        if (m2) return m2[1];
      }
    }
    return raw;
  }

  function isBatchSubRow(rr) {
    if (!rr) return false;
    const itm = String(rr.itm || '').trim();
    return /^9\\d{2,}/.test(itm);
  }

  /* ---- HARD SAFETY GUARD: NEVER TYPE QTY INTO PLANNED GI, DATE, HEADER, OR MATERIAL BOX ---- */
  function isForbiddenQtyInput(inp, qtyRect) {
    if (!inp || !isEditableInput(inp)) return true;
    if (hudEl && hudEl.contains(inp)) return true;
    const val = String(inp.value || '').trim();
    if (/^\\d{1,2}\\.\\d{1,2}\\.\\d{4}$/.test(val)) return true;
    if (/^\\d{1,2}:\\d{2}/.test(val)) return true;
    // HARD GUARD: Never type qty into a Unit of Measure (Un / SU / UOM) box like "BAG", "KG", "EA", "PC"!
    if (/^(?:BAG|BAGS|KG|KGS|GM|G|L|LTR|EA|PC|PCS|MT|TO|TON|NO|NOS|BOX|CTN|PKT|CS|SET|EA1)$/i.test(val)) {
      return true;
    }
    const meta = [
      inp.getAttribute('id') || '',
      inp.getAttribute('name') || '',
      inp.getAttribute('title') || '',
      inp.getAttribute('aria-label') || '',
    ].join(' ');
    if (/wadat|bldat|lfdat|budat|vbeln|matnr|kunnr|btgew|anzpk|ntgew|lgort|charg|bwtar|posnr|gewei|meins|vrkme|uom\\b|sales\\s*unit|weight\\s*unit|unit\\s*of\\s*meas|\\bunit\\b|planned\\s*gi|actual\\s*gi|document\\s*date|total\\s*weight|packages|ship-?to|outbound\\s*deliv|selection\\s*date|shipping\\s*point|material\\b|val\\.?\\s*type/i.test(meta)) {
      return true;
    }
    if (/\\bbatch(?:\\s*(?:no|number|code|id))?\\b/i.test(meta) && !/qty|quant|split|deliv|lfimg|pikmg/i.test(meta)) {
      return true;
    }
    if (qtyRect) {
      const r = inp.getBoundingClientRect();
      const cx = r.left + r.width / 2;
      // Strict left boundary so adjacent "Un" (unit) column to the left of Picked Qty is NEVER hit!
      if (cx < qtyRect.left - 3 || cx > qtyRect.right + 44) return true;
    }
    return false;
  }

  /* ---- STRICT SAP WEBGUI "ALL ITEMS" GRID DETECTOR (HANDLES READ-ONLY LIGHTSPEED CELLS!) ---- */
  function findRowCheckbox(tr, chkCol) {
    const cbs = tr.querySelectorAll('input[type="checkbox"], [role="checkbox"], [ct="CB"], [ct="CBOX"], [class*="lsCheckBox"], [class*="urCBox"]');
    for (let i = 0; i < cbs.length; i++) {
      if (isVisible(cbs[i])) return cbs[i];
    }
    const tds = Array.from(tr.children).filter((c) => c.tagName === 'TD' || c.tagName === 'TH');
    if (chkCol >= 0 && tds[chkCol]) {
      const cell = tds[chkCol];
      return cell.querySelector('input, [role="checkbox"], span, div, img') || cell;
    }
    return null;
  }

  function isRowChecked(cb, rowTr) {
    const trEl = rowTr || (cb && cb.closest ? cb.closest('tr, [role="row"]') : null);
    if (cb) {
      if (cb.tagName === 'INPUT' && cb.type === 'checkbox') return Boolean(cb.checked);
      const ac = cb.getAttribute ? cb.getAttribute('aria-checked') : null;
      if (ac === 'true') return true;
      if (ac === 'false') return false;
      const as = cb.getAttribute ? cb.getAttribute('aria-selected') : null;
      if (as === 'true') return true;
      const inner = cb.querySelector ? cb.querySelector('input[type="checkbox"], [aria-checked], [aria-selected]') : null;
      if (inner) {
        if (inner.tagName === 'INPUT') return Boolean(inner.checked);
        const iac = inner.getAttribute('aria-checked');
        if (iac === 'true') return true;
        if (iac === 'false') return false;
        if (inner.getAttribute('aria-selected') === 'true') return true;
      }
      const img = cb.tagName === 'IMG' ? cb : (cb.querySelector ? cb.querySelector('img') : null);
      if (img) {
        const imeta = [img.getAttribute('alt') || '', img.getAttribute('title') || '', img.getAttribute('src') || '', String(img.className || '')].join(' ');
        if (/\\bchecked\\b|selected|tick|mark/i.test(imeta) && !/unchecked|notselected|deselect/i.test(imeta)) return true;
      }
      const cls = String(cb.className || '');
      if (/checked|selected|urCBoxSel|lsCheckBox--checked|\\bon\\b/i.test(cls) && !/unchecked|notselected|\\boff\\b/i.test(cls)) {
        return true;
      }
      const hostTd = cb.closest ? cb.closest('td, th, [role="rowheader"]') : null;
      if (hostTd) {
        if (hostTd.getAttribute('aria-selected') === 'true' || hostTd.getAttribute('aria-checked') === 'true') return true;
      }
    }
    if (trEl) {
      if (trEl.getAttribute && (trEl.getAttribute('aria-selected') === 'true' || trEl.getAttribute('aria-checked') === 'true')) {
        return true;
      }
      const trCls = String(trEl.className || '');
      if (/urST5Sel|urSTSelRow|lsTblRow--selected|\\bselected\\b/i.test(trCls) && !/unselected|notselected/i.test(trCls)) {
        return true;
      }
    }
    return false;
  }

  function cleanHdrText(str) {
    return String(str || '').replace(/[\\u00a0\\u200b\\u2191\\u2193\\u25b2\\u25bc]/g, ' ').replace(/\\s+/g, ' ').trim();
  }

  /* ---- GEOMETRIC SAP WEBGUI GRID DETECTOR (WORKS ON ALL LIGHTSPEED/URST/ARIA/SPLIT TABLES!) ---- */
  function detectGridGeometric(primaryRe, qtyRe, extraMode) {
    const candidates = document.querySelectorAll('th, td, [role="columnheader"], [role="gridcell"], span, div, bdi, b, label, a');
    const primaries = [];
    const qtys = [];

    for (let i = 0; i < candidates.length; i++) {
      const el = candidates[i];
      if (hudEl && hudEl.contains(el)) continue;
      if (el.children.length > 4) continue;
      if (!isVisible(el)) continue;
      const txt = cleanHdrText(el.textContent);
      if (!txt || txt.length > 28) continue;
      if (primaryRe.test(txt)) {
        const r = el.getBoundingClientRect();
        if (r.height > 0 && r.height < 60 && r.width >= 14) primaries.push({ el, txt, r, midY: r.top + r.height / 2 });
      } else if (qtyRe.test(txt)) {
        const r = el.getBoundingClientRect();
        if (r.height > 0 && r.height < 60 && r.width >= 14) qtys.push({ el, txt, r, midY: r.top + r.height / 2 });
      }
    }

    // Pair primary header (Material / Batch) and qty header (Deliv. Qty / Delivery Quantity / Picked Qty) on the SAME Y-band
    let bestPair = null;
    if (extraMode === 'batch') {
      let bestBatchScore = -Infinity;
      for (let p = 0; p < primaries.length; p++) {
        const ph = primaries[p];
        for (let q = 0; q < qtys.length; q++) {
          const qh = qtys[q];
          if (Math.abs(ph.midY - qh.midY) > 24) continue;
          if (qh.r.left <= ph.r.left + 8) continue;
          let sc = 0;
          if (ph.el.closest && ph.el.closest('th, [role="columnheader"]')) sc += 80;
          if (qh.el.closest && qh.el.closest('th, [role="columnheader"]')) sc += 80;
          if (ph.el.closest && ph.el.closest('tr, [role="row"]') && ph.el.closest('tr, [role="row"]') === (qh.el.closest && qh.el.closest('tr, [role="row"]'))) sc += 60;
          if (ph.r.top >= 150) sc += 25;
          sc -= Math.min(40, ph.r.width * 0.15);
          if (!bestPair || sc > bestBatchScore) {
            bestBatchScore = sc;
            bestPair = { ph, qh };
          }
        }
      }
    } else {
      for (let p = 0; p < primaries.length; p++) {
        const ph = primaries[p];
        for (let q = 0; q < qtys.length; q++) {
          const qh = qtys[q];
          if (Math.abs(ph.midY - qh.midY) > 24) continue;
          if (qh.r.left <= ph.r.left + 8) continue;
          if (!bestPair || ph.r.width < bestPair.ph.r.width) {
            bestPair = { ph, qh };
          }
        }
      }
    }
    if (!bestPair) return null;

    const headerMidY = (bestPair.ph.midY + bestPair.qh.midY) / 2;
    const headerBottom = Math.max(bestPair.ph.r.bottom, bestPair.qh.r.bottom);
    const headerLeft = Math.min(bestPair.ph.r.left, bestPair.qh.r.left) - 260;

    // Collect sibling header X-bands (Itm/Item, Open Qty, Deliv. Qty, Un/SU, Batch, B... Batch Split icon col) on same Y-band
    let itmRect = null, openQtyRect = null, delivRect = null, delivEl = null, bSplitRect = null, bSplitEl = null, unitLeftRect = null, batchColRect = null;
    const siblingHdrRects = [];
    for (let i = 0; i < candidates.length; i++) {
      const el = candidates[i];
      if (hudEl && hudEl.contains(el)) continue;
      if (el.children.length > 4) continue;
      if (!isVisible(el)) continue;
      const r = el.getBoundingClientRect();
      if (Math.abs((r.top + r.height / 2) - headerMidY) > 24) continue;
      const txt = cleanHdrText(el.textContent);
      if (txt && txt.length <= 28 && r.width >= 12 && r.width < 320) {
        siblingHdrRects.push(r);
      }
      const lbl = getElLabel(el);
      if (!txt || txt.length > 28) {
        if (!bSplitRect && r.width >= 14 && r.width < 90 && /batch\\s*split|batch\\s*struct|expand.*batch/i.test(lbl) && r.left > bestPair.qh.r.right) {
          bSplitRect = r;
          bSplitEl = el;
        }
        continue;
      }
      if (/^(itm|item|pos)\\.?$/i.test(txt) && (!itmRect || r.width < itmRect.width)) itmRect = r;
      else if (/open\\s*q/i.test(txt) && (!openQtyRect || r.width < openQtyRect.width)) openQtyRect = r;
      else if (/^(deliv\\.?\\s*q|delivery\\s*q|dlv\\.?\\s*qty|lfimg)/i.test(txt) && (!delivRect || r.width < delivRect.width)) {
        delivRect = r;
        delivEl = el;
      }
      else if (/^(un|su|uom|unit)$/i.test(txt) && r.right <= bestPair.qh.r.left + 8 && (!unitLeftRect || r.right > unitLeftRect.right)) {
        unitLeftRect = r;
      } else if (/^batch$/i.test(txt) && (!batchColRect || r.width < batchColRect.width)) {
        batchColRect = r;
      } else if (
        !/^batch$/i.test(txt) &&
        (/^(?:b(?:\\.{1,3}|…)|batch\\s*sp(?:lit)?\\.?|b\\.?sp\\.?)$/i.test(txt) ||
         (/^b$/i.test(txt) && /batch\\s*split|\\bsplit\\b/i.test(lbl)) ||
         (/batch\\s*split|batch\\s*struct/i.test(lbl) && r.left > bestPair.qh.r.right)) &&
        r.width < 110 &&
        (!bSplitRect || r.width < bSplitRect.width)
      ) {
        bSplitRect = r;
        bSplitEl = el;
      }
    }

    function getNextHeaderLeft(rect) {
      if (!rect) return 0;
      let minLeft = 0;
      for (let i = 0; i < siblingHdrRects.length; i++) {
        const sr = siblingHdrRects[i];
        if (sr.left > rect.right - 2 && (!minLeft || sr.left < minLeft)) {
          minLeft = sr.left;
        }
      }
      return minLeft;
    }

    function widenToCell(rect, elHint, rightFallback, clampLeft, clampRight) {
      if (!rect) return null;
      let res = rect;
      if (elHint && elHint.closest) {
        const td = elHint.closest('th, td, [role="columnheader"]');
        if (td && isVisible(td)) {
          const tr = td.getBoundingClientRect();
          if (tr.width >= rect.width && tr.width < 420) res = tr;
        }
      }
      if (res === rect && rightFallback && rightFallback > rect.right + 10) {
        res = { left: rect.left - 2, right: rightFallback, top: rect.top, bottom: rect.bottom, width: rightFallback - rect.left + 2, height: rect.height };
      }
      if (typeof clampLeft === 'number' && res.left < clampLeft) {
        res = { left: clampLeft, right: res.right, top: res.top, bottom: res.bottom, width: Math.max(8, res.right - clampLeft), height: res.height };
      }
      if (typeof clampRight === 'number' && clampRight > res.left + 10 && res.right > clampRight) {
        res = { left: res.left, right: clampRight, top: res.top, bottom: res.bottom, width: Math.max(8, clampRight - res.left), height: res.height };
      }
      return res;
    }
    const matBand = widenToCell(bestPair.ph.r, bestPair.ph.el, bestPair.qh.r.left - 6);
    const qtyClampLeft = unitLeftRect ? (unitLeftRect.right + 2) : (bestPair.qh.r.left - 2);
    const nextAfterQty = getNextHeaderLeft(bestPair.qh.r);
    const qtyClampRight = nextAfterQty ? (nextAfterQty - 2) : (bestPair.qh.r.right + 44);
    const qtyBand = widenToCell(bestPair.qh.r, bestPair.qh.el, qtyClampRight, qtyClampLeft, qtyClampRight);

    // Find data row anchors below headerBottom inside the primary column X-band!
    const toolbarY = getBottomToolbarY();
    const anchors = [];
    const anchorEls = document.querySelectorAll('td, [role="gridcell"], a, span, div, input, bdi');
    for (let i = 0; i < anchorEls.length; i++) {
      const el = anchorEls[i];
      if (hudEl && hudEl.contains(el)) continue;
      if (el.tagName !== 'INPUT' && el.children.length > 2) continue;
      if (!isVisible(el)) continue;
      const r = el.getBoundingClientRect();
      if (r.top < headerBottom - 2 || r.top > headerBottom + 900) continue;
      if (r.height < 10 || r.height > 46) continue;
      const cx = r.left + r.width / 2;
      if (r.left > matBand.right + 16 || r.right < matBand.left - 16) continue;
      if (cx < matBand.left - 18 || cx > matBand.right + 40) continue;
      const raw = (el.tagName === 'INPUT' ? String(el.value || '') : cleanHdrText(el.textContent)).toUpperCase().replace(/\\s+/g, '');
      if (isInvalidMatAnchor(el, raw, toolbarY, extraMode)) continue;
      if (extraMode === 'batch') {
        if (!/^[A-Z0-9][A-Z0-9_./-]{0,24}(?:\\.{2,3}|…)?$/.test(raw)) continue;
      } else {
        if (!/^[A-Z0-9][A-Z0-9_-]{3,18}\\*?$/.test(raw)) continue;
      }
      const midY = r.top + r.height / 2;
      if (anchors.some((a) => Math.abs(a.midY - midY) < 10)) continue;
      anchors.push({ el, raw, r, midY });
    }
    anchors.sort((a, b) => a.midY - b.midY);

    // Gather all potential cell elements once inside the table's vertical band (SUPER FAST, NO '*')
    const cellNodes = [];
    const scanNodes = document.querySelectorAll('td, [role="gridcell"], [role="rowheader"], [role="checkbox"], input, button, [role="button"], [ct="B"], [ct="IB"], [ct="IMG"], [ct="L"], [class*="lsIcon"], [class*="urImg"], [class*="sapUiIcon"], span, a, div, bdi, img, svg, i');
    for (let i = 0; i < scanNodes.length; i++) {
      const el = scanNodes[i];
      if (hudEl && hudEl.contains(el)) continue;
      if (!isVisible(el)) continue;
      const r = el.getBoundingClientRect();
      if (r.top < headerBottom - 2 || r.top > headerBottom + 900) continue;
      if (r.left < headerLeft || r.height > 48 || r.height < 8) continue;
      if ((el.tagName === 'DIV' || el.tagName === 'SPAN') && el.children.length > 3) continue;
      cellNodes.push({ el, r, midY: r.top + r.height / 2, cx: r.left + r.width / 2 });
    }

    function pickBestInBand(rowMidY, band, preferInput, preferBtn) {
      if (!band) return null;
      let hit = null;
      let bestScore = -1;
      const leftPad = preferInput ? 2 : (preferBtn ? 12 : 10);
      const rightPad = preferInput ? 4 : (preferBtn ? 20 : 14);
      const maxDy = preferBtn ? 16 : 12;
      for (let k = 0; k < cellNodes.length; k++) {
        const cn = cellNodes[k];
        if (Math.abs(cn.midY - rowMidY) > maxDy) continue;
        if (cn.cx < band.left - leftPad || cn.cx > band.right + rightPad) continue;
        if (preferInput && cn.el.tagName === 'INPUT' && isForbiddenQtyInput(cn.el, band)) continue;
        let score = 1 - Math.abs(cn.midY - rowMidY) * 0.05;
        if (preferInput && cn.el.tagName === 'INPUT') score += 100;
        if (preferBtn) {
          const ctVal = cn.el.getAttribute ? (cn.el.getAttribute('ct') || '') : '';
          const clsVal = String(cn.el.className || '');
          const tag = cn.el.tagName;
          if (tag === 'BUTTON' || cn.el.getAttribute('role') === 'button' || ctVal === 'B' || ctVal === 'IB' || tag === 'A' || /lsButton|urBtn|lsIcon|urImg|sapUiIcon/i.test(clsVal)) {
            score += 110;
          } else if (tag === 'IMG' || tag === 'SVG' || tag === 'I' || ctVal === 'IMG' || ctVal === 'L') {
            score += 95;
          }
        }
        if (cn.el.tagName === 'TD' || cn.el.getAttribute('role') === 'gridcell') score += 20;
        if (cn.el.tagName === 'SPAN' || cn.el.tagName === 'A' || cn.el.tagName === 'BDI') score += 5;
        if (score > bestScore) { bestScore = score; hit = cn.el; }
      }
      return hit;
    }

    function pickRowCheckboxNear(anchorEl, rowMidY, leftBound) {
      const tr = anchorEl.closest ? anchorEl.closest('tr, [role="row"]') : null;
      if (tr) {
        const cbs = tr.querySelectorAll('input[type="checkbox"], [role="checkbox"], [ct="CB"], [ct="CBOX"], [class*="lsCheckBox"], [class*="urCBox"], [class*="urSTSel"]');
        for (let i = 0; i < cbs.length; i++) {
          if (isVisible(cbs[i])) return cbs[i];
        }
        const firstCell = tr.querySelector('td, [role="rowheader"], [role="gridcell"]');
        if (firstCell && isVisible(firstCell)) {
          const fcRect = firstCell.getBoundingClientRect();
          const fcTxt = cleanHdrText(firstCell.textContent);
          if (fcRect.width <= 46 && fcRect.right <= leftBound + 8 && !/^\\d{1,6}$/.test(fcTxt)) {
            const innerBox = firstCell.querySelector('input, [role="checkbox"], span, div, img');
            return (innerBox && isVisible(innerBox)) ? innerBox : firstCell;
          }
        }
      }
      const cands = [];
      for (let k = 0; k < cellNodes.length; k++) {
        const cn = cellNodes[k];
        if (cn.midY <= headerBottom + 4) continue;
        const dy = Math.abs(cn.midY - rowMidY);
        if (dy > 10) continue;
        if (cn.r.right > leftBound + 6 || cn.r.width > 42 || cn.r.width < 8) continue;
        const cnTxt = cleanHdrText(cn.el.textContent);
        if (/^\\d{1,6}$/.test(cnTxt)) continue;
        const role = cn.el.getAttribute ? (cn.el.getAttribute('role') || '') : '';
        const ct = cn.el.getAttribute ? (cn.el.getAttribute('ct') || '') : '';
        const cls = String(cn.el.className || '');
        const isChk = cn.el.type === 'checkbox' || role === 'checkbox' || ct === 'CB' || ct === 'CBOX' || /lsCheckBox|urCBox|urSTSel/i.test(cls);
        const prio = isChk ? 0 : (cn.el.tagName === 'IMG' || role === 'rowheader' ? 1 : (cn.el.tagName === 'TD' ? 3 : 2));
        cands.push({ el: cn.el, dy, prio, left: cn.r.left });
      }
      cands.sort((a, b) => a.prio - b.prio || a.dy - b.dy || a.left - b.left);
      return cands.length > 0 ? cands[0].el : null;
    }

    const nextAfterDeliv = getNextHeaderLeft(delivRect);
    const delivClampRight = nextAfterDeliv ? (nextAfterDeliv - 2) : (delivRect ? delivRect.right + 36 : 0);
    let delivBand = widenToCell(delivRect, delivEl, delivClampRight, undefined, delivClampRight || undefined);
    if (delivBand && unitLeftRect && delivBand.left < unitLeftRect.left && delivBand.right > unitLeftRect.left - 2) {
      delivBand = {
        left: delivBand.left,
        right: unitLeftRect.left - 2,
        top: delivBand.top,
        bottom: delivBand.bottom,
        width: Math.max(12, unitLeftRect.left - 2 - delivBand.left),
        height: delivBand.height,
      };
    }
    const bSplitBand = widenToCell(bSplitRect, bSplitEl, bSplitRect ? bSplitRect.right + 20 : 0);
    const rows = anchors.map((anc) => {
      const itmCell = pickBestInBand(anc.midY, itmRect, false, false);
      const qtyCell = pickBestInBand(anc.midY, qtyBand, true, false);
      const openCell = pickBestInBand(anc.midY, openQtyRect, false, false);
      const delivCell = pickBestInBand(anc.midY, delivBand || delivRect, true, false);
      const bSplitCell = pickBestInBand(anc.midY, bSplitBand || bSplitRect, false, true);
      const leftBound = itmRect ? itmRect.left : (itmCell ? itmCell.getBoundingClientRect().left : matBand.left);
      const tr = anc.el.closest ? anc.el.closest('tr, [role="row"]') : null;
      return {
        tr,
        itm: cleanHdrText(getItemNoCellText(itmCell)),
        mat: anc.raw,
        matNorm: normMat(anc.raw),
        delivQty: parseSapQty(getCellDisplayText(qtyCell)),
        openQty: parseSapQty(getCellDisplayText(openCell)),
        pickedQty: parseSapQty(getCellDisplayText(qtyCell)),
        rowDelivQty: parseSapQty(getCellDisplayText(delivCell)),
        qtyCell: qtyCell || anc.el,
        pickCell: qtyCell || anc.el,
        delivCell: delivCell || null,
        bSplitCell: bSplitCell || null,
        matCell: anc.el,
        chkEl: pickRowCheckboxNear(anc.el, anc.midY, leftBound),
        rowMidY: anc.midY,
      };
    });

    const headerRow = (bestPair.ph.el.closest ? bestPair.ph.el.closest('tr, [role="row"]') : null) || bestPair.ph.el;
    return {
      headerRow,
      headerRects: {
        headerBottom,
        matRect: matBand,
        qtyRect: qtyBand,
        pickRect: qtyBand,
        delivRect: delivBand || delivRect,
        bSplitRect: bSplitBand || bSplitRect,
        batchColRect,
        unitLeftRect,
        itmRect,
        openQtyRect,
      },
      rows,
    };
  }

  /* ---- UNBREAKABLE ROW-FIRST DETECTOR (USES KNOWN DEMAND SKUs + UNIT COLUMN, WORKS EVEN WITHOUT HEADERS!) ---- */
  function detectItemTableByRows() {
    const job = getActiveJob();
    const knownMats = {};
    if (job && job.order && Array.isArray(job.order.lines)) {
      job.order.lines.forEach((ln) => {
        const mk = normMat(ln.materialCode);
        if (mk) knownMats[mk] = true;
      });
    }
    const toolbarY = getBottomToolbarY();
    const candidates = document.querySelectorAll('a, span, bdi, div, td, input');
    const seedNodes = [];
    for (let i = 0; i < candidates.length; i++) {
      const el = candidates[i];
      if (hudEl && hudEl.contains(el)) continue;
      if (el.tagName !== 'INPUT' && el.children.length > 1) continue;
      if (!isVisible(el)) continue;
      const raw = (el.tagName === 'INPUT' ? String(el.value || '') : cleanHdrText(el.textContent)).toUpperCase().replace(/\\s+/g, '');
      if (isInvalidMatAnchor(el, raw, toolbarY, 'mat')) continue;
      const isKnownMatch = Boolean(knownMats[raw]) || Object.keys(knownMats).some((km) => isMatMatch(km, raw));
      if (isKnownMatch || /^FG\\d{4,10}[A-Z0-9_-]*\\*?$/.test(raw) || /^[A-Z]{2,4}\\d{5,10}[A-Z0-9_-]*\\*?$/.test(raw)) {
        const r = el.getBoundingClientRect();
        if (r.top < 120 || r.height < 10 || r.height > 44) continue;
        // Skip ship-to / party / SO header text matching known order numbers
        if (job && job.order && raw === normMat(job.order.salesOrder)) continue;
        if (isKnownMatch || el.closest('tr, [role="row"]')) {
          seedNodes.push({ el, raw, r, midY: r.top + r.height / 2, known: isKnownMatch });
        }
      }
    }
    if (seedNodes.length === 0) return null;

    // Pick anchor X column with most matches (preferring known Demand SKUs!)
    let bestAnchor = seedNodes.find((s) => s.known) || seedNodes[0];
    const colLeft = bestAnchor.r.left;
    const sameCol = seedNodes.filter((s) => Math.abs(s.r.left - colLeft) <= 45);
    const anchors = [];
    for (let i = 0; i < sameCol.length; i++) {
      const s = sameCol[i];
      if (!anchors.some((a) => Math.abs(a.midY - s.midY) < 10)) {
        anchors.push(s);
      }
    }
    // Verify at least one anchor sits in a row with a numeric qty cell or unit (BAG/KG/EA/PC/MT)
    anchors.sort((a, b) => a.midY - b.midY);

    const rowDataEls = document.querySelectorAll('td, [role="gridcell"], input, span, a, div, bdi');
    const validRows = [];
    let qtyBandSample = null;
    for (let a = 0; a < anchors.length; a++) {
      const anc = anchors[a];
      const tr = anc.el.closest ? anc.el.closest('tr, [role="row"]') : null;
      const peers = [];
      for (let k = 0; k < rowDataEls.length; k++) {
        const el = rowDataEls[k];
        if (hudEl && hudEl.contains(el)) continue;
        if (el.tagName !== 'INPUT' && el.children.length > 2) continue;
        if (!isVisible(el)) continue;
        const r = el.getBoundingClientRect();
        if (Math.abs((r.top + r.height / 2) - anc.midY) > 14) continue;
        if (r.height < 8 || r.height > 44) continue;
        const txt = (el.tagName === 'INPUT' ? String(el.value || '') : cleanHdrText(el.textContent));
        peers.push({ el, r, txt });
      }
      // Left of material: numeric Itm (10, 20, 30, 900001...)
      const itmPeer = peers
        .filter((p) => p.r.right <= anc.r.left + 2 && /^\\d{1,6}$/.test(p.txt))
        .sort((x, y) => y.r.right - x.r.right)[0] || null;
      // Right of material: unit cell (BAG/KG/EA/PC/MT/BOX/NOS/SET/LTR) -> Deliv. Qty MUST be strictly LEFT of unit and NOT a date!
      const unitPeer = peers
        .filter((p) => p.r.left >= anc.r.right - 2 && /^(BAG|BAGS|KG|KGS|EA|PC|PCS|MT|BOX|NOS|SET|LTR|UN|TO)$/i.test(p.txt))
        .sort((x, y) => x.r.left - y.r.left)[0] || null;
      let qtyPeer = null;
      if (unitPeer) {
        qtyPeer = peers
          .filter((p) => p.r.left >= anc.r.right - 4 && p.r.right <= unitPeer.r.left + 6 && !isDateOrTimeText(p.txt) && !Number.isNaN(parseSapQty(p.txt)))
          .sort((x, y) => (y.el.tagName === 'INPUT' ? 1 : 0) - (x.el.tagName === 'INPUT' ? 1 : 0) || y.r.right - x.r.right)[0] || null;
      }
      // Do NOT grab values to the right of Un (those are Staging Date / Volume / Weight!)
      if (!qtyPeer && !unitPeer) {
        qtyPeer = peers
          .filter((p) => p.r.left >= anc.r.right + 10 && !isDateOrTimeText(p.txt) && !Number.isNaN(parseSapQty(p.txt)))
          .sort((x, y) => x.r.left - y.r.left)[0] || null;
      }
      if (!qtyPeer && !anc.known) continue;

      if (qtyPeer && !qtyBandSample) qtyBandSample = qtyPeer.r;
      // Checkbox: leftmost small element in tr or left of Itm/Material
      let chkEl = null;
      if (tr) {
        const cbs = tr.querySelectorAll('input[type="checkbox"], [role="checkbox"], [ct="CB"], [ct="CBOX"], [class*="lsCheckBox"], [class*="urCBox"], [class*="urSTSel"]');
        for (let c = 0; c < cbs.length; c++) { if (isVisible(cbs[c])) { chkEl = cbs[c]; break; } }
      }
      if (!chkEl) {
        const leftLimit = itmPeer ? itmPeer.r.left : anc.r.left;
        const smallLeft = peers
          .filter((p) => p.r.right <= leftLimit + 6 && p.r.width >= 8 && p.r.width <= 42 && !/^\\d{1,6}$/.test(p.txt))
          .sort((x, y) => Math.abs((x.r.top + x.r.height / 2) - anc.midY) - Math.abs((y.r.top + y.r.height / 2) - anc.midY) || x.r.left - y.r.left);
        const preferred = smallLeft.find((p) => p.el.type === 'checkbox' || p.el.getAttribute('role') === 'checkbox' || p.el.getAttribute('ct') === 'CB' || p.el.getAttribute('ct') === 'CBOX' || /lsCheckBox|urCBox|urSTSel/i.test(String(p.el.className || '')));
        chkEl = (preferred && preferred.el) || (smallLeft[0] && smallLeft[0].el) || null;
      }

      const dQty = qtyPeer ? parseSapQty(qtyPeer.txt) : NaN;
      validRows.push({
        tr,
        itm: itmPeer ? itmPeer.txt : '',
        mat: anc.raw,
        matNorm: normMat(anc.raw),
        delivQty: dQty,
        openQty: dQty,
        pickedQty: dQty,
        rowDelivQty: dQty,
        qtyCell: qtyPeer ? (qtyPeer.el.closest('td, [role="gridcell"]') || qtyPeer.el) : anc.el,
        pickCell: qtyPeer ? (qtyPeer.el.closest('td, [role="gridcell"]') || qtyPeer.el) : anc.el,
        matCell: anc.el,
        chkEl,
        rowMidY: anc.midY,
      });
    }

    if (validRows.length === 0) return null;
    const matLeft = bestAnchor.r.left;
    const matRight = bestAnchor.r.right + 120;
    const hdrBottom = validRows[0].rowMidY - 24;
    return {
      headerRow: validRows[0].tr || validRows[0].matCell,
      headerRects: {
        headerBottom: hdrBottom,
        matRect: { left: matLeft, right: matRight, top: hdrBottom - 20, bottom: hdrBottom },
        qtyRect: qtyBandSample || { left: matRight, right: matRight + 100, top: hdrBottom - 20, bottom: hdrBottom },
        pickRect: qtyBandSample || { left: matRight, right: matRight + 100, top: hdrBottom - 20, bottom: hdrBottom },
        itmRect: null,
        openQtyRect: null,
      },
      rows: validRows,
      source: 'row-first',
    };
  }

  function detectItemTable() {
    const geo = detectGridGeometric(/^(material|mat\\.?|mat\\s*no\\.?)$/i, /(deliv\\.?\\s*q|delivery\\s*q|dlv\\.?\\s*qty|lfimg)/i, 'mat');
    if (geo && geo.rows && geo.rows.length > 0) return geo;
    return detectItemTableByRows();
  }

  function isButtonDisabled(el) {
    if (!el) return true;
    const root = closestClickable(el) || el;
    if (root.disabled || root.getAttribute('aria-disabled') === 'true') return true;
    const cls = String(root.className || '');
    return /lsButton--disabled|urBtnDsbl|disabled/i.test(cls);
  }

  function findDeleteItemButton(headerRow) {
    const calDel = getCalEl('deleteBtn');
    if (calDel && !isForbiddenNavEl(calDel)) return closestClickable(calDel);

    const btns = document.querySelectorAll(SAP_BTN_SEL);
    for (let i = 0; i < btns.length; i++) {
      const el = btns[i];
      if (hudEl && hudEl.contains(el)) continue;
      if (!isVisible(el) || isButtonDisabled(el) || isForbiddenNavEl(el)) continue;
      const lbl = getElLabel(el);
      if (
        (/^(delete|delete\\s*items?|delete\\s*rows?|remove\\s*items?|delete\\s*selected|delete\\s*batch\\s*split)/i.test(lbl) ||
         /delete.*\\(shift\\+f2\\)/i.test(lbl)) &&
        !/delivery|document|order|header/i.test(lbl)
      ) {
        return closestClickable(el);
      }
    }
    let anchorBtn = null;
    for (let i = 0; i < btns.length; i++) {
      const el = btns[i];
      if (hudEl && hudEl.contains(el)) continue;
      if (!isVisible(el)) continue;
      const txt = cleanHdrText(el.textContent);
      if (/^(batch\\s*split|batch\\s*determin\\.?|main\\s*items|all\\s*items)$/i.test(txt)) {
        anchorBtn = closestClickable(el);
        break;
      }
    }
    if (anchorBtn) {
      const bRect = anchorBtn.getBoundingClientRect();
      const midY = bRect.top + bRect.height / 2;
      const icons = [];
      const seen = [];
      for (let i = 0; i < btns.length; i++) {
        const b = closestClickable(btns[i]);
        if (!b || b === anchorBtn || seen.indexOf(b) !== -1) continue;
        if (hudEl && hudEl.contains(b)) continue;
        if (!isVisible(b)) continue;
        seen.push(b);
        const r = b.getBoundingClientRect();
        if (Math.abs((r.top + r.height / 2) - midY) <= 22 && r.right <= bRect.left + 4 && r.width >= 14 && r.width <= 52 && r.height >= 14 && r.height <= 46) {
          icons.push(b);
        }
      }
      icons.sort((a, b) => a.getBoundingClientRect().left - b.getBoundingClientRect().left);
      for (let i = 0; i < icons.length; i++) {
        if (isButtonDisabled(icons[i])) continue;
        const meta = (getElLabel(icons[i]) + ' ' + String(icons[i].className || '')).toLowerCase();
        if (/delete|remove|minus|less|trash|loesch|sys-cancel|decline|shift\\+f2/.test(meta)) return icons[i];
      }
      // Look immediately right of the "+" (add/insert) icon on the SAP VL01N toolbar: [Find][SelAll][DeselAll][+][-][Detail]...
      for (let i = 0; i < icons.length - 1; i++) {
        const meta = (getElLabel(icons[i]) + ' ' + String(icons[i].className || '')).toLowerCase();
        if (/add|plus|create|insert/.test(meta) && !isButtonDisabled(icons[i + 1])) return icons[i + 1];
      }
      if (icons.length >= 5 && !isButtonDisabled(icons[4])) return icons[4];
      if (icons.length >= 5) return icons[4];
    }
    // Generic bottom-toolbar fallback (e.g. inside Batch Split subscreen if Batch determin. wasn't matched)
    const allSmall = [];
    const seenSmall = [];
    for (let i = 0; i < btns.length; i++) {
      const b = closestClickable(btns[i]);
      if (!b || seenSmall.indexOf(b) !== -1) continue;
      if (hudEl && hudEl.contains(b)) continue;
      if (!isVisible(b) || isButtonDisabled(b)) continue;
      seenSmall.push(b);
      const r = b.getBoundingClientRect();
      if (r.top > 180 && r.width >= 14 && r.width <= 52 && r.height >= 14 && r.height <= 46) {
        allSmall.push({ b, r, midY: r.top + r.height / 2, meta: (getElLabel(b) + ' ' + String(b.className || '')).toLowerCase() });
      }
    }
    for (let i = 0; i < allSmall.length; i++) {
      if (/delete|remove|minus|less|trash|loesch|shift\\+f2/.test(allSmall[i].meta) && !/delivery|document|order|header/.test(allSmall[i].meta)) {
        return allSmall[i].b;
      }
    }
    return null;
  }

  function findDeleteDialogBox() {
    const nodes = document.querySelectorAll('[role="dialog"], [role="alertdialog"], .lsPopup, .urPW, .urMbox, div, span, p, td');
    for (let i = 0; i < nodes.length; i++) {
      const n = nodes[i];
      if (hudEl && hudEl.contains(n)) continue;
      if (!isVisible(n)) continue;
      const txt = cleanHdrText(n.textContent);
      if (!txt || txt.length > 350) continue;
      if (/delete\\s+selected\\s+item/i.test(txt) || /^delete\\s*items$/i.test(txt)) {
        let cur = n;
        for (let step = 0; step < 6 && cur && cur !== document.body; step++) {
          const r = cur.getBoundingClientRect();
          if (r.width >= 180 && r.width <= 760 && r.height >= 90 && r.height <= 460) {
            const btns = cur.querySelectorAll(SAP_BTN_SEL);
            if (btns.length >= 2) return cur;
          }
          cur = cur.parentElement;
        }
      }
    }
    return null;
  }

  function clickDeleteConfirmButton(btnLabelRe) {
    const dialogBox = findDeleteDialogBox();
    if (!dialogBox) return false;
    const btns = dialogBox.querySelectorAll(SAP_BTN_SEL);
    for (let i = 0; i < btns.length; i++) {
      const b = btns[i];
      if (!isVisible(b)) continue;
      const lbl = cleanHdrText(b.textContent || b.getAttribute('value') || b.getAttribute('title') || '');
      if (btnLabelRe.test(lbl)) {
        const clickable = closestClickable(b);
        flashEl(clickable, '#dc2626');
        sapClick(clickable);
        return true;
      }
    }
    return false;
  }

  function clickDeleteConfirmYes() {
    return clickDeleteConfirmButton(/^yes$/i);
  }

  function clickDeleteConfirmCancel() {
    return clickDeleteConfirmButton(/^(no|cancel)$/i);
  }

  function dismissEditNewDeliveryDialog() {
    const dialogs = document.querySelectorAll('[role="dialog"], [role="alertdialog"], .lsPopup, .urPW, .urMbox');
    for (let i = 0; i < dialogs.length; i++) {
      const dlg = dialogs[i];
      if (hudEl && hudEl.contains(dlg)) continue;
      if (!isVisible(dlg)) continue;
      const txt = cleanHdrText(dlg.textContent);
      if (!/edit\\s+new\\s+delivery/i.test(txt)) continue;
      const btns = dlg.querySelectorAll(SAP_BTN_SEL + ', [title="Close"], [aria-label="Close"]');
      for (let b = 0; b < btns.length; b++) {
        const cand = closestClickable(btns[b]);
        if (!cand || !isVisible(cand) || isButtonDisabled(cand)) continue;
        const lbl = cleanHdrText(getElLabel(cand));
        if (/^(cancel|close|no|x|×)$/i.test(lbl) || /cancel|close|abort/i.test(lbl)) {
          flashEl(cand, '#dc2626');
          sapClick(cand);
          return true;
        }
      }
      try {
        const escEvt = { key: 'Escape', code: 'Escape', keyCode: 27, which: 27, bubbles: true, cancelable: true };
        (document.activeElement || dlg).dispatchEvent(new KeyboardEvent('keydown', escEvt));
        (document.activeElement || dlg).dispatchEvent(new KeyboardEvent('keyup', escEvt));
        return true;
      } catch (e) {}
    }
    return false;
  }

  function clickShellBackButton() {
    const direct = document.getElementById('backBtn');
    if (direct && isVisible(direct) && !isButtonDisabled(direct)) {
      flashEl(direct, '#1d4ed8');
      sapClick(direct);
      return true;
    }
    const shell = document.querySelector('#shell-header, #shell-hdr, .sapUshellShellHead');
    if (shell) {
      const btns = shell.querySelectorAll('button, a, [role="button"]');
      for (let i = 0; i < btns.length; i++) {
        const b = btns[i];
        if (!isVisible(b) || isButtonDisabled(b)) continue;
        const lbl = cleanHdrText(getElLabel(b));
        if (b.id === 'backBtn' || /^(?:back|navigate\\s*back)$/i.test(lbl)) {
          flashEl(b, '#1d4ed8');
          sapClick(b);
          return true;
        }
      }
    }
    return false;
  }

  // Strictly detects SAP "Save document?" / "System will exit processing / Do you want to save your data?" dialogs
  function isSaveConfirmDialogText(txt) {
    if (!txt) return false;
    return /system\\s*will\\s*exit\\s*processing|exit\\s*processing|cancel\\s*delivery\\s*processing|are\\s*you\\s*sure\\s*you\\s*want\\s*to\\s*cancel|data\\s*will\\s*be\\s*lost|lost\\s*if\\s*you|not\\s*(?:been\\s*)?saved|do\\s*you\\s*want\\s*to\\s*save|would\\s*you\\s*like\\s*to\\s*save|save\\s*(?:the\\s*)?(?:document|delivery|outbound|changes?|your\\s*changes?|data|order|it)\\b|data\\s*(?:has|have)\\s*been\\s*changed|unsaved\\s*changes|document\\s*save|save\\s*before\\s*(?:exit|leav)|leave\\s*without\\s*saving|want\\s*to\\s*post\\s*goods\\s*issue|create\\s*delivery\\s*with/i.test(txt);
  }

  function getPopupBtnTexts(cand) {
    if (!cand) return [];
    const raw = [
      cand.textContent || '',
      cand.getAttribute ? (cand.getAttribute('value') || '') : '',
      cand.getAttribute ? (cand.getAttribute('title') || '') : '',
      cand.getAttribute ? (cand.getAttribute('aria-label') || '') : '',
    ];
    return raw.map((x) => cleanHdrText(x)).filter(Boolean);
  }

  // Finds SAP WebGUI Save/Exit confirmation popup reliably even on LightSpeed div/table modals without role="dialog"!
  function findSaveConfirmDialog() {
    const dlgSel = '[role="dialog"], [role="alertdialog"], .lsPopup, .urPW, .urMbox, [ct="PW"], [ct="MBOX"], .lsDlg, .urMsgBox, .urPopup, .sapMDialog, .sapMMessageBox';
    const dialogs = document.querySelectorAll(dlgSel);
    for (let i = 0; i < dialogs.length; i++) {
      const dlg = dialogs[i];
      if (hudEl && hudEl.contains(dlg)) continue;
      if (!isVisible(dlg)) continue;
      const r = dlg.getBoundingClientRect();
      if (r.width < 160 || r.height < 80) continue;
      const txt = cleanHdrText(dlg.textContent);
      if (!txt || txt.length > 900) continue;
      if (/delete\\s+selected\\s+item|^delete\\s*items/i.test(txt)) continue;
      if (isSaveConfirmDialogText(txt)) {
        const btns = dlg.querySelectorAll(SAP_BTN_SEL);
        if (btns.length >= 2) return { dlg, txt };
      }
    }
    // Text-walk fallback (matches LightSpeed nested popup wrappers like "Delivery processing / System will exit processing")
    const nodes = document.querySelectorAll('div, span, p, td');
    for (let i = 0; i < nodes.length; i++) {
      const n = nodes[i];
      if (hudEl && hudEl.contains(n)) continue;
      if (!isVisible(n)) continue;
      const txt = cleanHdrText(n.textContent);
      if (!txt || txt.length > 420) continue;
      if (!/system\\s*will\\s*exit\\s*processing|cancel\\s*delivery\\s*processing|are\\s*you\\s*sure\\s*you\\s*want\\s*to\\s*cancel|data\\s*will\\s*be\\s*lost|do\\s*you\\s*want\\s*to\\s*save|save\\s*before\\s*(?:exit|leav)|unsaved\\s*changes/i.test(txt)) continue;
      let cur = n;
      for (let step = 0; step < 7 && cur && cur !== document.body; step++) {
        const r = cur.getBoundingClientRect();
        if (r.width >= 180 && r.width <= 780 && r.height >= 90 && r.height <= 480) {
          const btns = cur.querySelectorAll(SAP_BTN_SEL);
          if (btns.length >= 2) {
            return { dlg: cur, txt: cleanHdrText(cur.textContent) };
          }
        }
        cur = cur.parentElement;
      }
    }
    return null;
  }

  // Clicks Cancel/No to stay inside VL01N, or No-Save / Yes-Cancel-Exit when intentionally leaving a skipped order (NEVER Yes on a Save dialog!)
  function clickSaveDialogSafeButton(mode) {
    const hit = findSaveConfirmDialog();
    if (!hit) return { found: false };
    const btns = hit.dlg.querySelectorAll(SAP_BTN_SEL);
    let targetBtn = null;
    let noFallbackBtn = null;
    const isCancelProcessingDlg = /cancel\\s*(?:delivery|document|order)?\\s*processing|are\\s*you\\s*sure\\s*you\\s*want\\s*to\\s*cancel|data\\s*will\\s*be\\s*lost/i.test(hit.txt || '');
    const isPureCancelExitDlg = isCancelProcessingDlg && !/\\bsave\\b|post\\s*goods\\s*issue|create\\s*delivery/i.test(hit.txt || '');
    for (let b = 0; b < btns.length; b++) {
      const cand = closestClickable(btns[b]);
      if (!cand || !isVisible(cand) || isButtonDisabled(cand)) continue;
      const texts = getPopupBtnTexts(cand);
      if (mode === 'no_save' && isPureCancelExitDlg) {
        // Exiting a skipped order on "Cancel Delivery Processing — Data will be lost. Are you sure you want to cancel? [Yes] [No]" -> Yes exits cleanly without saving!
        if (texts.some((t) => /^(?:yes|exit|leave|discard)(?:\\s*\\([^)]*\\))?$/i.test(t))) {
          targetBtn = cand;
          break;
        }
        continue;
      }
      if (texts.some((t) => /^(yes|save|post|ok|enter|continue)(?:\\s*\\([^)]*\\))?$/i.test(t))) continue;
      if (mode === 'cancel') {
        if (texts.some((t) => /^(?:[x×✕]\\s*)?cancel(?:\\s*\\([^)]*\\))?$/i.test(t))) {
          targetBtn = cand;
          break;
        }
        // Staying inside VL01N on "Cancel Delivery Processing [Yes] [No]" -> "No" aborts cancel!
        if (isCancelProcessingDlg && !noFallbackBtn && texts.some((t) => /^no(?:\\s*\\([^)]*\\))?$/i.test(t))) {
          noFallbackBtn = cand;
        }
      } else {
        if (texts.some((t) => /^(no|do\\s*not\\s*save|don'?t\\s*save|discard|exit\\s*without\\s*saving|leave)(?:\\s*\\([^)]*\\))?$/i.test(t) || /do\\s*not\\s*save|don'?t\\s*save|without\\s*sav|discard/i.test(t))) {
          targetBtn = cand;
          break;
        }
      }
    }
    if (!targetBtn && mode === 'cancel' && noFallbackBtn) targetBtn = noFallbackBtn;
    if (targetBtn) {
      flashEl(targetBtn, mode === 'cancel' ? '#1d4ed8' : '#dc2626');
      sapClick(targetBtn);
      return { found: true, clicked: true, mode, text: hit.txt.slice(0, 140) };
    }
    return { found: true, clicked: false, text: hit.txt.slice(0, 140) };
  }

  // Safely auto-dismiss SAP WebGUI info/warning/incomplete/ATP popups (NEVER touches Delete Items, Save Confirm, or fatal blocks!)
  function autoAcceptSafeInfoDialog() {
    if (dismissEditNewDeliveryDialog()) return { clicked: true, text: 'Closed Edit New Delivery popup' };
    if (findDeleteDialogBox()) return { skipped: true };
    const saveDlg = findSaveConfirmDialog();
    if (saveDlg) {
      return { blockedSave: saveDlg.txt.slice(0, 140) };
    }
    const dialogs = document.querySelectorAll('[role="dialog"], [role="alertdialog"], .lsPopup, .urPW, .urMbox, [ct="PW"], [ct="MBOX"], .lsDlg, .urMsgBox, .urPopup');
    for (let i = 0; i < dialogs.length; i++) {
      const dlg = dialogs[i];
      if (hudEl && hudEl.contains(dlg)) continue;
      if (!isVisible(dlg)) continue;
      const r = dlg.getBoundingClientRect();
      if (r.width < 160 || r.height < 80) continue;
      const txt = cleanHdrText(dlg.textContent);
      if (!txt || txt.length > 900) continue;
      if (/delete\\s+selected\\s+item|^delete\\s*items/i.test(txt)) continue;
      if (isSaveConfirmDialogText(txt)) {
        return { blockedSave: txt.slice(0, 140) };
      }
      if (/cannot\\s*be\\s*delivered|credit\\s*limit|delivery\\s*block|does\\s*not\\s*exist|already\\s*being\\s*processed|error\\s*during|no\\s*schedule\\s*lines/i.test(txt)) {
        return { fatal: txt.slice(0, 140) };
      }
      if (!/only\\s+\\d+|availab|incomplete|information|warning|log|schedule\\s*line|delivery\\s*quantity|confirm|message/i.test(txt)) {
        continue;
      }
      const btns = dlg.querySelectorAll(SAP_BTN_SEL);
      let okBtn = null;
      for (let b = 0; b < btns.length; b++) {
        const cand = closestClickable(btns[b]);
        if (!cand || !isVisible(cand) || isButtonDisabled(cand)) continue;
        const lbl = cleanHdrText(getElLabel(cand));
        if (!lbl || /cancel|no\\b|exit|close|delete|abort|back|save|post/i.test(lbl)) continue;
        if (/^(continue|ok|yes|confirm|enter)$/i.test(lbl) || /\\b(continue|confirm|ok|enter)\\b/i.test(lbl)) {
          okBtn = cand;
          break;
        }
      }
      if (okBtn) {
        flashEl(okBtn, '#059669');
        sapClick(okBtn);
        return { clicked: true, text: txt.slice(0, 90) };
      }
    }
    return { none: true };
  }

  function findVerticalItemScroller(tbl) {
    if (!tbl || !tbl.rows || tbl.rows.length === 0) return null;
    const anchor = tbl.rows[0].tr || tbl.rows[0].matCell || tbl.headerRow;
    let cur = anchor ? anchor.parentElement : null;
    for (let step = 0; step < 12 && cur && cur !== document.body && cur !== document.documentElement; step++) {
      if (hudEl && hudEl.contains(cur)) break;
      const st = window.getComputedStyle(cur);
      const ovY = (st.overflowY || '').toLowerCase();
      if ((ovY === 'auto' || ovY === 'scroll' || cur.scrollHeight > cur.clientHeight + 24) &&
          cur.scrollHeight > cur.clientHeight + 24 && cur.clientHeight >= 60) {
        return cur;
      }
      cur = cur.parentElement;
    }
    const scrollers = document.querySelectorAll('[class*="urST"], [class*="lsTbl"], [class*="lsScroll"], [class*="lsST"], [role="grid"], [id*="tbl"], [id*="grid"]');
    for (let i = 0; i < scrollers.length; i++) {
      const s = scrollers[i];
      if (hudEl && hudEl.contains(s)) continue;
      if (s.scrollHeight > s.clientHeight + 20 && s.clientHeight >= 60 && s.contains(anchor)) return s;
    }
    return null;
  }

  function mergeScannedRow(accList, seenSet, r) {
    if (!r || !r.matNorm) return;
    const matClean = normMat(r.matNorm).replace(/\\*+$/g, '');
    const inum = normItmNum(r.itm);
    if (inum > 0) {
      const k = inum + '::' + matClean;
      if (!seenSet.has(k)) {
        // Remove any earlier blank-itm placeholder for the same material + qty/pos so we never double-count!
        const dupIdx = accList.findIndex((x) => normItmNum(x.itm) === 0 && normMat(x.matNorm).replace(/\\*+$/g, '') === matClean && (
          (!Number.isNaN(x.delivQty) && !Number.isNaN(r.delivQty) && Math.abs(x.delivQty - r.delivQty) < 0.001)
        ));
        if (dupIdx >= 0) accList.splice(dupIdx, 1);
        seenSet.add(k);
        accList.push(r);
      } else {
        const exIdx = accList.findIndex((x) => normItmNum(x.itm) === inum && normMat(x.matNorm).replace(/\\*+$/g, '') === matClean);
        if (exIdx >= 0 && Number.isNaN(accList[exIdx].delivQty) && !Number.isNaN(r.delivQty)) {
          accList[exIdx] = r;
        }
      }
    } else {
      const hasNumbered = accList.some((x) => normItmNum(x.itm) > 0 && normMat(x.matNorm).replace(/\\*+$/g, '') === matClean);
      if (hasNumbered) return;
      const k0 = '0::' + matClean + '::' + (Number.isNaN(r.delivQty) ? 'NaN' : String(r.delivQty));
      if (!seenSet.has(k0)) {
        seenSet.add(k0);
        accList.push(r);
      }
    }
  }

  async function scanAllItemRowsAcrossScroll(vScroller, stopEarlyFn) {
    const first = detectItemTable();
    if (!first || first.rows.length === 0) return null;
    if (!vScroller) return { tbl: first, rows: first.rows.slice() };
    const origTop = vScroller.scrollTop || 0;
    if (origTop > 0) {
      vScroller.scrollTop = 0;
      try { vScroller.dispatchEvent(new Event('scroll', { bubbles: true })); } catch (e) {}
      await delay(220);
    }
    const topTbl = detectItemTable() || first;
    const allRows = [];
    const seen = new Set();
    topTbl.rows.forEach((r) => mergeScannedRow(allRows, seen, r));
    if (stopEarlyFn && stopEarlyFn(allRows)) {
      return { tbl: topTbl, rows: allRows };
    }
    const stepPx = Math.max(80, Math.floor(vScroller.clientHeight * 0.72));
    const maxTop = Math.max(0, vScroller.scrollHeight - vScroller.clientHeight);
    for (let hop = 0; hop < 20 && vScroller.scrollTop < maxTop - 4; hop++) {
      const prevTop = vScroller.scrollTop;
      vScroller.scrollTop = Math.min(maxTop, prevTop + stepPx);
      try { vScroller.dispatchEvent(new Event('scroll', { bubbles: true })); } catch (e) {}
      await delay(240);
      const curTbl = detectItemTable();
      if (curTbl && curTbl.rows) {
        curTbl.rows.forEach((r) => mergeScannedRow(allRows, seen, r));
      }
      if (vScroller.scrollTop <= prevTop + 2) break;
      if (stopEarlyFn && stopEarlyFn(allRows)) break;
    }
    vScroller.scrollTop = 0;
    try { vScroller.dispatchEvent(new Event('scroll', { bubbles: true })); } catch (e) {}
    await delay(200);
    const resetTbl = detectItemTable() || topTbl;
    return { tbl: resetTbl, rows: allRows };
  }

  async function triggerDeleteViaMenuOrKey(anchorEl) {
    // 1. Focus the target extra row first and fire Standard SAP VL01N shortcut: Shift+F2 (Delete Item)
    const target = anchorEl || document.activeElement || document.body;
    try { if (target && target.focus) target.focus(); } catch (e) {}
    await delay(80);
    try {
      const evt = { key: 'F2', code: 'F2', keyCode: 113, which: 113, shiftKey: true, bubbles: true, cancelable: true };
      target.dispatchEvent(new KeyboardEvent('keydown', evt));
      target.dispatchEvent(new KeyboardEvent('keyup', evt));
      if (document.activeElement && document.activeElement !== target) {
        document.activeElement.dispatchEvent(new KeyboardEvent('keydown', evt));
        document.activeElement.dispatchEvent(new KeyboardEvent('keyup', evt));
      }
    } catch (e) {}
    await delay(420);
    if (clickDeleteConfirmYes()) return true;

    // 2. Fallback: Top menu "Edit" -> "Delete" / "Delete Items" / "Delete (Shift+F2)"
    const menuItems = document.querySelectorAll(SAP_BTN_SEL + ', [role="menuitem"]');
    let editMenu = null;
    for (let i = 0; i < menuItems.length; i++) {
      const m = menuItems[i];
      if (hudEl && hudEl.contains(m)) continue;
      if (!isVisible(m)) continue;
      if (/^edit$/i.test(cleanHdrText(m.textContent))) { editMenu = closestClickable(m); break; }
    }
    if (editMenu) {
      sapClick(editMenu);
      await delay(340);
      const subs = document.querySelectorAll('[role="menuitem"], [ct="MI"], .lsMenuItem, .urMnuTxt, tr, td, span, a, div');
      let bestSub = null;
      let bestW = Infinity;
      for (let i = 0; i < subs.length; i++) {
        const s = subs[i];
        if (hudEl && hudEl.contains(s)) continue;
        if (!isVisible(s)) continue;
        if (s.children && s.children.length > 4) continue;
        const r = s.getBoundingClientRect();
        if (r.height <= 0 || r.height > 44) continue;
        const txt = cleanHdrText(s.textContent);
        if (!txt || txt.length > 44) continue;
        if (/^delete(?:\\s*(?:items?|rows?|selected(?:\\s*items?)?))?(?:\\s*\\(.*\\))?$/i.test(txt) && !/delivery|document|order|all|batch/i.test(txt)) {
          const clickTarget = (s.closest && s.closest('[role="menuitem"], [ct="MI"], .lsMenuItem, tr')) || s;
          if (clickTarget.getAttribute && clickTarget.getAttribute('aria-disabled') === 'true') continue;
          if (/disabled|dsbl/i.test(String(clickTarget.className || ''))) continue;
          if (r.height < bestW) { bestW = r.height; bestSub = clickTarget; }
        }
      }
      if (bestSub) {
        sapClick(bestSub);
        await delay(380);
        return true;
      }
      // Always close Edit menu with Escape so SAP screen never gets stuck with menu open!
      try {
        const escEvt = { key: 'Escape', code: 'Escape', keyCode: 27, which: 27, bubbles: true, cancelable: true };
        (document.activeElement || document.body).dispatchEvent(new KeyboardEvent('keydown', escEvt));
        (document.activeElement || document.body).dispatchEvent(new KeyboardEvent('keyup', escEvt));
      } catch (e) {}
      await delay(140);
    }
    return false;
  }

  async function waitForDeleteConfirmAndShrink(beforeCount, useBatchTab, opts) {
    let clickedYes = false;
    const readTbl = () => (useBatchTab ? (detectBatchSplitTabTable() || detectItemTable()) : detectItemTable());
    const beforeSig = (opts && typeof opts.beforeSig === 'string') ? opts.beforeSig : '';
    const deletedKeys = (opts && Array.isArray(opts.deletedKeys)) ? opts.deletedKeys : [];
    const rowKeySet = (t) => {
      const s = new Set();
      if (!t || !Array.isArray(t.rows)) return s;
      t.rows.forEach((r) => {
        const itm = String(normItmNum(r.itm) || '');
        const mat = normMat(r.matNorm || r.mat || '');
        if (mat) s.add(itm + '::' + mat);
      });
      return s;
    };
    const rowSig = (t) => (t && Array.isArray(t.rows))
      ? t.rows.map((r) => (r.itm || '') + ':' + (r.matNorm || '')).join('|')
      : '';
    const checkVirtualRemoved = (t) => {
      if (!t || !Array.isArray(t.rows) || deletedKeys.length === 0) return 0;
      const curKeys = rowKeySet(t);
      const sigChanged = beforeSig ? (rowSig(t) !== beforeSig) : false;
      if (!sigChanged && t.rows.length >= beforeCount) return 0;
      let gone = 0;
      for (let i = 0; i < deletedKeys.length; i++) {
        if (!curKeys.has(deletedKeys[i])) gone += 1;
      }
      return gone;
    };
    const start = Date.now();
    let idleSince = 0;
    while (Date.now() - start < 24000) {
      const busy = isSapBusy();
      if (busy) {
        idleSince = 0;
        emitStep2Beat('SAP deleting line...');
      } else {
        if (!idleSince) idleSince = Date.now();
      }
      if (!clickedYes) {
        if (clickDeleteConfirmYes()) {
          clickedYes = true;
          emitStep2Beat('Confirmed delete — syncing SAP...');
          await waitForSapReady(15000, 140, 'Deleting line...');
          continue;
        }
      }
      const curTbl = readTbl();
      if (curTbl && curTbl.rows.length < beforeCount) {
        await waitForSapReady(6000, 80);
        const afterTbl = readTbl() || curTbl;
        return { shrunk: true, virtualBackfill: false, clickedYes, removedCount: Math.max(1, beforeCount - afterTbl.rows.length), tbl: afterTbl };
      }
      // Virtual 8-row SAP grid (9+ lines): deleting a row immediately pulls row 9+ up into the 8-row viewport so rows.length stays 8!
      if (curTbl && (clickedYes || (!busy && idleSince && Date.now() - idleSince > 380))) {
        const goneCnt = checkVirtualRemoved(curTbl);
        if (goneCnt > 0) {
          await waitForSapReady(6000, 80);
          const afterTbl = readTbl() || curTbl;
          const afterGone = checkVirtualRemoved(afterTbl);
          const visShrink = Math.max(0, beforeCount - afterTbl.rows.length);
          return {
            shrunk: true,
            virtualBackfill: visShrink === 0,
            clickedYes,
            removedCount: Math.max(visShrink, afterGone || goneCnt),
            tbl: afterTbl,
          };
        }
      }
      if (!busy && idleSince && Date.now() - idleSince > 5500) break;
      await delay(100);
    }
    const finalTbl = readTbl();
    const visShrinkFinal = finalTbl ? (beforeCount - finalTbl.rows.length) : 0;
    const goneFinal = finalTbl ? checkVirtualRemoved(finalTbl) : 0;
    return {
      shrunk: Boolean(finalTbl && (visShrinkFinal > 0 || goneFinal > 0)),
      virtualBackfill: visShrinkFinal <= 0 && goneFinal > 0,
      clickedYes,
      removedCount: Math.max(0, visShrinkFinal, goneFinal),
      tbl: finalTbl,
    };
  }

  async function editQtyCellSafely(rowObj, targetQty, qtyRect, pressEnter, clearBlankIfZero) {
    if (!(clearBlankIfZero && targetQty === 0) && !Number.isNaN(rowObj.delivQty) && Math.abs(rowObj.delivQty - targetQty) < 0.001) {
      return { ok: true, state: 'OK (' + targetQty + ')', skipped: true };
    }
    const findEditableQtyInput = () => {
      const connectedCell = (rowObj.qtyCell && rowObj.qtyCell.isConnected !== false) ? rowObj.qtyCell : null;
      let cand = connectedCell && connectedCell.tagName === 'INPUT'
        ? connectedCell
        : (connectedCell && connectedCell.querySelector ? connectedCell.querySelector('input') : null);
      if (cand && (cand.isConnected === false || isForbiddenQtyInput(cand, qtyRect))) cand = null;
      if (!cand && document.activeElement && document.activeElement.tagName === 'INPUT') {
        const ae = document.activeElement;
        const ar = ae.getBoundingClientRect();
        if (ae.isConnected !== false && !isForbiddenQtyInput(ae, qtyRect) && Math.abs((ar.top + ar.height / 2) - rowObj.rowMidY) <= 18) {
          cand = ae;
        }
      }
      if (!cand && rowObj.tr && rowObj.tr.isConnected !== false && rowObj.tr.querySelectorAll) {
        const trInputs = rowObj.tr.querySelectorAll('input:not([type="checkbox"])');
        for (let k = 0; k < trInputs.length; k++) {
          const ti = trInputs[k];
          if (!isForbiddenQtyInput(ti, qtyRect)) { cand = ti; break; }
        }
      }
      // Geometric live-DOM fallback: catches SAP WebGUI LightSpeed floating/replaced inputs mounted outside stale tr/qtyCell
      if (!cand && qtyRect && typeof rowObj.rowMidY === 'number') {
        const allInputs = document.querySelectorAll('input:not([type="checkbox"]):not([type="radio"]):not([type="hidden"])');
        for (let k = 0; k < allInputs.length; k++) {
          const ai = allInputs[k];
          if (!isVisible(ai)) continue;
          const ar = ai.getBoundingClientRect();
          if (Math.abs((ar.top + ar.height / 2) - rowObj.rowMidY) > 16) continue;
          if (!isForbiddenQtyInput(ai, qtyRect)) { cand = ai; break; }
        }
      }
      return cand;
    };
    const findLiveBandDisplayText = () => {
      if (rowObj.qtyCell && rowObj.qtyCell.isConnected !== false) {
        return getCellDisplayText(rowObj.qtyCell);
      }
      if (qtyRect && typeof rowObj.rowMidY === 'number') {
        const cells = document.querySelectorAll('td, [role="gridcell"], span, div, bdi');
        for (let k = 0; k < cells.length; k++) {
          const el = cells[k];
          if ((hudEl && hudEl.contains(el)) || !isVisible(el)) continue;
          if (el.children && el.children.length > 2) continue;
          const r = el.getBoundingClientRect();
          if (Math.abs((r.top + r.height / 2) - rowObj.rowMidY) > 15) continue;
          const cx = r.left + r.width / 2;
          if (cx < qtyRect.left - 3 || cx > qtyRect.right + 44) continue;
          const txt = getCellDisplayText(el);
          if (txt && !isDateOrTimeText(txt)) return txt;
        }
      }
      return '';
    };

    let inp = findEditableQtyInput();
    if (!inp) {
      const baseCell = (rowObj.qtyCell && rowObj.qtyCell.isConnected !== false) ? rowObj.qtyCell : null;
      const clickTarget = (baseCell && baseCell.querySelector ? baseCell.querySelector('span, div') : null) || baseCell;
      if (clickTarget) sapClick(clickTarget);
      const cellStart = Date.now();
      let tries = 0;
      let idleWait = 0;
      while (Date.now() - cellStart < 12000) {
        const busy = isSapBusy();
        if (busy) {
          idleWait = 0;
          emitStep2Beat('Opening qty cell...');
        } else {
          idleWait += 120;
        }
        await delay(120);
        inp = findEditableQtyInput();
        if (inp) break;
        tries++;
        if (!busy && (tries === 3 || tries === 6 || tries === 10)) {
          const rr = (clickTarget && clickTarget.isConnected !== false && isVisible(clickTarget))
            ? clickTarget.getBoundingClientRect()
            : (baseCell && isVisible(baseCell) ? baseCell.getBoundingClientRect() : null);
          const cx = rr ? (rr.left + Math.min(rr.width / 2, 28)) : (qtyRect ? qtyRect.left + Math.min(qtyRect.width / 2, 28) : -1);
          const cy = rr ? (rr.top + rr.height / 2) : rowObj.rowMidY;
          if (cx >= 0 && typeof cy === 'number') {
            const hit = sapClickPoint(cx, cy);
            if (tries >= 6 && hit && hit.dispatchEvent) {
              try { hit.dispatchEvent(new MouseEvent('dblclick', { bubbles: true, cancelable: true, view: window, clientX: cx, clientY: cy })); } catch (e) {}
            }
          }
        }
        if (!busy && idleWait >= 2000) break;
      }
    }

    if (!inp) {
      if (rowObj.qtyCell && rowObj.qtyCell.isConnected !== false) flashEl(rowObj.qtyCell, '#d97706');
      return { ok: false, state: 'MANUAL EDIT (cell locked)' };
    }

    const writeVal = (clearBlankIfZero && targetQty === 0) ? '' : String(targetQty);
    const readActualCellQty = () => {
      const liveInp = findEditableQtyInput();
      const raw = liveInp && typeof liveInp.value === 'string'
        ? liveInp.value.trim()
        : findLiveBandDisplayText();
      return { raw, num: parseSapQty(raw), liveInp };
    };
    const isAppliedCorrectly = (chk) => {
      if (clearBlankIfZero && targetQty === 0) {
        return !chk.raw || chk.raw === '' || (!Number.isNaN(chk.num) && Math.abs(chk.num) <= 0.001);
      }
      if (!Number.isNaN(chk.num)) return Math.abs(chk.num - targetQty) <= 0.001;
      return false;
    };
    const commitQtyInCell = async (targetInp, shouldEnter) => {
      const setter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value');
      const setRaw = (node, v) => {
        if (setter && setter.set) setter.set.call(node, String(v));
        else node.value = String(v);
      };
      try { targetInp.focus(); } catch (e) {}
      try { targetInp.select(); } catch (e) {}
      setRaw(targetInp, '');
      targetInp.dispatchEvent(new Event('input', { bubbles: true }));
      setRaw(targetInp, writeVal);
      targetInp.dispatchEvent(new Event('input', { bubbles: true }));
      targetInp.dispatchEvent(new Event('change', { bubbles: true }));
      if (shouldEnter) {
        await delay(50);
        const liveNode = (targetInp.isConnected !== false ? targetInp : findEditableQtyInput()) || targetInp;
        try { liveNode.focus(); } catch (e) {}
        const opts = { key: 'Enter', code: 'Enter', keyCode: 13, which: 13, bubbles: true, cancelable: true };
        liveNode.dispatchEvent(new KeyboardEvent('keydown', opts));
        liveNode.dispatchEvent(new KeyboardEvent('keypress', opts));
        liveNode.dispatchEvent(new KeyboardEvent('keyup', opts));
      } else {
        targetInp.dispatchEvent(new Event('blur', { bubbles: true }));
      }
    };

    await commitQtyInCell(inp, Boolean(pressEnter !== false));
    flashEl(inp, '#059669');
    if (pressEnter !== false) {
      await waitForSapReady(16000, 160, 'SAP updating qty...');
      let verify = readActualCellQty();
      if (!isAppliedCorrectly(verify)) {
        emitStep2Beat('SAP re-syncing qty (' + (writeVal === '' ? '0' : writeVal) + ')...');
        await waitForSapReady(10000, 180, 'Settling cell before confirm...');
        verify = readActualCellQty();
        if (!isAppliedCorrectly(verify)) {
          const retryInp = verify.liveInp || findEditableQtyInput();
          if (retryInp) {
            await commitQtyInCell(retryInp, true);
            await waitForSapReady(16000, 200, 'Confirming qty update with SAP...');
            verify = readActualCellQty();
            if (!isAppliedCorrectly(verify) && verify.raw && (!Number.isNaN(verify.num) || (clearBlankIfZero && targetQty === 0))) {
              if (rowObj.qtyCell && rowObj.qtyCell.isConnected !== false) flashEl(rowObj.qtyCell, '#dc2626');
              return { ok: false, state: 'SAP QTY MISMATCH (' + verify.raw + ')' };
            }
          }
        }
      }
    } else {
      await delay(90);
    }
    return { ok: true, state: (writeVal === '' ? 'CLEARED' : 'SET ' + targetQty) };
  }

  function normSoKeyClient(raw) {
    const s = String(raw || '').trim().toUpperCase();
    if (!s) return '';
    return /^\\d+$/.test(s) ? (s.replace(/^0+/, '') || '0') : s;
  }

  function getSplitObdTagClient(orderObj) {
    if (!orderObj) return '';
    const tot = Number(orderObj.splitTotal || 1);
    if (tot <= 1) return '';
    const idx = Math.max(1, Number(orderObj.splitIndex || 1));
    return 'OBD' + idx + 'OF' + tot;
  }
  function makeSkuLedgerKeyClient(demandId, salesOrder, matCode, itemNo, splitTag, drCode) {
    const d = String(demandId || '').trim().toUpperCase();
    const s = normSoKeyClient(salesOrder);
    const m = stripMatSuffix(matCode);
    const itm = normItmNum(itemNo);
    const dr = String(drCode || '').trim().toUpperCase();
    const st = splitTag ? ('||' + String(splitTag).trim().toUpperCase()) : '';
    if (itm > 0) return d + '||' + s + '||' + m + '||' + itm + st;
    if (dr) return d + '||' + s + '||' + m + '||DR:' + dr + st;
    return d + '||' + s + '||' + m + st;
  }

  function findLedgerEntryForLine(job, ln) {
    const ledger = currentState.skuLedger;
    if (!ledger || typeof ledger !== 'object' || !job || !ln) return null;
    const splitTag = getSplitObdTagClient(job.order);
    const wantD = String(job.truck.demandId || '').trim().toUpperCase();
    const wantS = normSoKeyClient(job.order.salesOrder);
    const wantM = stripMatSuffix(ln.materialCode);
    const wantItm = normItmNum(ln.itemNo);
    const wantDr = String((job.order && job.order.drCode) || '').trim().toUpperCase();

    if (splitTag) {
      if (wantItm > 0) {
        const ksExact = makeSkuLedgerKeyClient(wantD, wantS, wantM, wantItm, splitTag);
        if (ledger[ksExact]) return ledger[ksExact];
      }
      if (wantDr) {
        const ksDr = makeSkuLedgerKeyClient(wantD, wantS, wantM, 0, splitTag, wantDr);
        if (ledger[ksDr]) return ledger[ksDr];
      }
      const ksBase = makeSkuLedgerKeyClient(wantD, wantS, wantM, 0, splitTag);
      const eKsBase = ledger[ksBase];
      if (eKsBase) {
        const eItmS = normItmNum(eKsBase.itemNo);
        const eDrS = String(eKsBase.drCode || '').trim().toUpperCase();
        if (!(wantItm > 0 && eItmS > 0 && eItmS !== wantItm) && !(wantDr && eDrS && eDrS !== wantDr)) return eKsBase;
      }
      return null;
    }

    // 1. Exact SAP Item No match (e.g. POS4209 #70 vs POS0244 #40 vs POS4168 #20 on same SO!)
    if (wantItm > 0) {
      const kExact = makeSkuLedgerKeyClient(wantD, wantS, wantM, wantItm);
      const eExact = ledger[kExact];
      if (eExact && !eExact.isSplitSlice) {
        const eDrExact = String(eExact.drCode || '').trim().toUpperCase();
        if (!wantDr || !eDrExact || eDrExact === wantDr) return eExact;
      }
    }
    // 2. Exact DR-scoped match (when itemNo is missing on either side)
    if (wantDr) {
      const kDr = makeSkuLedgerKeyClient(wantD, wantS, wantM, 0, '', wantDr);
      const eDrMatch = ledger[kDr];
      if (eDrMatch && !eDrMatch.isSplitSlice) {
        const eItmDr = normItmNum(eDrMatch.itemNo);
        if (wantItm === 0 || eItmDr === 0 || eItmDr === wantItm) return eDrMatch;
      }
    }
    // 3. Base legacy key — STRICTLY reject if itemNo or drCode conflicts!
    const kBase = makeSkuLedgerKeyClient(wantD, wantS, wantM, 0);
    const eBase = ledger[kBase];
    if (eBase && !eBase.isSplitSlice) {
      const eItmB = normItmNum(eBase.itemNo);
      const eDrB = String(eBase.drCode || '').trim().toUpperCase();
      const itmConflict = wantItm > 0 && eItmB > 0 && eItmB !== wantItm;
      const drConflict = Boolean(wantDr && eDrB && eDrB !== wantDr);
      if (!itmConflict && !drConflict && (wantItm === 0 || eItmB === wantItm || (wantDr && eDrB === wantDr))) {
        return eBase;
      }
    }

    // 4. Full scan with STRICT non-conflict guard (NEVER return another party's or another item's DONE entry!)
    const keys = Object.keys(ledger);
    let drMatch = null;
    let legacyBlank = null;
    for (let i = 0; i < keys.length; i++) {
      const e = ledger[keys[i]];
      if (!e || e.isSplitSlice) continue;
      if (String(e.demandId || '').trim().toUpperCase() !== wantD) continue;
      if (normSoKeyClient(e.salesOrder) !== wantS) continue;
      if (stripMatSuffix(e.materialNorm || e.materialCode) !== wantM) continue;
      const eItm = normItmNum(e.itemNo);
      const eDr = String(e.drCode || '').trim().toUpperCase();
      if (wantItm > 0 && eItm > 0 && eItm !== wantItm) continue;
      if (wantDr && eDr && eDr !== wantDr) continue;
      if (wantItm > 0 && eItm === wantItm) return e;
      if (wantDr && eDr === wantDr && !drMatch) drMatch = e;
      if (wantItm === 0 && !wantDr && eItm === 0 && !eDr && !legacyBlank) legacyBlank = e;
    }
    return drMatch || legacyBlank;
  }

  function getBalanceEntriesFromLedger() {
    const ledger = currentState.skuLedger;
    if (!ledger || typeof ledger !== 'object') return [];
    return Object.keys(ledger)
      .map((k) => ledger[k])
      .filter((e) => e && !e.isSplitSlice && Number(e.remainingQty || 0) > 0.001)
      .sort((a, b) => Number(b.updatedAt || 0) - Number(a.updatedAt || 0));
  }

  function isReObdOverrideArchive(demandId) {
    const dUp = String(demandId || '').trim().toUpperCase();
    if (!dUp) return false;
    if (manualReObdDemands[dUp]) return true;
    const sig = currentState.reObdDemands && currentState.reObdDemands[dUp];
    return Boolean(sig && sig.forceOverrideArchive);
  }

  function getEffectiveLineDemandQtyClient(ln, led) {
    const baseQ = Math.round((Number((ln && (ln.origDemandQty !== undefined ? ln.origDemandQty : ln.qty)) || 0)) * 1000) / 1000;
    if (ln && ln.origDemandQty === undefined && led && Number(led.demandQty || 0) > Number(ln.qty || 0)) {
      const p = Math.max(0, Number(led.punchedQty || 0));
      if (Math.abs((Number(ln.qty || 0) + p) - Number(led.demandQty || 0)) <= 0.01) {
        return Math.round(Number(led.demandQty || 0) * 1000) / 1000;
      }
    }
    return baseQ;
  }

  function isLineLockedDoneClient(job, ln, led, ignoreDone) {
    if (!ignoreDone || !job || !ln) return false;
    const dUp = String((job.truck && job.truck.demandId) || '').trim().toUpperCase();
    if (isReObdOverrideArchive(dUp)) return false;
    if (ln.linePunched) return true;
    const origDemand = getEffectiveLineDemandQtyClient(ln, led);
    const punched = led ? Math.max(0, Number(led.punchedQty || 0)) : 0;
    const rem = Math.round((origDemand - punched) * 1000) / 1000;
    return Boolean((led && led.lastStatus === 'DONE') || (punched > 0 && rem <= 0.001));
  }

  function getBalanceGroupsFromLedger() {
    const entries = getBalanceEntriesFromLedger();
    const truckMap = {};
    const trucks = [];
    for (let i = 0; i < entries.length; i++) {
      const e = entries[i];
      const dKey = String(e.demandId || 'NO_DEMAND').trim().toUpperCase();
      let tg = truckMap[dKey];
      if (!tg) {
        tg = {
          demandId: e.demandId || dKey,
          vehicleNo: e.vehicleNo || '',
          totalRemainingBags: 0,
          ordersMap: {},
          orders: [],
        };
        truckMap[dKey] = tg;
        trucks.push(tg);
      }
      if (!tg.vehicleNo && e.vehicleNo) tg.vehicleNo = e.vehicleNo;
      const soKey = normSoKeyClient(e.salesOrder) || String(e.salesOrder || '');
      let og = tg.ordersMap[soKey];
      if (!og) {
        og = {
          salesOrder: e.salesOrder || '',
          drCode: e.drCode || '',
          partyName: e.partyName || '',
          remainingBags: 0,
          lines: [],
        };
        tg.ordersMap[soKey] = og;
        tg.orders.push(og);
      }
      const rem = Math.round((Number(e.remainingQty || 0)) * 1000) / 1000;
      og.lines.push(e);
      og.remainingBags = Math.round((og.remainingBags + rem) * 100) / 100;
      tg.totalRemainingBags = Math.round((tg.totalRemainingBags + rem) * 100) / 100;
    }
    return trucks;
  }

  function jobHasBalanceInLedger(job) {
    if (!job || !job.order || !Array.isArray(job.order.lines) || job.order.lines.length === 0) return false;
    if (isJobFullyDoneInLedger(job)) return false;
    return job.order.lines.some((ln) => {
      const e = findLedgerEntryForLine(job, ln);
      if (!e || e.isSplitSlice) return false;
      if (ln.linePunched && !isReObdOverrideArchive(job.truck && job.truck.demandId)) return false;
      return Number(e.remainingQty || 0) > 0.001;
    });
  }

  function findNextBalanceSlot(afterTi, afterOi, includeCurrent, onlyDemandId) {
    const q = currentState.queue;
    if (!q || !Array.isArray(q.trucks) || q.trucks.length === 0) return null;
    const wantD = onlyDemandId ? String(onlyDemandId).trim().toUpperCase() : '';
    for (let ti = Math.max(0, Number(afterTi) || 0); ti < q.trucks.length; ti++) {
      const tr = q.trucks[ti];
      if (!tr) continue;
      if (wantD && String(tr.demandId || '').trim().toUpperCase() !== wantD) continue;
      const ords = Array.isArray(tr.orders) ? tr.orders : [];
      const startOi = ti === Math.max(0, Number(afterTi) || 0)
        ? Math.max(0, (Number(afterOi) || 0) + (includeCurrent ? 0 : 1))
        : 0;
      for (let oi = startOi; oi < ords.length; oi++) {
        if (jobHasBalanceInLedger({ ti, oi, truck: tr, order: ords[oi] })) {
          return { ti, oi };
        }
      }
    }
    return null;
  }

  function isJobFullyDoneInLedger(job) {
    if (!job || !job.order || !Array.isArray(job.order.lines) || job.order.lines.length === 0) return false;
    const isSplit = Boolean(job.order.splitTotal && job.order.splitTotal > 1);
    const ignoreDone = isSplit || currentState.ignoreDoneSku !== false;
    if (!ignoreDone) return false;
    return job.order.lines.every((ln) => {
      const e = findLedgerEntryForLine(job, ln);
      return isLineLockedDoneClient(job, ln, e, true);
    });
  }

  function captureVerifiedPlanForLedger(job, workPlanObj, varianceLines) {
    if (!job || !workPlanObj) return;
    const isSplit = Boolean(job.order && job.order.splitTotal && job.order.splitTotal > 1);
    const splitObdTag = getSplitObdTagClient(job.order);
    const varByMk = {};
    if (Array.isArray(varianceLines)) {
      varianceLines.forEach((vl) => {
        if (vl && vl.mk) varByMk[vl.mk] = vl;
      });
    }
    const lines = [];
    const autoVar = [];
    job.order.lines.forEach((ln) => {
      const mk = normMat(ln.materialCode);
      const wp = workPlanObj[mk];
      const led = findLedgerEntryForLine(job, ln);
      const origDemand = getEffectiveLineDemandQtyClient(ln, led);
      const punchedNow = (wp && wp.checked && Number(wp.qty) > 0) ? Math.round(Number(wp.qty) * 1000) / 1000 : 0;
      const vMeta = varByMk[mk] || null;
      lines.push({
        demandId: job.truck.demandId || '',
        vehicleNo: job.truck.vehicleNo || '',
        salesOrder: job.order.salesOrder || '',
        drCode: job.order.drCode || '',
        partyName: job.order.partyName || '',
        itemNo: ln.itemNo || '',
        materialCode: ln.materialCode || '',
        origDemandQty: origDemand,
        punchedNow,
        isSplitSlice: isSplit,
        splitObdTag,
        varianceReason: vMeta ? vMeta.reason : '',
        varianceNote: vMeta ? vMeta.note : '',
      });
      const shortQ = Math.round((origDemand - punchedNow) * 1000) / 1000;
      if (shortQ > 0.001) {
        autoVar.push({
          mk,
          itemNo: ln.itemNo || '',
          materialCode: String(ln.materialCode || '').toUpperCase(),
          demandQty: origDemand,
          punchedQty: punchedNow,
          shortQty: shortQ,
          reason: (vMeta && vMeta.reason) ? vMeta.reason : (punchedNow <= 0.001 ? 'SKIPPED_OR_ZERO' : 'PARTIAL_ATP'),
          note: (vMeta && vMeta.note) ? vMeta.note : ('Demand ' + origDemand + ' vs OBD ' + punchedNow),
        });
      }
    });
    lastVerifiedPlan = {
      jobKey: getJobKey(job),
      demandId: job.truck.demandId || '',
      salesOrder: job.order.salesOrder || '',
      lines,
      varianceLines: autoVar,
      committed: false,
      ts: Date.now(),
    };
    try {
      sessionStorage.setItem('gd_vl01n_last_verified_plan_v81', JSON.stringify(lastVerifiedPlan));
    } catch (e) {}
  }

  function commitVerifiedPlanToLedger(obdNo) {
    const job = getActiveJob();
    if (!job) return;
    const jk = getJobKey(job);
    if (!jk || committedJobKeys[jk]) return;
    let safeObdNo = String(obdNo || '').trim().toUpperCase();
    if (safeObdNo && capturedObdsSeen[safeObdNo] && capturedObdsSeen[safeObdNo].jobKey && capturedObdsSeen[safeObdNo].jobKey !== jk) {
      safeObdNo = '';
    }
    // STRICT v8.4 LOCK: NEVER mark a job DONE / PARTIAL or commit punchedQty without a real OBD number!
    if (!safeObdNo) {
      try { console.warn('[GD VL01N] Blocked ledger commit without real OBD for', jk); } catch (e) {}
      return false;
    }
    if (!lastVerifiedPlan || lastVerifiedPlan.jobKey !== jk) {
      try {
        const rawPlan = sessionStorage.getItem('gd_vl01n_last_verified_plan_v81');
        if (rawPlan) {
          const parsedPlan = JSON.parse(rawPlan);
          if (parsedPlan && parsedPlan.jobKey === jk && !parsedPlan.committed && (Date.now() - Number(parsedPlan.ts || 0)) < 1800000) {
            lastVerifiedPlan = parsedPlan;
          }
        }
      } catch (e) {}
    }
    const splitTagNow = getSplitObdTagClient(job.order);
    let payloadLines = [];
    if (lastVerifiedPlan && !lastVerifiedPlan.committed && lastVerifiedPlan.jobKey === jk) {
      lastVerifiedPlan.committed = true;
      payloadLines = lastVerifiedPlan.lines.slice();
      try {
        sessionStorage.removeItem('gd_vl01n_last_verified_plan_v81');
      } catch (e) {}
    } else if ((splitTagNow || safeObdNo) && Array.isArray(job.order.lines) && job.order.lines.length > 0) {
      payloadLines = job.order.lines.map((ln) => {
        const led = findLedgerEntryForLine(job, ln);
        const origDemand = getEffectiveLineDemandQtyClient(ln, led);
        return {
          demandId: job.truck.demandId || '',
          vehicleNo: job.truck.vehicleNo || '',
          salesOrder: job.order.salesOrder || '',
          drCode: job.order.drCode || '',
          partyName: job.order.partyName || '',
          itemNo: ln.itemNo || '',
          materialCode: ln.materialCode || '',
          origDemandQty: origDemand,
          punchedNow: origDemand,
          isSplitSlice: Boolean(splitTagNow),
          splitObdTag: splitTagNow || '',
        };
      });
    }
    if (payloadLines.length === 0) return false;
    committedJobKeys[jk] = safeObdNo;
    obdNo = safeObdNo;
    const nextLedger = Object.assign({}, currentState.skuLedger || {});
    const nowTs = Date.now();
    const detectedVariances = [];
    payloadLines.forEach((ln) => {
      const splitTag = ln.splitObdTag ? String(ln.splitObdTag).trim().toUpperCase() : '';
      const key = makeSkuLedgerKeyClient(ln.demandId, ln.salesOrder, ln.materialCode, ln.itemNo, splitTag, ln.drCode);
      const prev = nextLedger[key] || {
        key,
        demandId: ln.demandId,
        vehicleNo: ln.vehicleNo,
        salesOrder: ln.salesOrder,
        drCode: ln.drCode,
        partyName: ln.partyName,
        itemNo: ln.itemNo,
        materialCode: String(ln.materialCode || '').toUpperCase(),
        materialNorm: stripMatSuffix(ln.materialCode),
        splitObdTag: splitTag,
        isSplitSlice: Boolean(ln.isSplitSlice || splitTag),
        demandQty: ln.origDemandQty,
        punchedQty: 0,
        remainingQty: ln.origDemandQty,
        obds: [],
        lastStatus: 'PENDING',
        updatedAt: nowTs,
      };
      const demandQty = Math.max(Number(prev.demandQty) || 0, Number(ln.origDemandQty) || 0);
      const punchedNow = Number(ln.punchedNow) > 0 ? Number(ln.punchedNow) : (splitTag ? demandQty : 0);
      const nextPunched = Math.round(((Number(prev.punchedQty) || 0) + punchedNow) * 1000) / 1000;
      const nextRem = Math.max(0, Math.round((demandQty - nextPunched) * 1000) / 1000);
      const obds = Array.isArray(prev.obds) ? prev.obds.slice() : [];
      if (obdNo && obds.indexOf(obdNo) === -1) obds.push(obdNo);
      nextLedger[key] = Object.assign({}, prev, {
        demandQty,
        punchedQty: nextPunched,
        remainingQty: nextRem,
        obds,
        splitObdTag: splitTag,
        isSplitSlice: Boolean(ln.isSplitSlice || splitTag),
        lastStatus: nextRem <= 0.001 && nextPunched > 0 ? 'DONE' : (nextPunched > 0 ? 'PARTIAL' : 'PENDING'),
        updatedAt: nowTs,
      });

      const lineDemand = Number(ln.origDemandQty) || 0;
      const linePunched = Math.round(Number(ln.punchedNow || 0) * 1000) / 1000;
      const lineShort = Math.round((lineDemand - linePunched) * 1000) / 1000;
      if (lineShort > 0.001) {
        const vKey = [ln.demandId || '', ln.salesOrder || '', ln.materialCode || '', ln.itemNo || '', obdNo || ('NOOBD_' + nowTs)].join('|');
        const reasonCode = ln.varianceReason || (linePunched <= 0.001 ? 'ZERO_DROPPED' : 'SAP_ATP_PARTIAL');
        detectedVariances.push({
          key: vKey,
          demandId: ln.demandId || '',
          vehicleNo: ln.vehicleNo || '',
          salesOrder: ln.salesOrder || '',
          drCode: ln.drCode || '',
          partyName: ln.partyName || '',
          itemNo: ln.itemNo || '',
          materialCode: String(ln.materialCode || '').toUpperCase(),
          obdNo: obdNo || '',
          demandQty: lineDemand,
          punchedQty: linePunched,
          shortQty: lineShort,
          reason: reasonCode,
          note: ln.varianceNote || ('Demand ' + lineDemand + ' vs OBD ' + linePunched + ' (-' + lineShort + ')'),
          ack: false,
          at: nowTs,
        });
      }
    });
    currentState.skuLedger = nextLedger;
    activeSoLinesKey = '';
    if (detectedVariances.length > 0) {
      const curV = Array.isArray(currentState.varianceLog) ? currentState.varianceLog.slice() : [];
      detectedVariances.forEach((dv) => {
        const idx = curV.findIndex((x) => x && x.key === dv.key);
        if (idx >= 0) curV[idx] = dv;
        else curV.unshift(dv);
      });
      currentState.varianceLog = curV.slice(0, 250);
      const totShortBags = Math.round(detectedVariances.reduce((s, x) => s + Number(x.shortQty || 0), 0) * 100) / 100;
      lastVarianceAlert = {
        vehicleNo: job.truck.vehicleNo || '',
        salesOrder: job.order.salesOrder || '',
        obdNo: obdNo || '',
        count: detectedVariances.length,
        shortBags: totShortBags,
        summary: detectedVariances.map((x) => x.materialCode + ': ' + x.punchedQty + '/' + x.demandQty + ' (-' + x.shortQty + ')').join(', '),
        at: nowTs,
      };
      send({ type: 'RECORD_VARIANCE_ENTRIES', entries: detectedVariances });
      notifyBotEvent(
        'warn',
        '⚠ Kam Qty OBD: ' + (obdNo || job.order.salesOrder),
        (job.truck.vehicleNo || '') + ' · ' + detectedVariances.length + ' line(s) short (-' + totShortBags + ' bags): ' + lastVarianceAlert.summary
      );
    }
    if (Array.isArray(currentState.skippedLog) && currentState.skippedLog.length > 0) {
      const doneSo = job.order.salesOrder || '';
      const doneD = job.truck.demandId || '';
      const doneDr = job.order.drCode || '';
      const doneJobId = job.order.jobId || '';
      currentState.skippedLog = currentState.skippedLog.filter((sk) => !isSkipEntryForJob(sk, doneD, doneSo, doneDr, doneJobId));
      send({ type: 'REMOVE_SKIPPED_ORDER', demandId: doneD, salesOrder: doneSo, drCode: doneDr, jobId: doneJobId });
    }
    send({ type: 'RECORD_SKU_PUNCH', lines: payloadLines, obdNo: obdNo });
    return true;
  }

  function computeJobPlanSig(job) {
    if (!job || !job.order || !Array.isArray(job.order.lines)) return '';
    const dUp = String((job.truck && job.truck.demandId) || '').trim().toUpperCase();
    const reFlag = (isReObdOverrideArchive(dUp) ? '1' : '0') + ':' + (currentState.ignoreDoneSku !== false ? '1' : '0');
    const drTag = String((job.order && job.order.drCode) || '').trim().toUpperCase();
    return job.order.lines
      .map((ln) => {
        const led = findLedgerEntryForLine(job, ln);
        const lTag = led ? (led.lastStatus + ':' + led.punchedQty + ':' + led.remainingQty) : 'none';
        return normMat(ln.materialCode) + ':' + (Math.round((Number(ln.origDemandQty || ln.qty) || 0) * 1000) / 1000) + ':' + normItmNum(ln.itemNo) + ':' + (ln.linePunched ? 'P' : 'O') + ':' + lTag;
      })
      .sort()
      .join('|') + '||' + drTag + '||' + (job.order.splitIndex || 1) + '/' + (job.order.splitTotal || 1) + '||' + reFlag;
  }

  function ensureLineSelectionsForJob(job) {
    if (!job) return {};
    const jobKey = getJobKey(job);
    const planSig = computeJobPlanSig(job);
    if (!lineSelections[jobKey] || lineSelectionSigs[jobKey] !== planSig) {
      const map = {};
      const isSplitJob = Boolean(job.order && Number(job.order.splitTotal || 1) > 1);
      const ignoreDone = isSplitJob || currentState.ignoreDoneSku !== false;
      const dUp = String((job.truck && job.truck.demandId) || '').trim().toUpperCase();
      const manualForce = isReObdOverrideArchive(dUp);
      job.order.lines.forEach((ln) => {
        const mk = normMat(ln.materialCode);
        const led = ignoreDone ? findLedgerEntryForLine(job, ln) : null;
        const origDemand = getEffectiveLineDemandQtyClient(ln, led);
        const alreadyPunched = (led && !manualForce) ? Math.max(0, Number(led.punchedQty || 0)) : 0;
        const rem = Math.round((origDemand - alreadyPunched) * 1000) / 1000;
        const obdDoneList = (led && Array.isArray(led.obds) && led.obds.length > 0)
          ? led.obds
          : (ln.lineObdNo ? [ln.lineObdNo] : []);
        if (isLineLockedDoneClient(job, ln, led, ignoreDone)) {
          map[mk] = {
            checked: false,
            qty: 0,
            origQty: 0,
            fullDemandQty: origDemand,
            alreadyPunched: alreadyPunched > 0 ? alreadyPunched : origDemand,
            remainingQty: 0,
            ledgerState: 'DONE',
            obds: obdDoneList,
            itm: ln.itemNo || '',
            mat: ln.materialCode,
            openQty: ln.openQty || origDemand,
            isPartial: Boolean(ln.isPartial),
            source: 'queue',
          };
        } else if (ignoreDone && !manualForce && led && (alreadyPunched > 0 || Number(led.remainingQty || 0) > 0.001) && rem > 0.001) {
          map[mk] = {
            checked: true,
            qty: rem,
            origQty: rem,
            fullDemandQty: origDemand,
            alreadyPunched,
            remainingQty: rem,
            ledgerState: 'PARTIAL',
            obds: obdDoneList,
            itm: ln.itemNo || '',
            mat: ln.materialCode,
            openQty: ln.openQty || origDemand,
            isPartial: true,
            source: 'queue',
          };
        } else {
          map[mk] = {
            checked: true,
            qty: origDemand,
            origQty: origDemand,
            fullDemandQty: origDemand,
            alreadyPunched: 0,
            remainingQty: origDemand,
            ledgerState: 'PENDING',
            obds: [],
            itm: ln.itemNo || '',
            mat: ln.materialCode,
            openQty: ln.openQty || origDemand,
            isPartial: Boolean(ln.isPartial),
            source: 'queue',
          };
        }
      });
      lineSelections[jobKey] = map;
      lineSelectionSigs[jobKey] = planSig;
    }
    return lineSelections[jobKey];
  }

  function resetLineSelectionsForJob(job) {
    if (!job) return;
    const jobKey = getJobKey(job);
    const cur = lineSelections[jobKey];
    if (!cur) return;
    const dUp = String((job.truck && job.truck.demandId) || '').trim().toUpperCase();
    const manualForce = isReObdOverrideArchive(dUp);
    let changed = false;
    Object.keys(cur).forEach((mk) => {
      const item = cur[mk];
      if (item && item.source === 'queue') {
        if (item.ledgerState === 'DONE' && currentState.ignoreDoneSku !== false && !manualForce) {
          item.checked = false;
          item.qty = 0;
        } else {
          item.checked = true;
          if (typeof item.origQty === 'number') item.qty = item.origQty;
        }
        changed = true;
      }
    });
    if (changed) activeSoLinesKey = '';
  }

  function scanSapLinesIntoPanel() {
    const job = getActiveJob();
    if (!job) return { ok: false, msg: 'No active SO in queue.' };
    const tbl = detectItemTable();
    if (!tbl || tbl.rows.length === 0) {
      return { ok: false, msg: 'All Items table not visible on this screen.' };
    }
    const jobKey = getJobKey(job);
    const queueMap = {};
    job.order.lines.forEach((ln) => { queueMap[normMat(ln.materialCode)] = ln; });

    const nextSel = {};
    const queueKeys = Object.keys(queueMap);
    const findQLine = (r) => {
      if (queueMap[r.matNorm]) return queueMap[r.matNorm];
      const matches = queueKeys.filter((k) => isMatMatch(k, r.matNorm));
      if (matches.length > 1 && normItmNum(r.itm) > 0) {
        const byItm = matches.find((k) => normItmNum(queueMap[k].itemNo) === normItmNum(r.itm));
        if (byItm) return queueMap[byItm];
      }
      return matches.length > 0 ? queueMap[matches[0]] : null;
    };
    tbl.rows.forEach((r) => {
      const qLine = findQLine(r);
      const existing = lineSelections[jobKey] && (lineSelections[jobKey][r.matNorm] || (qLine ? lineSelections[jobKey][normMat(qLine.materialCode)] : null));
      const qtyVal = existing ? existing.qty : (qLine ? qLine.qty : (!Number.isNaN(r.delivQty) ? r.delivQty : (!Number.isNaN(r.openQty) ? r.openQty : 0)));
      const checkedVal = existing ? existing.checked : Boolean(qLine || job.order.lines.length === 0);
      nextSel[r.matNorm] = {
        checked: checkedVal,
        qty: qtyVal,
        itm: r.itm || (qLine ? qLine.itemNo : ''),
        mat: r.mat,
        openQty: !Number.isNaN(r.openQty) ? r.openQty : (!Number.isNaN(r.delivQty) ? r.delivQty : qtyVal),
        isPartial: Boolean(qLine && qLine.isPartial),
        source: 'sap',
      };
    });
    lineSelections[jobKey] = nextSel;
    lineSelectionSigs[jobKey] = computeJobPlanSig(job);
    activeSoLinesKey = ''; // force panel checklist rebuild
    const report = tbl.rows.map((r) => {
      const qLine = findQLine(r);
      const tag = qLine ? (normMat(qLine.materialCode) === r.matNorm ? 'IN DEMAND' : 'IN DEMAND (' + qLine.materialCode + '*)') : 'EXTRA ON SO';
      return {
        mat: (r.itm ? r.itm + ' ' : '') + r.mat,
        qty: !Number.isNaN(r.delivQty) ? r.delivQty : 0,
        state: tag,
      };
    });
    return {
      ok: true,
      msg: 'Found ' + tbl.rows.length + ' live SAP line(s). Tick lines to PGI & edit qty.',
      sapLines: nextSel,
      soKey: jobKey,
      report,
    };
  }

  function findTabByPattern(regex, calKey) {
    if (calKey) {
      const cal = getCalEl(calKey);
      if (cal) return closestClickable(cal);
    }
    const tabs = document.querySelectorAll('div[role="tab"], span[role="tab"], td[role="tab"], a[role="tab"], [ct="TS"], [class*="lsTabStrip"], span, a, div');
    for (let i = 0; i < tabs.length; i++) {
      const el = tabs[i];
      if (hudEl && hudEl.contains(el)) continue;
      if (el.children.length > 2) continue;
      if (!isVisible(el)) continue;
      const t = (el.textContent || '').replace(/\\u00a0/g, ' ').replace(/\\s+/g, ' ').trim();
      if (t && t.length <= 28 && regex.test(t)) return closestClickable(el);
    }
    return null;
  }

  function isInsideItemDataRow(el) {
    if (!el || !el.closest) return false;
    const gridCell = el.closest('[role="gridcell"]');
    if (gridCell) {
      const gr = gridCell.closest('[role="row"]');
      if (gr && gr.querySelectorAll && gr.querySelectorAll('[role="gridcell"]').length >= 4) return true;
    }
    const tr = el.closest('tr');
    if (tr) {
      const tds = Array.from(tr.children || []).filter((c) => c.tagName === 'TD');
      if (tds.length >= 4) {
        const rowTxt = cleanHdrText(tr.textContent || '');
        if (/\\b(FG\\d{4,}|BAG|TAN|9\\d{3,})\\b/i.test(rowTxt)) return true;
      }
    }
    return false;
  }

  function findBatchSplitButton() {
    const cal = getCalEl('batchBtn');
    if (cal) {
      const calTarget = closestClickable(cal);
      if (calTarget && isVisible(calTarget) && !isInsideItemDataRow(calTarget)) return calTarget;
    }
    // Strictly prefer the BOTTOM TOOLBAR [Batch Split] text button — NEVER click the inline B.. / (+) icon inside a table row!
    const btns = document.querySelectorAll(SAP_BTN_SEL);
    const candidates = [];
    for (let i = 0; i < btns.length; i++) {
      const el = closestClickable(btns[i]);
      if (!el || (hudEl && hudEl.contains(el))) continue;
      if (!isVisible(el) || isButtonDisabled(el)) continue;
      if (isInsideItemDataRow(el)) continue;
      const visText = cleanHdrText(el.textContent || '');
      const lbl = getElLabel(el);
      if (lbl.length > 44) continue;
      if (!/batch\\s*split/i.test(visText) && !/batch\\s*split/i.test(lbl)) continue;
      const rect = el.getBoundingClientRect();
      let score = 0;
      if (/^batch\\s*split$/i.test(visText)) score += 120;
      else if (/batch\\s*split/i.test(visText)) score += 80;
      else score += 20;
      if (rect.width >= 60) score += 30;
      if (rect.top >= 120) score += Math.min(20, rect.top * 0.02);
      candidates.push({ el, score });
    }
    candidates.sort((a, b) => b.score - a.score);
    return candidates.length > 0 ? candidates[0].el : null;
  }

  function detectPickingTable() {
    return detectGridGeometric(/^material$/i, /(picked\\s*qty|pick\\s*qty|pick\\.?\\s*quantity|pik\\.?\\s*qty|pikmg)/i, 'mat');
  }

  function detectBatchSplitTabTable() {
    return detectGridGeometric(/^batch$/i, /(delivery\\s*quantity|deliv\\.?\\s*qty|batch\\s*qty)/i, 'batch');
  }

  function findAllItemsButton() {
    const btns = document.querySelectorAll(SAP_BTN_SEL);
    for (let i = 0; i < btns.length; i++) {
      const el = btns[i];
      if (hudEl && hudEl.contains(el)) continue;
      if (!isVisible(el)) continue;
      const t = cleanHdrText(el.textContent);
      if (/^all\\s*items$/i.test(t)) return closestClickable(el);
    }
    return null;
  }

  function findMainItemsButton() {
    const btns = document.querySelectorAll(SAP_BTN_SEL);
    for (let i = 0; i < btns.length; i++) {
      const el = btns[i];
      if (hudEl && hudEl.contains(el)) continue;
      if (!isVisible(el) || isButtonDisabled(el)) continue;
      const t = cleanHdrText(el.textContent || getElLabel(el));
      if (/^main\\s*items$/i.test(t)) return closestClickable(el);
    }
    return null;
  }

  function getRowBatchSplitCoord(row, tblHint, expandBtnHint) {
    if (expandBtnHint && isVisible(expandBtnHint)) {
      const r = expandBtnHint.getBoundingClientRect();
      if (r.width >= 6 && r.height >= 6) {
        return { cx: r.left + r.width / 2, cy: r.top + r.height / 2 };
      }
    }
    const br = tblHint && tblHint.headerRects && tblHint.headerRects.bSplitRect;
    if (br && row && typeof row.rowMidY === 'number') {
      return { cx: br.left + br.width / 2, cy: row.rowMidY };
    }
    if (row && row.bSplitCell && isVisible(row.bSplitCell)) {
      const cr = row.bSplitCell.getBoundingClientRect();
      if (cr.width >= 6 && cr.height >= 6) {
        return { cx: cr.left + cr.width / 2, cy: cr.top + cr.height / 2 };
      }
    }
    return null;
  }

  function findRowBatchExpandButton(row, tblHint) {
    if (!row) return null;
    const isExpandBtnDisabled = (el) => {
      if (!el) return true;
      const root = closestClickable(el) || el;
      if (root.disabled || (root.getAttribute && root.getAttribute('aria-disabled') === 'true')) return true;
      const cls = String(root.className || '');
      return /lsButton--disabled|urBtnDsbl/i.test(cls);
    };
    const isInteractiveExpandTag = (el) => {
      if (!el || !el.tagName) return false;
      const tag = el.tagName;
      const role = el.getAttribute ? (el.getAttribute('role') || '') : '';
      const ct = el.getAttribute ? (el.getAttribute('ct') || '') : '';
      const cls = String(el.className || '');
      return (
        tag === 'BUTTON' || tag === 'A' || tag === 'IMG' || tag === 'SVG' || tag === 'I' ||
        role === 'button' || ct === 'B' || ct === 'IB' || ct === 'IMG' || ct === 'L' ||
        /lsButton|urBtn|lsIcon|urImg|sapUiIcon/i.test(cls)
      );
    };
    const EXPAND_INNER_SEL = 'button, [role="button"], [ct="B"], [ct="IB"], [ct="IMG"], [ct="L"], a, [class*="lsButton"], [class*="urBtn"], [class*="lsIcon"], [class*="urImg"], [class*="sapUiIcon"], img, svg, i, [tabindex], span';

    // 1. Direct cell from detected B... column header
    if (row.bSplitCell) {
      const inner = row.bSplitCell.querySelector ? row.bSplitCell.querySelector(EXPAND_INNER_SEL) : null;
      const rawCand = inner || row.bSplitCell;
      const cand = closestClickable(rawCand);
      const target = (cand && isVisible(cand) && !isExpandBtnDisabled(cand)) ? cand : (isVisible(rawCand) && !isExpandBtnDisabled(rawCand) ? rawCand : null);
      if (target && !(hudEl && hudEl.contains(target))) {
        const trk = target.getBoundingClientRect();
        if (trk.width >= 8 && trk.width <= 60 && trk.height >= 8 && trk.height <= 48 && target.tagName !== 'INPUT') {
          return target;
        }
      }
    }

    // 2. Direct B... column X-band scan along the SAME horizontal row (catches ANY LightSpeed icon/sprite/CSS-bg button!)
    const br = tblHint && tblHint.headerRects && tblHint.headerRects.bSplitRect;
    if (br && typeof row.rowMidY === 'number') {
      const colCands = [];
      const colSeen = [];
      const colNodes = document.querySelectorAll('button, [role="button"], [ct="B"], [ct="IB"], [ct="IMG"], [ct="L"], a, [class*="lsButton"], [class*="urBtn"], [class*="lsIcon"], [class*="urImg"], [class*="sapUiIcon"], img, svg, i, [tabindex], td, [role="gridcell"], div, span');
      for (let i = 0; i < colNodes.length; i++) {
        const el = colNodes[i];
        if (!el || hudEl && hudEl.contains(el)) continue;
        if (el.tagName === 'INPUT') continue;
        if (!isVisible(el) || isExpandBtnDisabled(el)) continue;
        const r = el.getBoundingClientRect();
        if (Math.abs((r.top + r.height / 2) - row.rowMidY) > 16) continue;
        const cx = r.left + r.width / 2;
        if (cx < br.left - 14 || cx > br.right + 20) continue;
        if (r.width < 8 || r.width > 56 || r.height < 8 || r.height > 48) continue;
        const txt = cleanHdrText(el.textContent || '');
        if (/^[A-C]$/i.test(txt)) continue;
        const chosen = closestClickable(el);
        const target = (chosen && isVisible(chosen) && !isExpandBtnDisabled(chosen) && chosen.getBoundingClientRect().width <= 64) ? chosen : el;
        if (colSeen.indexOf(target) !== -1) continue;
        colSeen.push(target);
        const lbl = getElLabel(target).toLowerCase();
        let score = 0;
        if (isInteractiveExpandTag(el) || isInteractiveExpandTag(target)) score += 120;
        if (/batch\\s*split|batch\\s*struct|main\\s*item|expand|collapse|plus|minus/.test(lbl)) score += 80;
        if (el.getAttribute && el.getAttribute('tabindex') === '0') score += 25;
        if (target.tagName === 'TD' || target.getAttribute('role') === 'gridcell') score += 10;
        colCands.push({ el: target, score, dist: Math.abs(cx - (br.left + br.width / 2)) });
      }
      colCands.sort((a, b) => b.score - a.score || a.dist - b.dist);
      if (colCands.length > 0 && colCands[0].score >= 25) return colCands[0].el;
    }

    // 3. Geometric scan along the SAME horizontal row for any small square [+] / [-] batch-split icon button RIGHT of Batch / Picked Qty!
    const minLeft =
      (tblHint && tblHint.headerRects && tblHint.headerRects.batchColRect && tblHint.headerRects.batchColRect.right) ||
      (tblHint && tblHint.headerRects && tblHint.headerRects.qtyRect && tblHint.headerRects.qtyRect.right) ||
      (row.matCell ? row.matCell.getBoundingClientRect().right + 120 : 0);
    const allCandBtns = document.querySelectorAll('button, [role="button"], [ct="B"], [ct="IB"], [ct="IMG"], [ct="L"], a, [class*="lsButton"], [class*="urBtn"], [class*="lsIcon"], [class*="urImg"], [class*="sapUiIcon"], img, svg, i, [tabindex="0"]');
    const rowIcons = [];
    const seen = [];
    for (let i = 0; i < allCandBtns.length; i++) {
      const rawEl = allCandBtns[i];
      if (!rawEl || (hudEl && hudEl.contains(rawEl))) continue;
      const b = closestClickable(rawEl);
      if (!b || seen.indexOf(b) !== -1) continue;
      if (hudEl && hudEl.contains(b)) continue;
      if (b.tagName === 'INPUT') continue;
      if (!isVisible(b) || isExpandBtnDisabled(b)) continue;
      seen.push(b);
      const r = b.getBoundingClientRect();
      if (Math.abs((r.top + r.height / 2) - row.rowMidY) > 16) continue;
      if (r.left < minLeft - 8 || r.width < 10 || r.width > 56 || r.height < 10 || r.height > 48) continue;
      const rawTxt = cleanHdrText(b.textContent || '');
      if (/^[A-C]$/i.test(rawTxt) || /^\\d{1,2}\\.\\d{1,2}\\.\\d{2,4}/.test(rawTxt) || /^\\d+(?:[.,]\\d+)?$/.test(rawTxt)) continue;
      const lbl = getElLabel(b).toLowerCase();
      const clsStr = String(b.className || '').toLowerCase();
      // Skip value-help / F4 / picker / dropdown icons attached to text inputs (like Un / Batch / SLoc F4)
      if (/value\\s*help|input\\s*help|f4|search|open\\s*picker|matchcode|calendar|dropdown/.test(lbl)) continue;
      if (/lsfield__help|uredff4|f4btn|helpbtn|sapuiicon.*help/.test(clsStr)) continue;
      let score = 0;
      if (/batch\\s*split|batch\\s*struct|main\\s*item|expand|collapse|plus|minus/.test(lbl)) score += 100;
      if (br) {
        const cx = r.left + r.width / 2;
        if (cx >= br.left - 20 && cx <= br.right + 22) score += 90;
      }
      if (isInteractiveExpandTag(rawEl) || isInteractiveExpandTag(b)) score += 30;
      if (b.getAttribute('ct') === 'B' || b.getAttribute('ct') === 'IB' || b.tagName === 'BUTTON' || b.getAttribute('role') === 'button') score += 20;
      if (score >= 50) rowIcons.push({ b, score, left: r.left });
    }
    rowIcons.sort((a, b) => b.score - a.score || a.left - b.left);
    if (rowIcons.length > 0) return rowIcons[0].b;

    // 4. Legacy row TR fallback
    if (row.tr && row.tr.querySelectorAll) {
      const rowBtns = row.tr.querySelectorAll('button, [role="button"], [ct="B"], [ct="IB"], [ct="IMG"], [ct="L"], a, [class*="lsButton"], [class*="urBtn"], [class*="lsIcon"], img, svg');
      for (let i = 0; i < rowBtns.length; i++) {
        const b = closestClickable(rowBtns[i]);
        if (!b || !isVisible(b) || isExpandBtnDisabled(b)) continue;
        const lbl = getElLabel(b).toLowerCase();
        if (/batch\\s*split|main\\s*item|expand|collapse|plus|minus/.test(lbl)) return b;
      }
    }
    return null;
  }

  // Strictly matches ONLY real SAP tabstrip tab headers — NEVER bottom toolbar buttons like "Batch Split"!
  function hasRealTabByPattern(regex) {
    const tabs = document.querySelectorAll('div[role="tab"], span[role="tab"], td[role="tab"], a[role="tab"], li[role="tab"], [role="tablist"] [role="tab"], [role="tablist"] span, [role="tablist"] a, [ct="TS"] [ct="T"], .lsTabStrip__item, .lsTabStrip__itemText, .urTSpItm, .sapMITBItem, .sapMTab');
    for (let i = 0; i < tabs.length; i++) {
      const el = tabs[i];
      if (!el || (hudEl && hudEl.contains(el))) continue;
      if (el.children && el.children.length > 3) continue;
      if (!isVisible(el)) continue;
      if (el.closest && el.closest('button, [role="button"], [ct="B"], [ct="IB"], [class*="lsButton"], [class*="urBtn"], [role="toolbar"], .lsToolbar, .urTbar')) continue;
      if (isInsideItemDataRow(el)) continue;
      const r = el.getBoundingClientRect();
      if (r.height <= 0 || r.height > 48 || r.width < 18) continue;
      const t = (el.textContent || '').replace(/\\u00a0/g, ' ').replace(/\\s+/g, ' ').trim();
      if (t && t.length <= 32 && regex.test(t)) return true;
    }
    return false;
  }

  function isOnItemDetailsScreen() {
    const hasOverviewTabs =
      hasRealTabByPattern(/^item\\s*overview$/i) ||
      hasRealTabByPattern(/^status\\s*overview$/i) ||
      hasRealTabByPattern(/^goods\\s*movement(?:\\s*data)?$/i);
    const hasBatchSplitTab = hasRealTabByPattern(/^batch\\s*split$/i);
    // "Item Overview / Status Overview / Goods Movement Data" tabs only exist on Overview; "Batch Split" as a REAL TAB only exists inside Item Details!
    if (hasOverviewTabs && !hasBatchSplitTab) return false;
    if (hasBatchSplitTab) return true;
    if (!hasOverviewTabs && detectBatchSplitTabTable()) return true;
    if (!hasOverviewTabs && hasRealTabByPattern(/^processing$/i)) return true;
    return false;
  }

  function findWebGuiBackButton() {
    // 1. Standard SAP WebGUI internal toolbar Back (F3) button (e.g. M0:55::btn[3], M0:48::btn[3]).
    // Inside a WebGUI iframe, this toolbar sits near y=0..44 — NEVER reject by r.top < 46 inside child frames!
    const inChildFrame = window !== window.top;
    const isOuterShellEl = (el) => Boolean(el && (el.id === 'backBtn' || /-backBtn$/i.test(String(el.id || '')) || (el.closest && el.closest('#shell-header, #shell-hdr, .sapUshellShellHead'))));

    const btn3Nodes = document.querySelectorAll('[id$="::btn[3]"], [id*="tbar"][id*="btn[3]"], button[title*="Back (F3)" i], [role="button"][title*="Back (F3)" i], [ct="B"][title*="Back (F3)" i], [aria-label="Back (F3)" i]');
    for (let i = 0; i < btn3Nodes.length; i++) {
      const el = btn3Nodes[i];
      if (!el || (hudEl && hudEl.contains(el)) || isOuterShellEl(el)) continue;
      if (!isVisible(el) || isButtonDisabled(el)) continue;
      const lbl = getElLabel(el);
      if (/edit|new\\s*delivery|display|change|other\\s*delivery|status|exit|log\\s*off|delete|post|header|save|cancel/i.test(lbl)) continue;
      return closestClickable(el);
    }

    // 2. Explicitly labeled WebGUI Back / Overview button inside Item Details (never clicks outer shell #backBtn directly).
    const btns = document.querySelectorAll(SAP_BTN_SEL);
    for (let i = 0; i < btns.length; i++) {
      const el = btns[i];
      if (hudEl && hudEl.contains(el)) continue;
      if (!isVisible(el) || isButtonDisabled(el)) continue;
      if (isOuterShellEl(el)) continue;
      const r = el.getBoundingClientRect();
      if (!inChildFrame && r.top < 46) continue;
      const rawTitle = cleanHdrText((el.getAttribute && (el.getAttribute('title') || el.getAttribute('aria-label'))) || '');
      const rawTxt = cleanHdrText(el.textContent || '');
      const lbl = getElLabel(el);
      const checkParts = [rawTitle, rawTxt, lbl].filter(Boolean);
      if (checkParts.some((s) => /edit|new\\s*delivery|display|change|other\\s*delivery|status|exit|log\\s*off|delete|post|header|cancel|save|discard|previous|next|batch|picking/i.test(s))) continue;
      const isBackMatch =
        /^(?:back(?:\\s*\\(?f3\\)?)?|item\\s*overview(?:\\s*\\([^)]*\\))?|overview(?:\\s*\\([^)]*\\))?)$/i.test(rawTitle) ||
        /^(?:back(?:\\s*\\(?f3\\)?)?|item\\s*overview(?:\\s*\\([^)]*\\))?|overview(?:\\s*\\([^)]*\\))?)$/i.test(rawTxt) ||
        /\\b(?:back\\s*\\(?f3\\)?|goto\\s*overview|item\\s*overview)\\b/i.test(lbl) ||
        /^(?:back\\s+)+back$/i.test(lbl);
      if (isBackMatch) {
        return closestClickable(el);
      }
    }
    return null;
  }

  function dispatchF3BackKey() {
    const targets = [document.activeElement, document.body, document, window];
    for (let i = 0; i < targets.length; i++) {
      const tgt = targets[i];
      if (!tgt || !tgt.dispatchEvent) continue;
      try {
        const evt = { key: 'F3', code: 'F3', keyCode: 114, which: 114, bubbles: true, cancelable: true };
        tgt.dispatchEvent(new KeyboardEvent('keydown', evt));
        tgt.dispatchEvent(new KeyboardEvent('keyup', evt));
      } catch (e) {}
    }
  }

  async function navigateBackFromItemDetails() {
    dismissEditNewDeliveryDialog();
    const isNowOnOverview = () => !isOnItemDetailsScreen() && Boolean(findTabByPattern(/^item\\s*overview$/i) || findTabByPattern(/^picking$/i, 'pickingTab') || detectItemTable());
    // If a stray "System will exit processing" / "Save document" popup is already open, click Cancel (NEVER Yes/Save!) so Batch Split work stays intact!
    const preCancel = clickSaveDialogSafeButton('cancel');
    if (preCancel.found) {
      await waitForSapReady(4000, 120);
      if (isNowOnOverview()) return { ok: true };
    }
    if (!isOnItemDetailsScreen()) return { ok: true };

    const waitReturnOverview = async (maxMs) => {
      const limit = Math.max(5200, maxMs * 420);
      const start = Date.now();
      let idleWait = 0;
      while (Date.now() - start < limit) {
        const busy = isSapBusy();
        if (busy) { idleWait = 0; emitStep2Beat('Back to Overview...'); }
        else { idleWait += 100; }
        await delay(100);
        // CRITICAL: If SAP popped up "System will exit processing / Save document?", click Cancel immediately so we DO NOT exit VL01N!
        const exitPop = clickSaveDialogSafeButton('cancel');
        if (exitPop.found) {
          await delay(320);
          await waitForSapReady(4000, 100);
          // Pressing Back ONLY triggers "Save document?" when we were ALREADY on Overview — never fire another Back!
          if (isNowOnOverview()) return { ok: true, wasOverviewPopup: true };
          return { ok: false, hitExitPopup: true };
        }
        autoAcceptSafeInfoDialog();
        if (!busy && isNowOnOverview()) {
          await waitForSapReady(8000, 120);
          return { ok: true };
        }
        if (!busy && idleWait >= Math.max(3000, maxMs * 240)) break;
      }
      return { ok: isNowOnOverview() };
    };

    // 1. Explicitly labeled WebGUI Back (F3 / btn[3]) / Overview button inside Item Details
    const backBtn = findWebGuiBackButton();
    if (backBtn) {
      flashEl(backBtn, '#1d4ed8');
      sapClick(backBtn);
      const r1 = await waitReturnOverview(13);
      if (r1.ok) return { ok: true };
      if (r1.hitExitPopup && isNowOnOverview()) return { ok: true };
    }
    if (isNowOnOverview() || !isOnItemDetailsScreen()) return { ok: true };

    // 2. Top WebGUI Goto -> Item Overview / Overview menu (strictly scoped to menu items, NEVER general page text!)
    const menuItems = document.querySelectorAll(SAP_BTN_SEL + ', [role="menuitem"]');
    let gotoMenu = null;
    for (let i = 0; i < menuItems.length; i++) {
      const m = menuItems[i];
      if (hudEl && hudEl.contains(m)) continue;
      if (!isVisible(m)) continue;
      if (/^goto$/i.test(cleanHdrText(m.textContent))) { gotoMenu = closestClickable(m); break; }
    }
    if (gotoMenu) {
      sapClick(gotoMenu);
      let clickedSub = false;
      const subStart = Date.now();
      while (Date.now() - subStart < 1500 && !clickedSub) {
        await delay(160);
        const subs = document.querySelectorAll('[role="menu"] [role="menuitem"], .lsMenu [ct="MI"], .lsMenu .lsMenuItem, .urMnu .urMnuTxt, [ct="MI"], [role="menuitem"]');
        let overviewCand = null;
        let backCand = null;
        for (let i = 0; i < subs.length; i++) {
          const s = subs[i];
          if (hudEl && hudEl.contains(s)) continue;
          if (!isVisible(s) || (s.children && s.children.length > 4)) continue;
          const rawTxt = cleanHdrText(s.textContent);
          const lblTxt = cleanHdrText(getElLabel(s));
          const candidate = rawTxt || lblTxt;
          if (!candidate || candidate.length > 48) continue;
          const stripped = candidate.replace(/\\s*(?:shift\\+|ctrl\\+|alt\\+)?f\\d{1,2}\\s*$/i, '').trim();
          if (/^header$/i.test(stripped)) continue;
          const clickTarget = (s.closest && s.closest('[role="menuitem"], [ct="MI"], .lsMenuItem, tr')) || s;
          if (clickTarget.getAttribute && clickTarget.getAttribute('aria-disabled') === 'true') continue;
          if (/disabled|dsbl/i.test(String(clickTarget.className || ''))) continue;
          if (/^(?:item\\s*overview|overview)$/i.test(stripped)) { overviewCand = clickTarget; break; }
          if (/^back$/i.test(stripped) && !backCand) { backCand = clickTarget; }
        }
        const chosenSub = overviewCand || backCand;
        if (chosenSub) {
          sapClick(chosenSub);
          clickedSub = true;
          break;
        }
      }
      if (clickedSub) {
        const r2 = await waitReturnOverview(13);
        if (r2.ok) return { ok: true };
        if (r2.hitExitPopup && isNowOnOverview()) return { ok: true };
      }
      try {
        const escEvt = { key: 'Escape', code: 'Escape', keyCode: 27, which: 27, bubbles: true, cancelable: true };
        (document.activeElement || document.body).dispatchEvent(new KeyboardEvent('keydown', escEvt));
      } catch (e) {}
    }
    if (isNowOnOverview()) return { ok: true };

    // 3. Standard SAP F3 (Back) inside Item Details — only if still strictly on Item Details!
    if (isOnItemDetailsScreen()) {
      dispatchF3BackKey();
      const r3 = await waitReturnOverview(11);
      if (r3.ok) return { ok: true };
      if (r3.hitExitPopup && isNowOnOverview()) return { ok: true };
    }
    if (isNowOnOverview()) return { ok: true };

    // 4. SAP S/4HANA Cloud Horizon Theme fallback: outer Fiori Shell "<" (#backBtn) ONLY when strictly inside Item Details!
    if (isOnItemDetailsScreen()) {
      emitStep2Beat('Clicking SAP Back (<) to Overview...', true);
      if (IS_TOP) {
        clickShellBackButton();
      } else {
        postToTop('CLICK_SHELL_BACK_SAFE', { reason: 'batch_split_return' });
      }
      const r4 = await waitReturnOverview(14);
      if (r4.ok) return { ok: true };
    }

    return isOnItemDetailsScreen()
      ? { ok: false, err: 'Could not return from Item Details -> Batch Split to Overview safely (no VL01N exit).' }
      : { ok: true };
  }

  function findBatchSplitQtyInputs() {
    const tbl = detectBatchSplitTabTable() || detectItemTable();
    if (!tbl) return [];
    const results = [];
    for (let i = 0; i < tbl.rows.length; i++) {
      const r = tbl.rows[i];
      const inp = r.qtyCell && r.qtyCell.tagName === 'INPUT' ? r.qtyCell : (r.qtyCell && r.qtyCell.querySelector ? r.qtyCell.querySelector('input') : null);
      if (inp && !isForbiddenQtyInput(inp, tbl.headerRects.qtyRect)) {
        results.push({ row: r, input: inp });
      }
    }
    return results;
  }

  async function setRowChecked(rr, shouldCheck) {
    if (!rr || !rr.chkEl) return false;
    if (isRowChecked(rr.chkEl, rr.tr) === shouldCheck) return true;

    const beforeRowBg = rr.tr ? window.getComputedStyle(rr.tr).backgroundColor : '';
    const beforeChkBg = window.getComputedStyle(rr.chkEl).backgroundColor;
    const innerBox = rr.chkEl.querySelector
      ? rr.chkEl.querySelector('input[type="checkbox"], [role="checkbox"], [ct="CB"], [ct="CBOX"], span, div, img')
      : null;
    const primaryClick = (rr.chkEl.tagName === 'TD' && innerBox && isVisible(innerBox)) ? innerBox : rr.chkEl;

    sapClick(primaryClick);
    await delay(180);
    if (isRowChecked(rr.chkEl, rr.tr) === shouldCheck) return true;

    // Guard against double-toggling when SAP Lightspeed uses visual background selection without aria-checked
    const afterRowBg = rr.tr ? window.getComputedStyle(rr.tr).backgroundColor : '';
    const afterChkBg = window.getComputedStyle(rr.chkEl).backgroundColor;
    if (shouldCheck && ((rr.tr && afterRowBg !== beforeRowBg) || afterChkBg !== beforeChkBg)) {
      return true;
    }

    const fallbackClick = primaryClick !== rr.chkEl
      ? rr.chkEl
      : (rr.chkEl.parentElement && (rr.chkEl.parentElement.tagName === 'TD' || rr.chkEl.parentElement.getAttribute('role') === 'rowheader')
          ? rr.chkEl.parentElement
          : null);
    if (fallbackClick) {
      sapClick(fallbackClick);
      await delay(160);
    }
    if (isRowChecked(rr.chkEl, rr.tr) === shouldCheck) return true;
    const finalRowBg = rr.tr ? window.getComputedStyle(rr.tr).backgroundColor : '';
    return Boolean(shouldCheck && rr.tr && finalRowBg !== beforeRowBg);
  }

  async function clearStaleBlankRowSelections(tbl) {
    const hdrBottom = (tbl && tbl.headerRects && tbl.headerRects.headerBottom) || 0;
    const dataTrs = new Set((tbl && tbl.rows ? tbl.rows : []).map((r) => r.tr).filter(Boolean));
    const selRows = document.querySelectorAll('tr[aria-selected="true"], [role="row"][aria-selected="true"], tr[class*="urST5Sel"], tr[class*="urSTSelRow"], tr[class*="lsTblRow--selected"]');
    for (let i = 0; i < selRows.length; i++) {
      const tr = selRows[i];
      if (hudEl && hudEl.contains(tr)) continue;
      if (dataTrs.has(tr)) continue;
      if (!isVisible(tr)) continue;
      const r = tr.getBoundingClientRect();
      if (hdrBottom && r.top < hdrBottom) continue;
      const cb = tr.querySelector('input[type="checkbox"], [role="checkbox"], [ct="CB"], [ct="CBOX"], [class*="lsCheckBox"], [class*="urCBox"]') ||
                 tr.querySelector('td, [role="rowheader"]');
      if (cb && isVisible(cb)) {
        sapClick(cb);
        await delay(120);
      }
    }
  }

  async function selectOnlyRow(tbl, targetRow) {
    await clearStaleBlankRowSelections(tbl);
    for (let i = 0; i < tbl.rows.length; i++) {
      const rr = tbl.rows[i];
      if (!rr.chkEl) continue;
      await setRowChecked(rr, rr === targetRow);
    }
  }

  function getBatchSplitSubRows(targetMatNorm) {
    // 1. Check Item Details -> Batch Split tab table FIRST when open (has Batch + Delivery Quantity + 9000.. items!)
    const bsTabTbl = detectBatchSplitTabTable();
    if (bsTabTbl && bsTabTbl.rows && bsTabTbl.rows.length > 0) {
      const subOnly = bsTabTbl.rows.filter((rr) => isBatchSubRow(rr));
      if (subOnly.length > 0) return { tbl: bsTabTbl, mode: 'tab', rows: subOnly };
      const withQty = bsTabTbl.rows.filter((rr) => !Number.isNaN(rr.delivQty) && rr.delivQty > 0);
      if (withQty.length > 0) return { tbl: bsTabTbl, mode: 'tab', rows: withQty };
      const subRows = bsTabTbl.rows.filter((rr) => !rr.matNorm || isMatMatch(targetMatNorm, rr.matNorm));
      return { tbl: bsTabTbl, mode: 'tab', rows: subRows.length > 0 ? subRows : bsTabTbl.rows };
    }
    // 2. Check Overview "Batch Structure for Item XX" (inline 9000.. sub-rows)
    if (!isOnItemDetailsScreen()) {
      const structTbl = detectItemTable();
      if (structTbl && structTbl.rows && structTbl.rows.length > 0) {
        const exactSub = structTbl.rows.filter((rr) => (!rr.matNorm || isMatMatch(targetMatNorm, rr.matNorm)) && isBatchSubRow(rr));
        if (exactSub.length > 0) return { tbl: structTbl, mode: 'struct', rows: exactSub };
        const byMat = matchSapRowsForPlan(structTbl.rows, targetMatNorm, 0);
        const posMat = byMat.filter((rr) => !Number.isNaN(rr.delivQty) && rr.delivQty > 0);
        if (posMat.length > 0) return { tbl: structTbl, mode: 'struct', rows: posMat };
        if (byMat.length > 0) return { tbl: structTbl, mode: 'struct', rows: byMat };
      }
    }
    return null;
  }

  function computeFifoBatchAllocation(rows, targetQty) {
    // Prefer 9000.. batch sub-rows and rows with positive available qty over blank parent row 10!
    // Auto-skip blocked/expired/restricted batches whenever healthy positive batches exist.
    const hasSubRows = rows.some((rr) => isBatchSubRow(rr));
    const filtered = hasSubRows ? rows.filter((rr) => isBatchSubRow(rr)) : rows.slice();
    const isRowHealthy = (rr) => {
      const txt = String((rr && rr.tr && rr.tr.innerText) || '');
      return !/expired|restricted|blocked\\s*stock|quality\\s*insp/i.test(txt);
    };
    const healthyPos = filtered.filter((rr) => {
      const v = Number(rr.delivQty);
      return isRowHealthy(rr) && !Number.isNaN(v) && v > 0;
    });
    const pool = healthyPos.length > 0 ? filtered.filter(isRowHealthy) : filtered;
    const sorted = (pool.length > 0 ? pool : filtered).slice().sort((a, b) => {
      const ia = normItmNum(a.itm);
      const ib = normItmNum(b.itm);
      if (ia && ib && ia !== ib) return ia - ib;
      return (a.rowMidY || 0) - (b.rowMidY || 0);
    });
    const anyPosAvail = sorted.some((rr) => {
      const v = Number(rr.delivQty);
      return !Number.isNaN(v) && v > 0;
    });
    let rem = Math.round(Number(targetQty || 0) * 1000) / 1000;
    return sorted.map((rr, idx) => {
      const curRaw = Number(rr.delivQty);
      const avail = (!Number.isNaN(curRaw) && curRaw > 0) ? curRaw : 0;
      let keepQty = 0;
      if (rem > 0.0001) {
        if (sorted.length === 1) {
          keepQty = rem;
        } else if (avail > 0) {
          keepQty = Math.min(avail, rem);
        } else if (!anyPosAvail && idx === 0) {
          keepQty = rem;
        }
        keepQty = Math.round(keepQty * 1000) / 1000;
        rem = Math.round((rem - keepQty) * 1000) / 1000;
      }
      return { row: rr, itm: String(rr.itm || ''), curQty: avail, keepQty, shouldDelete: keepQty <= 0.0001 };
    });
  }

  async function collapseBatchStructureIfOpen(resolvedMatNorm, targetItm, usePickingTable) {
    const readTbl = () => (usePickingTable ? (detectPickingTable() || detectItemTable()) : detectItemTable());
    let cur = readTbl();
    if (!cur || !cur.rows) return true;
    const hasOpenSub = cur.rows.some((rr) => (!rr.matNorm || isMatMatch(resolvedMatNorm, rr.matNorm)) && isBatchSubRow(rr));
    if (!hasOpenSub) return true;

    const parentRow =
      cur.rows.find((rr) => !isBatchSubRow(rr) && isMatMatch(resolvedMatNorm, rr.matNorm) && (!normItmNum(targetItm) || normItmNum(rr.itm) === normItmNum(targetItm))) ||
      cur.rows.find((rr) => !isBatchSubRow(rr) && isMatMatch(resolvedMatNorm, rr.matNorm)) ||
      null;

    const rowToggleBtn = findRowBatchExpandButton(parentRow, cur);
    const mainItemsBtn = findMainItemsButton();
    const clickTarget = rowToggleBtn || mainItemsBtn;
    if (!clickTarget) return false;

    flashEl(clickTarget, '#4338ca');
    sapClick(clickTarget);
    const cStart = Date.now();
    let cIdle = 0;
    while (Date.now() - cStart < 12000) {
      const busy = isSapBusy();
      if (busy) { cIdle = 0; emitStep2Beat('Closing (+) structure...'); }
      else cIdle += 100;
      await delay(100);
      autoAcceptSafeInfoDialog();
      cur = readTbl();
      if (!busy && cur && !cur.rows.some((rr) => (!rr.matNorm || isMatMatch(resolvedMatNorm, rr.matNorm)) && isBatchSubRow(rr))) {
        return true;
      }
      if (!busy && cIdle >= 2600) break;
    }
    // Fallback to Main items button if row icon didn't collapse
    const mBtn = findMainItemsButton();
    if (mBtn && mBtn !== clickTarget) {
      sapClick(mBtn);
      const mStart = Date.now();
      let mIdle = 0;
      while (Date.now() - mStart < 10000) {
        const busy = isSapBusy();
        if (busy) mIdle = 0; else mIdle += 100;
        await delay(100);
        cur = readTbl();
        if (!busy && cur && !cur.rows.some((rr) => (!rr.matNorm || isMatMatch(resolvedMatNorm, rr.matNorm)) && isBatchSubRow(rr))) {
          return true;
        }
        if (!busy && mIdle >= 2200) break;
      }
    }
    return false;
  }

  async function modifyPartialViaBatchSplitAndPicking(targetMatNorm, targetItm, targetQty) {
    // Safety: dismiss any stray "Cancel Delivery Processing" / "Save document?" popup by clicking No/Cancel FIRST!
    const strayDlg = clickSaveDialogSafeButton('cancel');
    if (strayDlg.found) {
      await waitForSapReady(5000, 140);
      await delay(200);
    }
    // STEP 1: Ensure Overview -> Item Overview, collapse inline (+) if already expanded, select ONLY main item row (without clicking +), click Batch Split!
    if (isOnItemDetailsScreen()) {
      const backRes = await navigateBackFromItemDetails();
      if (!backRes.ok) return backRes;
      await delay(300);
    }
    let ovwTab = findTabByPattern(/^item\\s*overview$/i);
    if (ovwTab && !detectItemTable()) {
      sapClick(ovwTab);
      await delay(380);
    }
    let tbl = detectItemTable();
    if (!tbl) return { ok: false, err: 'Item Overview not visible for Batch Split (' + targetMatNorm + ')' };

    let initMatches = matchSapRowsForPlan(tbl.rows, targetMatNorm, targetItm);
    let initRow = initMatches[0] || null;
    if (!initRow) {
      const bsScroller = findVerticalItemScroller(tbl);
      if (bsScroller) {
        const stepPx = Math.max(80, Math.floor(bsScroller.clientHeight * 0.72));
        const maxTop = Math.max(0, bsScroller.scrollHeight - bsScroller.clientHeight);
        bsScroller.scrollTop = 0;
        try { bsScroller.dispatchEvent(new Event('scroll', { bubbles: true })); } catch (e) {}
        await delay(180);
        for (let h = 0; h < 20; h++) {
          const tSc = detectItemTable();
          if (tSc && tSc.rows && matchSapRowsForPlan(tSc.rows, targetMatNorm, targetItm).length > 0) {
            tbl = tSc;
            initMatches = matchSapRowsForPlan(tbl.rows, targetMatNorm, targetItm);
            initRow = initMatches[0] || null;
            break;
          }
          if (bsScroller.scrollTop >= maxTop - 4) break;
          bsScroller.scrollTop = Math.min(maxTop, bsScroller.scrollTop + stepPx);
          try { bsScroller.dispatchEvent(new Event('scroll', { bubbles: true })); } catch (e) {}
          await delay(220);
        }
      }
      if (!initRow) {
        const pgBs = await scanItemRowsViaPageDown(
          detectItemTable() || tbl,
          tbl.rows,
          (_acc, pgT) => Boolean(pgT && pgT.rows && matchSapRowsForPlan(pgT.rows, targetMatNorm, targetItm).length > 0),
          { returnToTop: false, maxHops: 15 }
        );
        if (pgBs && pgBs.tbl && pgBs.tbl.rows && pgBs.tbl.rows.length > 0) {
          tbl = pgBs.tbl;
          initMatches = matchSapRowsForPlan(tbl.rows, targetMatNorm, targetItm);
          initRow = initMatches[0] || null;
        }
      }
    }
    if (!initRow) return { ok: false, err: 'Line ' + targetMatNorm + ' not found for Batch Split' };
    const resolvedMatNorm = initRow.matNorm || targetMatNorm;

    // Never expand (+) before clicking Batch Split! If SAP already expanded Batch Structure on Item Overview, collapse it first.
    await collapseBatchStructureIfOpen(resolvedMatNorm, targetItm, false);
    tbl = detectItemTable() || tbl;
    const mainCandidates = tbl.rows.filter((rr) => !isBatchSubRow(rr) && isMatMatch(resolvedMatNorm, rr.matNorm));
    const row =
      (normItmNum(targetItm) > 0 ? mainCandidates.find((rr) => normItmNum(rr.itm) === normItmNum(targetItm)) : null) ||
      mainCandidates[0] ||
      matchSapRowsForPlan(tbl.rows, resolvedMatNorm, targetItm)[0];
    if (!row) return { ok: false, err: 'Main line ' + targetMatNorm + ' not found for Batch Split' };
    if (!row.chkEl) return { ok: false, err: 'Checkbox missing for ' + row.mat };

    await selectOnlyRow(tbl, row);
    const bsBtn = findBatchSplitButton();
    if (!bsBtn) return { ok: false, err: 'Batch Split button not found — use "Pick Batch" once.' };
    flashEl(bsBtn, '#4338ca');
    emitStep2Beat('Opening Batch Split: ' + row.mat, true);
    sapClick(bsBtn);

    // Adaptive poll (fast when SAP is fast, waits up to 24s when SAP is slow!)
    let snap = null;
    const bsStart = Date.now();
    let bsIdle = 0;
    while (Date.now() - bsStart < 24000) {
      const busy = isSapBusy();
      if (busy) { bsIdle = 0; emitStep2Beat('SAP opening Batch Split...'); }
      else bsIdle += 120;
      await delay(120);
      autoAcceptSafeInfoDialog();
      const tabTbl = detectBatchSplitTabTable();
      if (!busy && tabTbl && tabTbl.rows && tabTbl.rows.length > 0) {
        const subOnly = tabTbl.rows.filter((rr) => isBatchSubRow(rr));
        const withQty = tabTbl.rows.filter((rr) => !Number.isNaN(rr.delivQty) && rr.delivQty > 0);
        snap = {
          tbl: tabTbl,
          mode: 'tab',
          rows: subOnly.length > 0 ? subOnly : (withQty.length > 0 ? withQty : tabTbl.rows),
        };
        break;
      }
      if (!busy && bsIdle >= 1800 && !isOnItemDetailsScreen()) {
        const s = getBatchSplitSubRows(resolvedMatNorm);
        if (s && s.rows.some((rr) => isBatchSubRow(rr))) {
          snap = s;
          break;
        }
        if (s && s.rows.length > 0 && bsIdle >= 3000) { snap = s; break; }
      }
      if (!busy && bsIdle >= 5500) break;
    }
    if (!snap || snap.rows.length === 0) {
      return { ok: false, err: 'Batch Split screen/rows not found for ' + row.mat + ' — set ' + targetQty + ' + Enter.' };
    }

    const plan = computeFifoBatchAllocation(snap.rows, targetQty);

    // STEP 2A: Inside Batch Split, modify kept batch row(s) with Smart Auto-Fallback to next valid batch if any batch locks or clamps short!
    let modifiedAny = false;
    let carryShort = 0;
    let lastBatchErr = '';
    for (let i = 0; i < plan.length; i++) {
      const p = plan[i];
      if (carryShort > 0.001 && p.shouldDelete && p.curQty > 0) {
        const takeExtra = Math.min(p.curQty, carryShort);
        p.keepQty = Math.round(takeExtra * 1000) / 1000;
        p.shouldDelete = p.keepQty <= 0.0001;
        carryShort = Math.max(0, Math.round((carryShort - p.keepQty) * 1000) / 1000);
      }
      if (p.shouldDelete) continue;
      const freshSnap = getBatchSplitSubRows(resolvedMatNorm) || snap;
      const freshRow = (p.itm ? freshSnap.rows.find((rr) => normItmNum(rr.itm) === normItmNum(p.itm)) : null) || freshSnap.rows[i] || p.row;
      if (!freshRow) continue;
      if (Number.isNaN(freshRow.delivQty) || Math.abs(freshRow.delivQty - p.keepQty) > 0.001) {
        const er = await editQtyCellSafely(freshRow, p.keepQty, freshSnap.tbl.headerRects.qtyRect, true, false);
        if (!er.ok) {
          lastBatchErr = 'Batch Split qty locked for ' + row.mat + (p.itm ? ' (' + p.itm + ')' : '');
          // Fallback: if another positive batch follows, carry this qty forward instead of failing!
          const hasNextBatch = plan.slice(i + 1).some((np) => np.curQty > 0);
          if (hasNextBatch) {
            carryShort = Math.round((carryShort + p.keepQty) * 1000) / 1000;
            p.keepQty = 0;
            p.shouldDelete = true;
            setStatus('[Batch Fallback] ' + row.mat + ' batch ' + (p.itm || (i + 1)) + ' locked -> trying next batch...');
            continue;
          }
          return { ok: false, err: lastBatchErr + ' — set ' + targetQty + ' + Enter.' };
        }
        modifiedAny = true;
        await waitForSapReady(14000, 120, 'Batch Split qty syncing...');
        const afterEditSnap = getBatchSplitSubRows(resolvedMatNorm);
        const afterRow = afterEditSnap && p.itm ? afterEditSnap.rows.find((rr) => normItmNum(rr.itm) === normItmNum(p.itm)) : null;
        if (afterRow && !Number.isNaN(afterRow.delivQty) && afterRow.delivQty + 0.001 < p.keepQty) {
          const shortfall = Math.round((p.keepQty - Math.max(0, afterRow.delivQty)) * 1000) / 1000;
          const hasNextBatch = plan.slice(i + 1).some((np) => np.curQty > 0);
          if (hasNextBatch && shortfall > 0.001) {
            p.keepQty = Math.max(0, Math.round(afterRow.delivQty * 1000) / 1000);
            p.shouldDelete = p.keepQty <= 0.0001;
            carryShort = Math.round((carryShort + shortfall) * 1000) / 1000;
          }
        }
      } else {
        modifiedAny = true;
      }
    }
    const keptAllocs = plan.filter((p) => !p.shouldDelete && p.keepQty > 0.0001).map((p) => ({ itm: p.itm, qty: p.keepQty }));

    // STEP 2B: Select & delete all extra batch row(s) whose keepQty === 0 (e.g. 900002 with 96 bags)
    const toDelete = plan.filter((p) => p.shouldDelete);
    for (let pass = 0; pass < 3 && toDelete.length > 0; pass++) {
      const freshSnap = getBatchSplitSubRows(resolvedMatNorm);
      if (!freshSnap || freshSnap.rows.length <= keptAllocs.length) break;
      const extraRows = freshSnap.rows.filter((rr) => {
        const itmNum = normItmNum(rr.itm);
        if (itmNum > 0 && keptAllocs.some((k) => normItmNum(k.itm) === itmNum)) return false;
        return toDelete.some((d) => (itmNum > 0 && normItmNum(d.itm) === itmNum) || (!itmNum && rr.delivQty > 0));
      });
      if (extraRows.length === 0) break;

      await clearStaleBlankRowSelections(freshSnap.tbl);
      let checkedExtra = false;
      for (let j = 0; j < freshSnap.rows.length; j++) {
        const rr = freshSnap.rows[j];
        const isEx = extraRows.indexOf(rr) !== -1;
        if (rr.chkEl) {
          const okChk = await setRowChecked(rr, isEx);
          if (isEx && okChk) checkedExtra = true;
        }
      }
      if (checkedExtra) {
        await delay(140);
        const beforeCnt = freshSnap.rows.length;
        const delBtn = findDeleteItemButton(freshSnap.tbl.headerRow);
        if (delBtn) {
          flashEl(delBtn, '#dc2626');
          sapClick(delBtn);
        } else {
          await triggerDeleteViaMenuOrKey(extraRows[0].chkEl || extraRows[0].matCell || freshSnap.tbl.headerRow);
        }
        let wRes = await waitForDeleteConfirmAndShrink(beforeCnt, freshSnap.mode === 'tab');
        if (!wRes.shrunk && !wRes.clickedYes) {
          await triggerDeleteViaMenuOrKey(extraRows[0].chkEl || extraRows[0].matCell || freshSnap.tbl.headerRow);
          await waitForDeleteConfirmAndShrink(beforeCnt, freshSnap.mode === 'tab');
        }
        await delay(420);
      } else {
        break;
      }
    }

    // STEP 2C: Safety fallback if an extra batch row could not be deleted -> zero it out + Enter
    const afterDelSnap = getBatchSplitSubRows(resolvedMatNorm);
    if (afterDelSnap && afterDelSnap.rows.length > keptAllocs.length) {
      for (let k = 0; k < afterDelSnap.rows.length; k++) {
        const rr = afterDelSnap.rows[k];
        const itmNum = normItmNum(rr.itm);
        const isKept = keptAllocs.some((a) => itmNum > 0 && normItmNum(a.itm) === itmNum);
        if (!isKept && !Number.isNaN(rr.delivQty) && rr.delivQty > 0.001) {
          await editQtyCellSafely(rr, 0, afterDelSnap.tbl.headerRects.qtyRect, true, false);
          await delay(380);
        }
      }
    }

    if (!modifiedAny) {
      return { ok: false, err: 'Batch Split qty locked for ' + row.mat + ' — set ' + targetQty + ' + Enter.' };
    }

    // Helper: Clear SAP leftover Deliv. Qty AND stale Picked Qty (e.g. Deliv. blank + Picked 5 -> blank '' / '0' + Enter) on main parent item row
    async function clearParentBatchRemainder(resolvedMat, usePickingTable) {
      await waitForSapReady(14000, 220, 'Settling upper row before clearing remainder...');
      await delay(180);
      let lastOk = true;
      for (let attempt = 0; attempt < 4; attempt++) {
        let curTbl = usePickingTable ? (detectPickingTable() || detectItemTable()) : (detectItemTable() || detectPickingTable());
        if (!curTbl || !curTbl.rows) return true;
        const hasBatchChild = curTbl.rows.some((rr) => (!rr.matNorm || isMatMatch(resolvedMat, rr.matNorm)) && isBatchSubRow(rr));
        if (!hasBatchChild) return true;
        const needsClearRow = (rr) => {
          if (isBatchSubRow(rr)) return false;
          if (!isMatMatch(resolvedMat, rr.matNorm)) return false;
          const dq = usePickingTable ? rr.rowDelivQty : rr.delivQty;
          const pq = usePickingTable ? rr.pickedQty : NaN;
          const hasDeliv = !Number.isNaN(dq) && dq > 0.001;
          const hasPick = usePickingTable && !Number.isNaN(pq) && pq > 0.001;
          return hasDeliv || hasPick;
        };
        let parentRows = curTbl.rows.filter(needsClearRow);
        if (parentRows.length === 0) return true;

        // If Deliv. Qty column on Picking/Overview was scrolled out horizontally, scroll left & re-detect before clicking!
        if (usePickingTable && parentRows[0]) {
          const dc = parentRows[0].delivCell;
          const dcRect = dc && dc.getBoundingClientRect ? dc.getBoundingClientRect() : null;
          if (!dc || !dcRect || dcRect.width < 12 || dcRect.left < 0) {
            if (scrollAllItemsTableLeft()) {
              await delay(260);
              curTbl = detectPickingTable() || detectItemTable() || curTbl;
              parentRows = curTbl.rows.filter(needsClearRow);
              if (parentRows.length === 0) return true;
            }
          }
        }

        let allClearedOk = true;
        let hadLockedDelivOnPicking = false;
        for (let pi = 0; pi < parentRows.length; pi++) {
          const pr = parentRows[pi];
          const curDq = usePickingTable ? pr.rowDelivQty : pr.delivQty;
          const curPq = usePickingTable ? pr.pickedQty : NaN;
          const hasDeliv = !Number.isNaN(curDq) && curDq > 0.001;
          const hasPick = usePickingTable && !Number.isNaN(curPq) && curPq > 0.001;

          // 1) Clear parent Deliv. Qty if still > 0
          if (hasDeliv) {
            const targetCell = (usePickingTable && pr.delivCell) ? pr.delivCell : pr.qtyCell;
            const rawTargetRect = (usePickingTable && curTbl.headerRects.delivRect) ? curTbl.headerRects.delivRect : curTbl.headerRects.qtyRect;
            const clampedRight = (usePickingTable && rawTargetRect && curTbl.headerRects.unitLeftRect && rawTargetRect.left + 14 < curTbl.headerRects.unitLeftRect.left)
              ? Math.min(rawTargetRect.right, curTbl.headerRects.unitLeftRect.left - 2)
              : (rawTargetRect ? rawTargetRect.right : 0);
            const targetRect = rawTargetRect ? Object.assign({}, rawTargetRect, { right: Math.max(rawTargetRect.left + 20, clampedRight) }) : rawTargetRect;
            const cellHasInp = targetCell && (targetCell.tagName === 'INPUT' ? isEditableInput(targetCell) : Boolean(targetCell.querySelector && Array.from(targetCell.querySelectorAll('input')).some((x) => isEditableInput(x))));
            if (!targetCell) { allClearedOk = false; }
            else if (!cellHasInp && usePickingTable) {
              // On Picking tab, Deliv. Qty on parent row is display-only (editable on Item Overview!) — hand off cleanly without burning clicks!
              allClearedOk = false;
              hadLockedDelivOnPicking = true;
            } else {
              if (attempt >= 1 && targetRect && typeof pr.rowMidY === 'number') {
                sapClickPoint(targetRect.left + Math.min(24, Math.max(8, targetRect.width / 2)), pr.rowMidY);
                await waitForSapReady(6000, 160, 'Focusing upper row qty...');
              }
              const cr = await editQtyCellSafely(
                { delivQty: curDq, qtyCell: targetCell, rowMidY: pr.rowMidY, tr: pr.tr },
                0,
                targetRect,
                true,
                attempt !== 2
              );
              if (!cr.ok) {
                allClearedOk = false;
              } else {
                await waitForSapReady(16000, 220, 'Clearing upper row Deliv. Qty...');
                await delay(180);
              }
            }
          }

          // 2) Clear parent stale Picked Qty (e.g. Deliv. Qty already blank, Picked Qty still shows 5!)
          if (hasPick) {
            const pTblNow = detectPickingTable() || curTbl;
            const pRowNow = (pTblNow && pTblNow.rows && pTblNow.rows.find((rr) => !isBatchSubRow(rr) && isMatMatch(resolvedMat, rr.matNorm) && (!pr.itm || normItmNum(rr.itm) === normItmNum(pr.itm)))) || pr;
            const livePq = pRowNow ? pRowNow.pickedQty : curPq;
            if (!Number.isNaN(livePq) && livePq > 0.001) {
              const pCell = pRowNow && pRowNow.pickCell;
              const pRect = pTblNow && pTblNow.headerRects && pTblNow.headerRects.pickRect;
              if (!pCell) {
                allClearedOk = false;
              } else {
                emitStep2Beat('Clearing parent Picked Qty (' + livePq + ' -> 0): ' + resolvedMat, true);
                if (attempt >= 1 && pRect && typeof pRowNow.rowMidY === 'number') {
                  sapClickPoint(pRect.left + Math.min(24, Math.max(8, pRect.width / 2)), pRowNow.rowMidY);
                  await waitForSapReady(6000, 160, 'Focusing parent Picked Qty...');
                }
                const prClear = await editQtyCellSafely(
                  { delivQty: livePq, qtyCell: pCell, rowMidY: pRowNow.rowMidY, tr: pRowNow.tr },
                  0,
                  pRect,
                  true,
                  attempt !== 2
                );
                if (!prClear.ok) {
                  allClearedOk = false;
                } else {
                  await waitForSapReady(16000, 220, 'Clearing parent Picked Qty...');
                  await delay(220);
                }
              }
            }
          }
        }
        lastOk = allClearedOk;
        // Strictly verify BOTH Deliv. Qty and Picked Qty are clear on ALL parent rows!
        await waitForSapReady(10000, 180, 'Verifying parent row cleared...');
        const verifyTbl = usePickingTable ? (detectPickingTable() || detectItemTable()) : (detectItemTable() || detectPickingTable());
        const stillLeft = verifyTbl && verifyTbl.rows && verifyTbl.rows.some(needsClearRow);
        if (!stillLeft) return true;
        lastOk = false;
        if (!allClearedOk && usePickingTable && hadLockedDelivOnPicking) break;
        await delay(240);
      }
      return lastOk;
    }

    // STEP 3: Navigate BACK from Item Details -> Batch Split to Outbound Delivery Create: Overview!
    if (snap.mode === 'tab' || isOnItemDetailsScreen()) {
      emitStep2Beat('Returning to Overview: ' + row.mat, true);
      const backRes = await navigateBackFromItemDetails();
      if (!backRes.ok) return backRes;
      await waitForSapReady(16000, 160, 'Loading Overview...');
    }

    // STEP 4: On Overview, click Picking tab, then expand (+) on the line item to reveal Batch Structure
    const pickTab = findTabByPattern(/^picking$/i, 'pickingTab');
    if (!pickTab) return { ok: false, err: 'Picking tab not found on Overview — use "Pick Pick" once.' };
    flashEl(pickTab, '#1d4ed8');
    emitStep2Beat('Opening Picking tab: ' + row.mat, true);
    sapClick(pickTab);
    let pickTbl = null;
    let didPickScrollLeft = false;
    const ptStart = Date.now();
    let ptIdle = 0;
    while (Date.now() - ptStart < 24000) {
      const busy = isSapBusy();
      if (busy) { ptIdle = 0; emitStep2Beat('SAP loading Picking tab...'); }
      else ptIdle += 120;
      await delay(120);
      pickTbl = detectPickingTable();
      if (!busy && (!pickTbl || !pickTbl.rows || pickTbl.rows.length === 0) && !didPickScrollLeft && ptIdle >= 600) {
        didPickScrollLeft = true;
        if (scrollAllItemsTableLeft()) {
          await delay(240);
          pickTbl = detectPickingTable();
        }
      }
      if (!busy && pickTbl && pickTbl.rows && pickTbl.rows.length > 0) break;
      if (!busy && ptIdle >= 4500) break;
    }
    if (!pickTbl || pickTbl.rows.length === 0) {
      return { ok: false, err: 'Picking table not found for ' + row.mat + ' (stopped safely).' };
    }
    await waitForSapReady(12000, 150, 'Settling Picking table...');
    pickTbl = detectPickingTable() || pickTbl;

    const findParentPickRow = (tblObj) => {
      if (!tblObj || !tblObj.rows) return null;
      const cands = tblObj.rows.filter((pr) => !isBatchSubRow(pr) && isMatMatch(resolvedMatNorm, pr.matNorm));
      return (normItmNum(targetItm) > 0 ? cands.find((pr) => normItmNum(pr.itm) === normItmNum(targetItm)) : null) || cands[0] || null;
    };

    const usePickingExpand = currentState.batchSplitMode === 'with_picking_plus';
    let pickSubRows = pickTbl.rows.filter((pr) => isMatMatch(resolvedMatNorm, pr.matNorm) && isBatchSubRow(pr));
    let hadExpandIconOnPicking = false;

    if (pickSubRows.length === 0 && usePickingExpand) {
      // Adaptive busy-aware poll for B... [+] expand icon on Picking row (resets idle timer whenever SAP is busy!)
      let parentPickRow = null;
      let expandBtn = null;
      const pFindStart = Date.now();
      let pFindIdle = 0;
      while (Date.now() - pFindStart < 14000) {
        const busy = isSapBusy();
        if (busy) { pFindIdle = 0; emitStep2Beat('Waiting Picking [+] icon...'); }
        else pFindIdle += 180;
        const freshTbl = detectPickingTable() || pickTbl;
        if (freshTbl && freshTbl.rows && freshTbl.rows.length > 0) {
          pickTbl = freshTbl;
          const alreadySub = pickTbl.rows.filter((pr) => isMatMatch(resolvedMatNorm, pr.matNorm) && isBatchSubRow(pr));
          if (alreadySub.length > 0) {
            pickSubRows = alreadySub;
            break;
          }
          parentPickRow = findParentPickRow(pickTbl);
          if (parentPickRow) {
            expandBtn = findRowBatchExpandButton(parentPickRow, pickTbl);
            if (expandBtn && !busy) break;
            if (!busy && pFindIdle >= 1600) {
              const pInp = parentPickRow.pickCell && parentPickRow.pickCell.tagName === 'INPUT'
                ? parentPickRow.pickCell
                : (parentPickRow.pickCell && parentPickRow.pickCell.querySelector ? parentPickRow.pickCell.querySelector('input') : null);
              if (pInp && !isForbiddenQtyInput(pInp, pickTbl.headerRects.pickRect)) break;
            }
          }
        }
        if (!busy && pFindIdle >= 3400) break;
        await delay(180);
        autoAcceptSafeInfoDialog();
      }

      if (pickSubRows.length === 0 && parentPickRow) {
        const checkOpened = () => {
          const t2 = detectPickingTable();
          if (t2 && t2.rows && t2.rows.some((pr) => isMatMatch(resolvedMatNorm, pr.matNorm) && isBatchSubRow(pr))) {
            pickTbl = t2;
            pickSubRows = t2.rows.filter((pr) => isMatMatch(resolvedMatNorm, pr.matNorm) && isBatchSubRow(pr));
            return true;
          }
          return false;
        };

        // Busy-aware expand wait: NEVER fires a 2nd toggle click while SAP is still busy from click #1!
        const waitAndRetryExpand = async (initialClickTarget, runInitialClick) => {
          if (runInitialClick) runInitialClick();
          const expStart = Date.now();
          let idleSinceClick = 0;
          let lastActionTs = Date.now();
          let retryStage = 0;
          while (Date.now() - expStart < 22000) {
            await delay(180);
            autoAcceptSafeInfoDialog();
            const busy = isSapBusy();
            if (busy) {
              idleSinceClick = 0;
              emitStep2Beat('SAP expanding batch rows...');
              continue;
            }
            if (checkOpened()) return true;
            idleSinceClick += 180;
            // Only retry if SAP stayed completely idle >= 1600ms since last click (avoids accidental double-toggle!)
            if (Date.now() - lastActionTs >= 1600 && idleSinceClick >= 1600) {
              retryStage += 1;
              if (retryStage === 1) {
                const tFresh = detectPickingTable() || pickTbl;
                const pFresh = findParentPickRow(tFresh) || parentPickRow;
                const bFresh = findRowBatchExpandButton(pFresh, tFresh) || initialClickTarget;
                const innerTarget =
                  (bFresh && bFresh.querySelector && bFresh.querySelector('img, svg, i, button, [role="button"], [ct="B"], [ct="IB"], [class*="lsIcon"], span, a')) ||
                  (pFresh && pFresh.bSplitCell) || bFresh;
                if (innerTarget && isVisible(innerTarget)) {
                  sapClick(innerTarget);
                } else if (bFresh) {
                  sapClick(bFresh);
                }
                lastActionTs = Date.now();
                idleSinceClick = 0;
              } else if (retryStage === 2) {
                const tFresh = detectPickingTable() || pickTbl;
                const pFresh = findParentPickRow(tFresh) || parentPickRow;
                const bFresh = findRowBatchExpandButton(pFresh, tFresh) || initialClickTarget;
                const pt = getRowBatchSplitCoord(pFresh, tFresh, bFresh);
                if (pt) sapClickPoint(pt.cx, pt.cy);
                lastActionTs = Date.now();
                idleSinceClick = 0;
              } else if (retryStage === 3) {
                const tFresh = detectPickingTable() || pickTbl;
                const pFresh = findParentPickRow(tFresh) || parentPickRow;
                const bFresh = findRowBatchExpandButton(pFresh, tFresh) || initialClickTarget;
                if (bFresh && isVisible(bFresh)) {
                  sapClick(bFresh);
                  try { bFresh.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', code: 'Enter', keyCode: 13, which: 13, bubbles: true, cancelable: true })); } catch (e) {}
                }
                lastActionTs = Date.now();
                idleSinceClick = 0;
              } else {
                break;
              }
            }
          }
          return checkOpened();
        };

        if (expandBtn) {
          hadExpandIconOnPicking = true;
          flashEl(expandBtn, '#4338ca');
          await waitAndRetryExpand(expandBtn, () => sapClick(expandBtn));
        } else {
          // Last-resort coordinate probe directly inside the B... column cell if B... header exists and Picked Qty is locked
          const pInpCheck = parentPickRow.pickCell && parentPickRow.pickCell.tagName === 'INPUT'
            ? parentPickRow.pickCell
            : (parentPickRow.pickCell && parentPickRow.pickCell.querySelector ? parentPickRow.pickCell.querySelector('input') : null);
          const pickLocked = !pInpCheck || isForbiddenQtyInput(pInpCheck, pickTbl.headerRects.pickRect);
          const ptFallback = getRowBatchSplitCoord(parentPickRow, pickTbl, null);
          if (pickLocked && ptFallback && pickTbl.headerRects && pickTbl.headerRects.bSplitRect) {
            const hitEl = sapClickPoint(ptFallback.cx, ptFallback.cy);
            if (hitEl && hitEl.tagName !== 'INPUT') {
              hadExpandIconOnPicking = true;
              await waitAndRetryExpand(hitEl, null);
            }
          }
        }
      }
    }

    // STEP 5 (EXACT real SAP screenshot order):
    //   5A. FIRST fill Picked Qty on 9000.. row(s) + Enter (so 9000.. status turns C)
    //   5B. THEN clear the upper main line (item 10) leftover Deliv. Qty box to blank '' + Enter!
    //   5C. THEN close (+) expand -> OvrllPickStatus: C (Fully Picked)
    let pickedAny = false;
    if (pickSubRows.length > 0) {
      const usedPickRowItms = {};
      for (let i = 0; i < keptAllocs.length; i++) {
        const alloc = keptAllocs[i];
        const freshPickTbl = detectPickingTable() || pickTbl;
        const pRow =
          (alloc.itm ? freshPickTbl.rows.find((pr) => isMatMatch(resolvedMatNorm, pr.matNorm) && normItmNum(pr.itm) === normItmNum(alloc.itm)) : null) ||
          freshPickTbl.rows.find((pr) => isMatMatch(resolvedMatNorm, pr.matNorm) && isBatchSubRow(pr) && !usedPickRowItms[String(pr.itm || '')] && !Number.isNaN(pr.rowDelivQty) && Math.abs(pr.rowDelivQty - alloc.qty) < 0.001 && (Number.isNaN(pr.pickedQty) || pr.pickedQty <= 0.001)) ||
          freshPickTbl.rows.find((pr) => isMatMatch(resolvedMatNorm, pr.matNorm) && isBatchSubRow(pr) && !usedPickRowItms[String(pr.itm || '')] && !Number.isNaN(pr.rowDelivQty) && Math.abs(pr.rowDelivQty - alloc.qty) < 0.001) ||
          pickSubRows[i];
        if (!pRow) continue;
        if (pRow.itm) usedPickRowItms[String(pRow.itm)] = true;
        const pRes = await editQtyCellSafely(
          { delivQty: pRow.pickedQty, qtyCell: pRow.pickCell, rowMidY: pRow.rowMidY, tr: pRow.tr },
          alloc.qty,
          freshPickTbl.headerRects.pickRect,
          true,
          false
        );
        if (!pRes.ok) {
          return { ok: false, err: 'Picking Qty locked for ' + row.mat + (alloc.itm ? ' (' + alloc.itm + ')' : '') + ' — enter ' + alloc.qty + ' + Enter.' };
        }
        pickedAny = true;
        emitStep2Beat('Picked Qty filled (' + (i + 1) + '/' + keptAllocs.length + '): ' + row.mat, true);
        await waitForSapReady(14000, 220, 'SAP updating Picked status...');
        await delay(180);
      }
      // STEP 5B: NOW clear the upper main line (e.g. item 10 / 30) leftover Deliv. Qty box (blank '' / '0' -> Enter)!
      emitStep2Beat('Clearing upper row qty: ' + row.mat, true);
      let clearedPickParent = await clearParentBatchRemainder(resolvedMatNorm, true);
      if (!clearedPickParent && usePickingExpand) {
        // Fallback: switch to Item Overview FIRST (keep [+] expanded so Item Overview sees parent+child & clears leftover!) before collapsing!
        const ovwBack = findTabByPattern(/^item\\s*overview$/i);
        if (ovwBack) {
          sapClick(ovwBack);
          await waitForSapReady(14000, 180, 'Checking Item Overview parent row...');
          const clearedOvwParent = await clearParentBatchRemainder(resolvedMatNorm, false);
          if (clearedOvwParent) {
            clearedPickParent = true;
          } else {
            const ovwNow = detectItemTable();
            const liveRows = ovwNow ? matchSapRowsForPlan(ovwNow.rows, resolvedMatNorm, targetItm) : [];
            const liveEff = liveRows.length > 0 ? computeSapEffectiveQty(liveRows, ovwNow.rows.some((r) => !Number.isNaN(r.delivQty))) : null;
            if (liveEff && liveEff.isReliable && Math.abs(liveEff.qty - targetQty) <= 0.001) {
              clearedPickParent = true;
            }
          }
        }
        if (!clearedPickParent) {
          await collapseBatchStructureIfOpen(resolvedMatNorm, targetItm, false);
          const ovwAfterCollapse = detectItemTable();
          const cRows = ovwAfterCollapse ? matchSapRowsForPlan(ovwAfterCollapse.rows, resolvedMatNorm, targetItm) : [];
          const cEff = cRows.length > 0 ? computeSapEffectiveQty(cRows, ovwAfterCollapse.rows.some((r) => !Number.isNaN(r.delivQty))) : null;
          if (cEff && cEff.isReliable && Math.abs(cEff.qty - targetQty) <= 0.001) {
            clearedPickParent = true;
          }
        }
      }
      if (!clearedPickParent && usePickingExpand) {
        return { ok: false, err: 'Parent item extra/stale Picked Qty clear nahi hua for ' + row.mat + ' (Item ' + (targetItm || '') + ') — upper row Deliv./Picked Qty blank karke Enter dabayein.' };
      }
      await delay(280);
      autoAcceptSafeInfoDialog();
      // Also zero out any remaining un-deleted extra 9000.. batch rows in Picking tab if editable
      const freshPickEnd = detectPickingTable() || pickTbl;
      const extraPickRows = freshPickEnd.rows.filter((pr) => {
        if (!isMatMatch(resolvedMatNorm, pr.matNorm) || !isBatchSubRow(pr)) return false;
        return !keptAllocs.some((a) => a.itm && normItmNum(a.itm) === normItmNum(pr.itm));
      });
      for (let e = 0; e < extraPickRows.length; e++) {
        const er = extraPickRows[e];
        if (!Number.isNaN(er.pickedQty) && er.pickedQty > 0.001) {
          await editQtyCellSafely(
            { delivQty: er.pickedQty, qtyCell: er.pickCell, rowMidY: er.rowMidY, tr: er.tr },
            0,
            freshPickEnd.headerRects.pickRect,
            true,
            false
          );
          await delay(280);
        }
      }
    } else {
      if (usePickingExpand && hadExpandIconOnPicking) {
        return { ok: false, err: 'Picking (+) expand nahi hua for ' + row.mat + ' — B... column ka [+] icon manually dabayein.' };
      }
      const pMatches = matchSapRowsForPlan(pickTbl.rows, resolvedMatNorm, targetItm);
      const pRow = pMatches.find((pr) => !Number.isNaN(pr.rowDelivQty) && Math.abs(pr.rowDelivQty - targetQty) < 0.001) ||
                   pMatches[0];
      if (!pRow) {
        if (!usePickingExpand) {
          pickedAny = true;
        } else {
          return { ok: false, err: 'Line ' + row.mat + ' not found in Picking tab.' };
        }
      } else {
        const inp = pRow.pickCell && pRow.pickCell.tagName === 'INPUT'
          ? pRow.pickCell
          : (pRow.pickCell && pRow.pickCell.querySelector ? pRow.pickCell.querySelector('input') : null);
        if (!usePickingExpand && (!inp || isForbiddenQtyInput(inp, pickTbl.headerRects.pickRect))) {
          // Simple Batch Split Only (No + Expand): SAP locks main-row Picked Qty until expanded; do NOT expand (+)!
          pickedAny = true;
        } else if (usePickingExpand && (!inp || isForbiddenQtyInput(inp, pickTbl.headerRects.pickRect))) {
          return { ok: false, err: 'Picking Qty box locked/missing for ' + row.mat + ' — expand (+) B... icon first.' };
        } else {
          const pRes = await editQtyCellSafely(
            { delivQty: pRow.pickedQty, qtyCell: pRow.pickCell, rowMidY: pRow.rowMidY, tr: pRow.tr },
            targetQty,
            pickTbl.headerRects.pickRect,
            true,
            false
          );
          if (!pRes.ok) {
            if (!usePickingExpand) {
              pickedAny = true;
            } else {
              return { ok: false, err: 'Picking Qty locked for ' + row.mat + ' — enter ' + targetQty + ' + Enter.' };
            }
          } else {
            pickedAny = true;
          }
        }
      }
    }

    if (!pickedAny) {
      return { ok: false, err: 'Picking row missing for ' + row.mat };
    }
    await delay(380);

    // STEP 6: Always keep Batch Structure CLOSED (Main items) — NEVER click "All items" (which re-expands Batch Structure for Item 10)!
    await collapseBatchStructureIfOpen(resolvedMatNorm, targetItm, true);
    ovwTab = findTabByPattern(/^item\\s*overview$/i);
    if (ovwTab) {
      sapClick(ovwTab);
      await waitForSapReady(10000, 120, 'Returning to Item Overview...');
      const ovStart = Date.now();
      while (Date.now() - ovStart < 4000) {
        if (detectItemTable()) break;
        await delay(100);
      }
    }
    await collapseBatchStructureIfOpen(resolvedMatNorm, targetItm, false);
    return { ok: true, allocations: keptAllocs };
  }

  async function verifyAndSyncPickingForAtpLines(atpLines) {
    if (!Array.isArray(atpLines) || atpLines.length === 0) return { ok: true, errors: [] };
    const pickTab = findTabByPattern(/^picking$/i, 'pickingTab');
    if (!pickTab) return { ok: true, errors: [] };
    flashEl(pickTab, '#1d4ed8');
    sapClick(pickTab);
    await waitForSapReady(10000, 140, 'Opening Picking tab for ATP sync...');

    let pickTbl = null;
    const waitPickStart = Date.now();
    while (Date.now() - waitPickStart < 3500) {
      const cand = detectPickingTable();
      if (cand && cand.rows && cand.rows.length > 0) {
        pickTbl = cand;
        break;
      }
      await delay(140);
    }
    const errors = [];
    if (pickTbl && pickTbl.rows && pickTbl.rows.length > 0) {
      for (let i = 0; i < atpLines.length; i++) {
        const ln = atpLines[i];
        const targetItmNum = normItmNum(ln.itm);
        const findTargets = (tblNow) => {
          const child = tblNow.rows.find((pr) => isMatMatch(ln.mk, pr.matNorm) && /^9\\d{3,}/.test(String(pr.itm || '')));
          const parent = tblNow.rows.find((pr) => !/^9\\d{3,}/.test(String(pr.itm || '')) && isMatMatch(ln.mk, pr.matNorm) && (!targetItmNum || normItmNum(pr.itm) === targetItmNum));
          const pRow = child || (targetItmNum > 0 ? tblNow.rows.find((pr) => isMatMatch(ln.mk, pr.matNorm) && normItmNum(pr.itm) === targetItmNum) : null) || matchSapRowsForPlan(tblNow.rows, ln.mk, ln.itm)[0];
          return { child, parent, pRow };
        };
        const findPickingPageBtn = (t, dir) => {
          try {
            const seed = (t && (t.headerRow || (t.rows && t.rows[0] && t.rows[0].tr))) || null;
            if (!seed) return null;
            let box = seed.parentElement;
            const reLabel = dir === 'down'
              ? /\\b(page\\s*down|next\\s*page|scroll\\s*down|one\\s*page\\s*down)\\b/i
              : /\\b(page\\s*up|prev(?:ious)?\\s*page|scroll\\s*up|one\\s*page\\s*up)\\b/i;
            for (let up = 0; up < 7 && box && box !== document.body && box !== document.documentElement; up++) {
              if (hudEl && hudEl.contains(box)) break;
              const btns = box.querySelectorAll('button, [role="button"], [title], [aria-label], [class*="Scrl"], [class*="scrl"]');
              for (let j = 0; j < btns.length; j++) {
                const el = btns[j];
                if (!isVisible(el) || isButtonDisabled(el) || isForbiddenNavEl(el)) continue;
                if (hudEl && hudEl.contains(el)) continue;
                const meta = [el.getAttribute('title') || '', el.getAttribute('aria-label') || ''].join(' ').trim();
                if (meta && reLabel.test(meta)) return el;
                const cls = String(el.className || '');
                const idStr = String(el.id || '');
                if (dir === 'down' && /vscrl|urscrl|lsscrl/i.test(cls + ' ' + idStr) && /pagedn|pgdn|next|btn.*down|dwn/i.test(cls + ' ' + idStr) && !/hscrl|left|right|prev|\\bup\\b/i.test(cls + ' ' + idStr)) return el;
                if (dir === 'up' && /vscrl|urscrl|lsscrl/i.test(cls + ' ' + idStr) && /pageup|pgup|prev|btn.*up/i.test(cls + ' ' + idStr) && !/hscrl|left|right|next|down|dwn/i.test(cls + ' ' + idStr)) return el;
              }
              box = box.parentElement;
            }
          } catch (e) {}
          return null;
        };
        const pagePickingTable = async (dir) => {
          const curP = detectPickingTable() || pickTbl;
          if (!curP || !curP.rows || curP.rows.length === 0) return null;
          const prevSig = curP.rows.map((r) => (r.itm || '') + ':' + (r.matNorm || '')).join('|');
          const rPick = dir === 'down' ? (curP.rows[curP.rows.length - 1] || curP.rows[0]) : curP.rows[0];
          const cell = (rPick && (rPick.pickCell || rPick.matCell || rPick.tr)) || document.activeElement || document.body;
          const target = cell && cell.tagName === 'INPUT' ? cell : (cell && cell.querySelector ? (cell.querySelector('input, [tabindex]') || cell) : cell);
          const key = dir === 'down' ? 'PageDown' : 'PageUp';
          const kc = dir === 'down' ? 34 : 33;
          try { if (target && target.focus) target.focus(); } catch (e) {}
          try {
            const ko = { key, code: key, keyCode: kc, which: kc, bubbles: true, cancelable: true };
            target.dispatchEvent(new KeyboardEvent('keydown', ko));
            target.dispatchEvent(new KeyboardEvent('keyup', ko));
          } catch (e) {}
          await delay(320);
          await waitForSapReady(3500, 130, 'Scrolling Picking rows...');
          let nextP = detectPickingTable();
          let nSig = (nextP && nextP.rows) ? nextP.rows.map((r) => (r.itm || '') + ':' + (r.matNorm || '')).join('|') : '';
          if (!nextP || nSig === prevSig) {
            const sbBtn = findPickingPageBtn(nextP || curP, dir);
            if (sbBtn) {
              try { sapClick(sbBtn); } catch (e) {}
              await delay(320);
              await waitForSapReady(3500, 130, 'Scrolling Picking page...');
              nextP = detectPickingTable() || nextP;
            }
          }
          return nextP;
        };
        let tgs = findTargets(pickTbl);
        if (!tgs.pRow && pickTbl.rows.length > 0) {
          const origSig = pickTbl.rows.map((r) => (r.itm || '') + ':' + (r.matNorm || '')).join('|');
          let lastSig = origSig;
          for (let pd = 0; pd < 15 && !tgs.pRow; pd++) {
            const nextP = await pagePickingTable('down');
            if (!nextP || !nextP.rows || nextP.rows.length === 0) break;
            const nSig = nextP.rows.map((r) => (r.itm || '') + ':' + (r.matNorm || '')).join('|');
            pickTbl = nextP;
            tgs = findTargets(pickTbl);
            if (nSig === lastSig) break;
            lastSig = nSig;
          }
          if (!tgs.pRow) {
            lastSig = pickTbl.rows.map((r) => (r.itm || '') + ':' + (r.matNorm || '')).join('|');
            for (let pu = 0; pu < 15 && !tgs.pRow; pu++) {
              const prevP = await pagePickingTable('up');
              if (!prevP || !prevP.rows || prevP.rows.length === 0) break;
              const pSig = prevP.rows.map((r) => (r.itm || '') + ':' + (r.matNorm || '')).join('|');
              pickTbl = prevP;
              tgs = findTargets(pickTbl);
              if (pSig === lastSig) break;
              lastSig = pSig;
            }
          }
        }
        // If a 9000.. batch split child exists, clear any stale Picked Qty on the parent row (fixes Msg 632 VL)!
        if (tgs.child && tgs.parent && !Number.isNaN(tgs.parent.pickedQty) && tgs.parent.pickedQty > 0.001) {
          setStatus('[ATP Pick] Clearing stale parent Picked Qty ' + ln.mat + ' (' + tgs.parent.pickedQty + ' -> 0)...');
          await editQtyCellSafely(
            { delivQty: tgs.parent.pickedQty, qtyCell: tgs.parent.pickCell, rowMidY: tgs.parent.rowMidY, tr: tgs.parent.tr },
            0,
            pickTbl.headerRects.pickRect,
            true,
            true
          );
          await waitForSapReady(10000, 160, 'Clearing parent Picked Qty...');
          pickTbl = detectPickingTable() || pickTbl;
          tgs = findTargets(pickTbl);
        }
        const pRow = tgs.pRow;
        if (!pRow) continue;
        const inp = pRow.pickCell && pRow.pickCell.tagName === 'INPUT'
          ? pRow.pickCell
          : (pRow.pickCell && pRow.pickCell.querySelector ? pRow.pickCell.querySelector('input') : null);
        if (!inp || isForbiddenQtyInput(inp, pickTbl.headerRects.pickRect)) continue;
        if (Number.isNaN(pRow.pickedQty) || Math.abs(pRow.pickedQty - ln.targetQty) > 0.001) {
          setStatus('[ATP Pick] Setting Picked Qty ' + ln.mat + ' -> ' + ln.targetQty + '...');
          await editQtyCellSafely(
            { delivQty: pRow.pickedQty, qtyCell: pRow.pickCell, rowMidY: pRow.rowMidY, tr: pRow.tr },
            ln.targetQty,
            pickTbl.headerRects.pickRect,
            true
          );
          await waitForSapReady(10000, 160, 'Verifying ATP Picked Qty...');
        }
        // Strict Read-Back Verification + single safe retry if SAP held previous Picked Qty
        pickTbl = detectPickingTable() || pickTbl;
        tgs = findTargets(pickTbl);
        if (tgs.child && tgs.parent && !Number.isNaN(tgs.parent.pickedQty) && tgs.parent.pickedQty > 0.001) {
          await editQtyCellSafely(
            { delivQty: tgs.parent.pickedQty, qtyCell: tgs.parent.pickCell, rowMidY: tgs.parent.rowMidY, tr: tgs.parent.tr },
            0,
            pickTbl.headerRects.pickRect,
            true,
            true
          );
          await waitForSapReady(8000, 150, 'Re-clearing parent Picked Qty...');
          pickTbl = detectPickingTable() || pickTbl;
          tgs = findTargets(pickTbl);
        }
        const chkRow = tgs.pRow;
        const chkInp = chkRow && chkRow.pickCell && chkRow.pickCell.tagName === 'INPUT'
          ? chkRow.pickCell
          : (chkRow && chkRow.pickCell && chkRow.pickCell.querySelector ? chkRow.pickCell.querySelector('input') : null);
        if (chkRow && chkInp && !isForbiddenQtyInput(chkInp, pickTbl.headerRects.pickRect)) {
          if (Number.isNaN(chkRow.pickedQty) || Math.abs(chkRow.pickedQty - ln.targetQty) > 0.001) {
            await editQtyCellSafely(
              { delivQty: chkRow.pickedQty, qtyCell: chkRow.pickCell, rowMidY: chkRow.rowMidY, tr: chkRow.tr },
              ln.targetQty,
              pickTbl.headerRects.pickRect,
              true
            );
            await waitForSapReady(8000, 150, 'Re-verifying ATP Picked Qty...');
            pickTbl = detectPickingTable() || pickTbl;
            tgs = findTargets(pickTbl);
          }
          const finalRow = tgs.pRow;
          if (!finalRow || Number.isNaN(finalRow.pickedQty) || Math.abs(finalRow.pickedQty - ln.targetQty) > 0.001) {
            errors.push('ATP Picked Qty mismatch ' + ln.mat + ': SAP ' + (finalRow ? finalRow.pickedQty : '?') + ' != ' + ln.targetQty);
          }
        }
        if (tgs.child && tgs.parent && !Number.isNaN(tgs.parent.pickedQty) && tgs.parent.pickedQty > 0.001) {
          errors.push('Stale parent Picked Qty remained on ' + ln.mat + ' (' + tgs.parent.pickedQty + ')');
        }
      }
    }

    const ovwTab = findTabByPattern(/^item\\s*overview$/i);
    if (ovwTab) {
      sapClick(ovwTab);
      await waitForSapReady(10000, 120, 'Returning to Item Overview...');
      const waitOvwStart = Date.now();
      while (Date.now() - waitOvwStart < 3500) {
        const ot = detectItemTable();
        if (ot && ot.rows && ot.rows.length > 0 && ot.source !== 'row-first') break;
        await delay(130);
      }
    }
    return { ok: errors.length === 0, err: errors[0] || '', errors };
  }

  async function scanItemRowsViaPageDown(baseTbl, seedRows, stopEarlyFn, opts) {
    const startTbl = baseTbl || detectItemTable();
    if (!startTbl || !Array.isArray(startTbl.rows) || startTbl.rows.length === 0) return null;
    const returnToTop = !(opts && opts.returnToTop === false);
    const maxHops = Math.max(1, Math.min(15, Number((opts && opts.maxHops) || 6)));
    const pgAcc = [];
    const pgSeen = new Set();
    (Array.isArray(seedRows) && seedRows.length > 0 ? seedRows : startTbl.rows).forEach((r) => mergeScannedRow(pgAcc, pgSeen, r));
    const rowSig = (t) => (t && Array.isArray(t.rows))
      ? t.rows.map((r) => (r.itm || '') + ':' + (r.matNorm || '')).join('|')
      : '';
    const pickFocusAnchor = (t, useLast) => {
      if (!t || !Array.isArray(t.rows) || t.rows.length === 0) return (t && t.headerRow) || document.activeElement || document.body;
      const idx = useLast ? t.rows.length - 1 : 0;
      const rPick = t.rows[idx] || t.rows[0];
      if (rPick && rPick.qtyCell) {
        const inp = rPick.qtyCell.tagName === 'INPUT' ? rPick.qtyCell : (rPick.qtyCell.querySelector ? rPick.qtyCell.querySelector('input, [tabindex]') : null);
        if (inp) return inp;
      }
      if (rPick && rPick.matCell) {
        const inp2 = rPick.matCell.tagName === 'INPUT' ? rPick.matCell : (rPick.matCell.querySelector ? rPick.matCell.querySelector('input, [tabindex]') : null);
        if (inp2) return inp2;
      }
      return (rPick && (rPick.qtyCell || rPick.matCell || rPick.tr)) || t.headerRow || document.activeElement || document.body;
    };
    const findTablePageBtn = (t, dir) => {
      try {
        const seed = (t && (t.headerRow || (t.rows && t.rows[0] && t.rows[0].tr))) || null;
        if (!seed) return null;
        let box = seed.parentElement;
        const reLabel = dir === 'down'
          ? /\\b(page\\s*down|next\\s*page|scroll\\s*down|one\\s*page\\s*down)\\b/i
          : /\\b(page\\s*up|prev(?:ious)?\\s*page|scroll\\s*up|one\\s*page\\s*up)\\b/i;
        for (let up = 0; up < 7 && box && box !== document.body && box !== document.documentElement; up++) {
          if (hudEl && hudEl.contains(box)) break;
          const btns = box.querySelectorAll('button, [role="button"], [title], [aria-label], [class*="Scrl"], [class*="scrl"]');
          for (let i = 0; i < btns.length; i++) {
            const el = btns[i];
            if (!isVisible(el) || isButtonDisabled(el) || isForbiddenNavEl(el)) continue;
            if (hudEl && hudEl.contains(el)) continue;
            const meta = [
              el.getAttribute('title') || '',
              el.getAttribute('aria-label') || '',
            ].join(' ').trim();
            if (meta && reLabel.test(meta)) return el;
            const cls = String(el.className || '');
            const idStr = String(el.id || '');
            if (dir === 'down' && /vscrl|urscrl|lsscrl/i.test(cls + ' ' + idStr) && /pagedn|pgdn|next|btn.*down|dwn/i.test(cls + ' ' + idStr) && !/hscrl|left|right|prev|\\bup\\b/i.test(cls + ' ' + idStr)) {
              return el;
            }
            if (dir === 'up' && /vscrl|urscrl|lsscrl/i.test(cls + ' ' + idStr) && /pageup|pgup|prev|btn.*up/i.test(cls + ' ' + idStr) && !/hscrl|left|right|next|down|dwn/i.test(cls + ' ' + idStr)) {
              return el;
            }
          }
          box = box.parentElement;
        }
      } catch (e) {}
      return null;
    };
    const fireKey = (el, key, code, keyCode) => {
      try { if (el && el.focus) el.focus(); } catch (e) {}
      try {
        const kOpts = { key, code, keyCode, which: keyCode, bubbles: true, cancelable: true };
        el.dispatchEvent(new KeyboardEvent('keydown', kOpts));
        el.dispatchEvent(new KeyboardEvent('keyup', kOpts));
      } catch (e) {}
    };
    const stepPage = async (fromTbl, dir, useLastAnchor) => {
      const prevSig = rowSig(fromTbl);
      const isDown = dir === 'down';
      const key = isDown ? 'PageDown' : 'PageUp';
      const kc = isDown ? 34 : 33;
      const liveTarget = pickFocusAnchor(fromTbl, useLastAnchor);
      fireKey(liveTarget, key, key, kc);
      await delay(340);
      await waitForSapReady(4000, 140, 'Scrolling virtual SAP rows...');
      let nextTbl = detectItemTable();
      if (!nextTbl || !nextTbl.rows || nextTbl.rows.length === 0) return { tbl: null, moved: false };
      let nextSig = rowSig(nextTbl);
      if (nextSig === prevSig) {
        await delay(280);
        await waitForSapReady(3000, 120, 'Waiting for virtual SAP rows...');
        const waitTbl = detectItemTable();
        if (waitTbl && waitTbl.rows && waitTbl.rows.length > 0) {
          nextTbl = waitTbl;
          nextSig = rowSig(nextTbl);
        }
      }
      // Fallback: if synthetic PageDown/PageUp key was ignored by SAP WebGUI virtual table, click its native vertical page button once
      if (nextSig === prevSig) {
        const sbBtn = findTablePageBtn(nextTbl, dir);
        if (sbBtn) {
          try { sapClick(sbBtn); } catch (e) {}
          await delay(340);
          await waitForSapReady(4000, 140, 'Scrolling SAP table page...');
          const sbTbl = detectItemTable();
          if (sbTbl && sbTbl.rows && sbTbl.rows.length > 0) {
            nextTbl = sbTbl;
            nextSig = rowSig(nextTbl);
          }
        }
      }
      return { tbl: nextTbl, moved: nextSig !== prevSig };
    };

    let curTbl = startTbl;
    let didPageDown = 0;
    let retriedFocus = false;
    let matchedEarly = Boolean(stopEarlyFn && stopEarlyFn(pgAcc, curTbl));

    // Phase 1: Scan DOWN from current position
    for (let hop = 0; hop < maxHops && !matchedEarly; hop++) {
      const stepRes = await stepPage(curTbl, 'down', retriedFocus);
      if (!stepRes.tbl) break;
      curTbl = stepRes.tbl;
      curTbl.rows.forEach((r) => mergeScannedRow(pgAcc, pgSeen, r));
      if (stopEarlyFn && stopEarlyFn(pgAcc, curTbl)) {
        matchedEarly = true;
        break;
      }
      if (!stepRes.moved) {
        if (!retriedFocus && curTbl.rows.length >= 2) {
          retriedFocus = true;
          continue;
        }
        break;
      }
      didPageDown += 1;
      retriedFocus = false;
    }

    // Phase 2: Bidirectional UP sweep!
    // Runs whenever:
    //  - returnToTop is true (full scan / Final Verification returns to row 1 AND merges any missed top rows), OR
    //  - stopEarlyFn was NOT yet satisfied going down (e.g. Batch Split / Delete started on page 2 and target sits on page 1!)
    const needUpSweep = (returnToTop && (didPageDown > 0 || !stopEarlyFn)) || (!matchedEarly && Boolean(stopEarlyFn));
    if (needUpSweep) {
      const maxUpHops = returnToTop ? Math.max(didPageDown + 2, maxHops) : maxHops;
      let upRetried = false;
      for (let up = 0; up < maxUpHops; up++) {
        if (!returnToTop && stopEarlyFn && stopEarlyFn(pgAcc, curTbl)) break;
        const upRes = await stepPage(detectItemTable() || curTbl, 'up', upRetried);
        if (!upRes.tbl) break;
        curTbl = upRes.tbl;
        curTbl.rows.forEach((r) => mergeScannedRow(pgAcc, pgSeen, r));
        if (!returnToTop && stopEarlyFn && stopEarlyFn(pgAcc, curTbl)) break;
        if (!upRes.moved) {
          if (!upRetried && curTbl.rows.length >= 2) {
            upRetried = true;
            continue;
          }
          break;
        }
        upRetried = false;
      }
      if (returnToTop) {
        await waitForSapReady(2500, 110);
        const backTbl = detectItemTable();
        if (backTbl && backTbl.rows && backTbl.rows.length > 0) curTbl = backTbl;
      }
    }
    return { tbl: curTbl, rows: pgAcc, didPageDown };
  }

  async function runStep2FillSkus(overridePlan, overridePolicy) {
    const job = getActiveJob();
    if (!job) return { ok: false, verified: false, msg: 'No active SO in queue.', blockingErrors: ['Queue empty'] };
    const isMultiObdSplit = Boolean(job.order && Number(job.order.splitTotal || 1) > 1);

    const policy = (overridePolicy === 'skip_short' || overridePolicy === 'take_atp' || overridePolicy === 'strict')
      ? overridePolicy
      : (currentState.stockPolicy || (strictMatchMode ? 'strict' : 'take_atp'));

    // SAFETY: If a stale "Delete items" confirmation dialog was left open, safely dismiss it (Cancel/No) instead of deleting a valid SKU!
    if (clickDeleteConfirmCancel()) {
      await delay(420);
    }

    // Ensure horizontal scrollbar is scrolled LEFT so Itm | Material | Deliv. Qty | Un are all visible!
    if (scrollAllItemsTableLeft()) {
      await delay(280);
    }

    // Wait for SAP WebGUI to finish painting the newly loaded Sales Order before scanning rows!
    await waitForSapReady(14000, 140, 'Syncing All Items with SAP...');

    // Ensure we start on Item Overview
    if (!detectItemTable()) {
      const ovw = findTabByPattern(/^item\\s*overview$/i);
      if (ovw) { sapClick(ovw); await waitForSapReady(10000, 150, 'Opening Item Overview...'); }
      if (scrollAllItemsTableLeft()) await delay(260);
    }
    let tbl = detectItemTable();
    // Wait briefly for real table headers (never make destructive delete/split decisions off row-first fallback!)
    if (tbl && tbl.source === 'row-first') {
      const hdrWaitStart = Date.now();
      while (Date.now() - hdrWaitStart < 3200) {
        await delay(220);
        const recheck = detectItemTable();
        if (recheck && recheck.rows.length > 0 && recheck.source !== 'row-first') {
          tbl = recheck;
          break;
        }
      }
    }
    if (!tbl || tbl.rows.length === 0) {
      return { ok: false, verified: false, msg: 'All Items table not found on screen.', blockingErrors: ['All Items table missing'] };
    }
    // Wait for row count to stabilize across two quick reads so mid-paint SAP tables never mis-trigger delete/skip!
    const prevCnt = tbl.rows.length;
    await delay(240);
    const stabTbl = detectItemTable();
    if (stabTbl && stabTbl.rows.length > 0 && (stabTbl.rows.length !== prevCnt || stabTbl.source !== 'row-first')) {
      tbl = stabTbl;
    }
    // If table was scrolled right (Deliv. Qty NaN), scroll left once more and re-read!
    if (tbl.rows.some((r) => Number.isNaN(r.delivQty))) {
      scrollAllItemsTableLeft();
      await delay(300);
      const reread = detectItemTable();
      if (reread && reread.rows.length > 0) tbl = reread;
    }

    if (tbl.source === 'row-first') {
      lastLineReport = [];
      return {
        ok: false,
        verified: false,
        tableNotSettled: true,
        msg: 'STOPPED (Safe Guard): SAP table headers fully load nahi hue — galat delete/split se bachne ke liye ruka gaya. Dubara "2. Match & Prep" dabayein.',
        blockingErrors: ['Table headers not settled'],
      };
    }

    // CRITICAL v7.8 GUARD: Verify open SAP order matches active queue job (Ship-to Party / Sales Order) BEFORE any delete or batch edit!
    const openId = detectOpenOrderIdentity();
    const idCheck = checkOpenOrderMatchesJob(openId, job);
    if (idCheck.status === 'MISMATCH') {
      lastLineReport = [];
      const queueHint = findQueueMatchNoteForOpenId(openId);
      return {
        ok: false,
        verified: false,
        wrongOpenOrder: true,
        msg: 'WRONG ORDER OPEN! ' + idCheck.reason + queueHint + ' — Koi delete/edit nahi kiya. VL01N Initial screen (Order:*) kholein ya sahi SO select karein.',
        blockingErrors: ['Wrong SO open: ' + idCheck.openLabel],
      };
    }

    const basePlan = overridePlan || ensureLineSelectionsForJob(job);
    const workPlan = {};
    Object.keys(basePlan).forEach((k) => {
      if (k === '__planSig') return;
      const val = basePlan[k];
      if (!val || typeof val !== 'object') return;
      const entry = Object.assign({}, val);
      // When running Force OBD / Skip Short, restore baseline Demand qty on untouched queue items so policy reacts cleanly
      if (entry.source === 'queue' && typeof entry.origQty === 'number' && !entry.manualEdited) {
        entry.qty = entry.origQty;
      }
      workPlan[k] = entry;
    });
    const isSharedSo = isSharedSoInQueue(job);
    const initialKeys = Object.keys(workPlan).filter((k) => workPlan[k] && workPlan[k].checked && Number(workPlan[k].qty) > 0);
    const vScroller = findVerticalItemScroller(tbl);
    let scannedRows = tbl.rows;
    if (vScroller) {
      const hasAllTop = initialKeys.every((mk) => matchSapRowsForPlan(tbl.rows, mk, workPlan[mk].itm).length > 0);
      if (!hasAllTop) {
        const scRes = await scanAllItemRowsAcrossScroll(vScroller, (rowsSoFar) =>
          initialKeys.every((mk) => matchSapRowsForPlan(rowsSoFar, mk, workPlan[mk].itm).length > 0)
        );
        if (scRes) {
          tbl = scRes.tbl;
          scannedRows = scRes.rows;
        }
      }
    }
    // Multi-OBD safety rescan: if any expected SKU is missing on first scan (e.g. SAP opened in "Main items" filtered view or scrolled down),
    // switch to "All items", reset scroll to top, wait briefly, and re-scan before raising MULTI-OBD MISSING SKU!
    if (initialKeys.some((mk) => matchSapRowsForPlan(scannedRows, mk, workPlan[mk].itm).length === 0)) {
      const allItemsBtn = findAllItemsButton();
      let didRescanTrigger = false;
      if (allItemsBtn && !isButtonDisabled(allItemsBtn)) {
        sapClick(allItemsBtn);
        await waitForSapReady(8000, 160, 'Loading All items before SKU check...');
        didRescanTrigger = true;
      }
      if (scrollAllItemsTableLeft()) didRescanTrigger = true;
      if (vScroller && vScroller.scrollTop > 0) {
        vScroller.scrollTop = 0;
        try { vScroller.dispatchEvent(new Event('scroll', { bubbles: true })); } catch (e) {}
        await delay(220);
        didRescanTrigger = true;
      }
      if (didRescanTrigger) {
        await delay(220);
        const reTbl = detectItemTable();
        if (reTbl && reTbl.rows && reTbl.rows.length > 0 && reTbl.source !== 'row-first') {
          tbl = reTbl;
          scannedRows = reTbl.rows;
          const reScroll = findVerticalItemScroller(reTbl);
          if (reScroll && initialKeys.some((mk) => matchSapRowsForPlan(scannedRows, mk, workPlan[mk].itm).length === 0)) {
            const scRes2 = await scanAllItemRowsAcrossScroll(reScroll, (rowsSoFar) =>
              initialKeys.every((mk) => matchSapRowsForPlan(rowsSoFar, mk, workPlan[mk].itm).length > 0)
            );
            if (scRes2) {
              tbl = scRes2.tbl;
              scannedRows = scRes2.rows;
            }
          }
        }
      }
      // Fast virtual-scroll fallback (PageDown) whenever any demand SKU is still missing — even if an outer DOM vScroller existed (SAP WebGUI virtualizes rows past row 8)
      if (initialKeys.some((mk) => matchSapRowsForPlan(scannedRows, mk, workPlan[mk].itm).length === 0)) {
        const pgRes = await scanItemRowsViaPageDown(
          tbl,
          scannedRows,
          (rowsSoFar) => initialKeys.every((mk) => matchSapRowsForPlan(rowsSoFar, mk, workPlan[mk].itm).length > 0),
          { returnToTop: true, maxHops: 15 }
        );
        if (pgRes) {
          scannedRows = pgRes.rows;
          if (pgRes.tbl && pgRes.tbl.rows && pgRes.tbl.rows.length > 0) tbl = pgRes.tbl;
        }
      }
      // Double-check open order identity AFTER All items load — if a completely different SO/party is open, report WRONG ORDER instead of MISSING SKU!
      const openIdRe = detectOpenOrderIdentity();
      const idCheckRe = checkOpenOrderMatchesJob(openIdRe, job);
      if (idCheckRe.status === 'MISMATCH') {
        lastLineReport = [];
        const queueHintRe = findQueueMatchNoteForOpenId(openIdRe);
        return {
          ok: false,
          verified: false,
          wrongOpenOrder: true,
          msg: 'WRONG ORDER OPEN! ' + idCheckRe.reason + queueHintRe + ' — Koi delete/edit nahi kiya. VL01N Initial screen (Order:*) kholein ya sahi SO select karein.',
          blockingErrors: ['Wrong SO open: ' + idCheckRe.openLabel],
        };
      }
    }
    const delivColVisible = scannedRows.some((r) => !Number.isNaN(r.delivQty));
    const report = [];
    const blockingErrors = [];
    const partialToSplit = [];
    const atpAdjustedLines = [];
    const varianceLines = [];
    let planAdjusted = false;
    let skippedMissingCount = 0;
    const autoDroppedMissingKeys = [];

    // 1. Check live SAP ATP availability against Demand under the active policy ('take_atp' | 'skip_short' | 'strict')
    for (let i = 0; i < initialKeys.length; i++) {
      const mk = initialKeys[i];
      const plan = workPlan[mk];
      const wantQty = Number(plan.qty);
      const origDemandForVar = Number(plan.origQty || plan.fullDemandQty || wantQty) || wantQty;
      const sapRows = matchSapRowsForPlan(scannedRows, mk, plan.itm);
      if (sapRows.length === 0) {
        if (policy === 'strict' || isMultiObdSplit || isSharedSo) {
          blockingErrors.push((isSharedSo ? '03 RETAIL SHARED-SO MISSING SKU: ' : (isMultiObdSplit ? 'MULTI-OBD MISSING SKU: ' : 'MISSING SKU: ')) + plan.mat + ' (OBD save roka gaya — koi SKU miss nahi hone diya jayega)');
          report.push({ mat: plan.mat, qty: wantQty, state: 'MISSING ON SAP!' });
        } else {
          workPlan[mk].checked = false;
          autoDroppedMissingKeys.push(mk);
          planAdjusted = true;
          skippedMissingCount += 1;
          varianceLines.push({
            mk,
            mat: plan.mat,
            itm: plan.itm || '',
            demandQty: origDemandForVar,
            punchedQty: 0,
            shortQty: origDemandForVar,
            reason: 'SAP_LINE_DROPPED',
            note: 'SAP line dropped / missing (' + origDemandForVar + ' bags short)',
          });
          report.push({ mat: plan.mat, qty: 0, state: 'SKIPPED (SAP DROPPED)' });
        }
        continue;
      }
      // SAFE GUARD: If same material appears on MULTIPLE distinct SAP main item numbers (#20, #40, #70)
      // and this plan line has NO itemNo, never guess or merge them blindly!
      if (normItmNum(plan.itm) === 0) {
        const distinctMainItms = Array.from(new Set(
          sapRows.filter((r) => !isBatchSubRow(r)).map((r) => normItmNum(r.itm)).filter((n) => n > 0)
        ));
        if (distinctMainItms.length > 1) {
          blockingErrors.push('AMBIGUOUS ITEM: ' + plan.mat + ' has multiple SO items (' + distinctMainItms.map((n) => '#' + n).join(', ') + ') — Item No missing!');
          report.push({ mat: plan.mat, qty: wantQty, state: 'ITEM NO MISSING!' });
          continue;
        }
      }
      const matchedMatLabel = (sapRows[0] && sapRows[0].mat && normMat(sapRows[0].mat) !== normMat(plan.mat))
        ? (plan.mat + ' -> ' + sapRows[0].mat)
        : plan.mat;
      const eff = computeSapEffectiveQty(sapRows, delivColVisible);
      const totalSapAvail = eff.qty;

      if (!eff.hasNumeric) {
        // Never treat an unreadable qty cell as 0 or trigger false deletion/split!
        blockingErrors.push('QTY UNREADABLE: ' + matchedMatLabel + ' (Deliv. Qty column scroll check karein)');
        report.push({ mat: matchedMatLabel, qty: wantQty, state: 'QTY UNREADABLE!' });
        continue;
      }

      if (totalSapAvail <= 0.001) {
        if (policy === 'strict' || isMultiObdSplit) {
          blockingErrors.push((isMultiObdSplit ? 'MULTI-OBD ZERO STOCK: ' : 'ZERO STOCK: ') + matchedMatLabel + ' (SAP 0 < Demand ' + wantQty + ')');
          report.push({ mat: matchedMatLabel, qty: 0, state: 'ZERO STOCK!' });
        } else {
          workPlan[mk].checked = false;
          planAdjusted = true;
          varianceLines.push({
            mk,
            mat: matchedMatLabel,
            itm: sapRows[0].itm || plan.itm || '',
            demandQty: origDemandForVar,
            punchedQty: 0,
            shortQty: origDemandForVar,
            reason: 'SAP_ZERO_STOCK',
            note: 'SAP 0 Stock (Demand ' + origDemandForVar + ' short)',
          });
          report.push({ mat: matchedMatLabel, qty: 0, state: 'SKIPPED (0 STOCK)' });
        }
        continue;
      }

      if (totalSapAvail + 0.001 < wantQty) {
        if (policy === 'strict') {
          blockingErrors.push('SHORT QTY: ' + matchedMatLabel + ' (SAP ' + totalSapAvail + ' < Demand ' + wantQty + ')');
          report.push({ mat: matchedMatLabel, qty: wantQty, state: 'SHORT (' + totalSapAvail + ')' });
        } else if (policy === 'skip_short') {
          workPlan[mk].checked = false;
          planAdjusted = true;
          varianceLines.push({
            mk,
            mat: matchedMatLabel,
            itm: sapRows[0].itm || plan.itm || '',
            demandQty: origDemandForVar,
            punchedQty: 0,
            shortQty: origDemandForVar,
            reason: 'SKIPPED_SHORT',
            note: 'Short skipped (SAP ' + totalSapAvail + ' / Demand ' + origDemandForVar + ')',
          });
          report.push({ mat: matchedMatLabel, qty: 0, state: 'SKIPPED (SHORT ' + totalSapAvail + '/' + wantQty + ')' });
        } else {
          // 'take_atp': Use whatever SAP ATP quantity is available (e.g. Order 10 -> ATP Stock 7)
          workPlan[mk].qty = totalSapAvail;
          planAdjusted = true;
          atpAdjustedLines.push({ mk: sapRows[0].matNorm || mk, mat: matchedMatLabel, itm: sapRows[0].itm, targetQty: totalSapAvail });
          const shortDiff = Math.round((origDemandForVar - totalSapAvail) * 1000) / 1000;
          if (shortDiff > 0.001) {
            varianceLines.push({
              mk,
              mat: matchedMatLabel,
              itm: sapRows[0].itm || plan.itm || '',
              demandQty: origDemandForVar,
              punchedQty: totalSapAvail,
              shortQty: shortDiff,
              reason: 'SAP_ATP_PARTIAL',
              note: 'SAP ATP Partial: ' + totalSapAvail + ' / Demand ' + origDemandForVar + ' (-' + shortDiff + ')',
            });
          }
          report.push({ mat: matchedMatLabel, qty: totalSapAvail, state: 'ATP QTY ' + totalSapAvail + '/' + wantQty });
        }
        continue;
      }

      // STRICT SPLIT GUARD: NEVER trigger Batch Split + Picking unless Deliv. Qty column is genuinely visible,
      // reliably parsed (no NaN, no parent+subrow double-count), AND strictly greater than Demand qty!
      if (eff.isReliable && totalSapAvail > wantQty + 0.001) {
        partialToSplit.push({
          mk: eff.deduped[0].matNorm || sapRows[0].matNorm || mk,
          planMk: mk,
          mat: matchedMatLabel,
          itm: eff.deduped[0].itm || sapRows[0].itm,
          wantQty,
          sapQty: totalSapAvail,
        });
      }
    }

    if ((policy === 'strict' || isMultiObdSplit || isSharedSo) && blockingErrors.length > 0) {
      lastLineReport = report;
      return {
        ok: false,
        verified: false,
        hasStockShortage: true,
        sharedSoSafeStop: Boolean(isSharedSo),
        msg: 'STOPPED! ' + blockingErrors[0],
        blockingErrors,
        report,
      };
    }

    const activeKeys = Object.keys(workPlan).filter((k) => workPlan[k] && workPlan[k].checked && Number(workPlan[k].qty) > 0);
    if (activeKeys.length === 0) {
      lastLineReport = report;
      const allKeys = Object.keys(workPlan);
      const allDoneLocked = allKeys.length > 0 && allKeys.every((k) => workPlan[k] && workPlan[k].ledgerState === 'DONE');
      if (allDoneLocked) {
        return {
          ok: false,
          verified: false,
          alreadyDoneLocked: true,
          msg: 'STOPPED! Is SO ki sabhi lines ka OBD pehle se ban chuka hai (Done-Line Lock).',
          blockingErrors: ['All lines already have OBDs'],
          report,
        };
      }
      return {
        ok: false,
        verified: false,
        hasStockShortage: true,
        msg: 'STOPPED! Koi bhi stock-available SKU line nahi bachi.',
        blockingErrors: ['No available stock lines left'],
        report,
      };
    }

    // 2. Delete ALL extra/unmatched OR skipped-short SAP lines (expanded passes & scroll hops for 5-item/20-line multi-OBD orders!)
    const missingItmActiveKeys = activeKeys.filter((k) => normItmNum(workPlan[k].itm) === 0);
    if (isSharedSo && missingItmActiveKeys.length > 0) {
      const preExtra = tbl.rows.filter((r) => isRowExtraForActivePlan(r, tbl.rows, workPlan, activeKeys, { sharedSo: true }));
      if (preExtra.length > 0) {
        const missNames = missingItmActiveKeys.map((k) => workPlan[k].mat).join(', ');
        lastLineReport = report;
        return {
          ok: false,
          verified: false,
          sharedSoSafeStop: true,
          msg: 'Is shared SO (' + job.order.salesOrder + ') me multiple parties hain aur "' + missNames + '" ka Item No missing hai. Galat party ki line delete na ho isliye bot roka gaya — App se Open SO Sync karein.',
          blockingErrors: ['Shared SO missing Item No: ' + missNames],
          report,
        };
      }
    }
    let deletedCount = 0;
    const hasOver8Lines = activeKeys.length > 7 || (Array.isArray(scannedRows) && scannedRows.length > 8);
    const maxDelPasses = (vScroller || isMultiObdSplit || hasOver8Lines || (tbl && tbl.rows && tbl.rows.length >= 7)) ? 20 : 4;
    const sharedRowOpts = isSharedSo ? { sharedSo: true, allScannedRows: scannedRows } : { sharedSo: false };
    for (let pass = 0; pass < maxDelPasses; pass++) {
      let curTbl = detectItemTable() || tbl;
      let extraRows = curTbl.rows.filter((r) => isRowExtraForActivePlan(r, curTbl.rows, workPlan, activeKeys, sharedRowOpts));
      if (extraRows.length === 0 && vScroller) {
        const curScroll = findVerticalItemScroller(curTbl);
        if (curScroll) {
          if (curScroll.scrollTop > 0) {
            curScroll.scrollTop = 0;
            try { curScroll.dispatchEvent(new Event('scroll', { bubbles: true })); } catch (e) {}
            await delay(200);
            const tTop = detectItemTable();
            if (tTop && tTop.rows.some((r) => isRowExtraForActivePlan(r, tTop.rows, workPlan, activeKeys, sharedRowOpts))) {
              curTbl = tTop;
              extraRows = tTop.rows.filter((r) => isRowExtraForActivePlan(r, tTop.rows, workPlan, activeKeys, sharedRowOpts));
            }
          }
          const maxTop = Math.max(0, curScroll.scrollHeight - curScroll.clientHeight);
          const stepPx = Math.max(80, Math.floor(curScroll.clientHeight * 0.72));
          for (let h = 0; extraRows.length === 0 && h < 20 && curScroll.scrollTop < maxTop - 4; h++) {
            curScroll.scrollTop = Math.min(maxTop, curScroll.scrollTop + stepPx);
            try { curScroll.dispatchEvent(new Event('scroll', { bubbles: true })); } catch (e) {}
            await delay(220);
            const t2 = detectItemTable();
            if (t2 && t2.rows.some((r) => isRowExtraForActivePlan(r, t2.rows, workPlan, activeKeys, sharedRowOpts))) {
              curTbl = t2;
              extraRows = t2.rows.filter((r) => isRowExtraForActivePlan(r, t2.rows, workPlan, activeKeys, sharedRowOpts));
              break;
            }
          }
        }
      }
      if (extraRows.length === 0 && (isMultiObdSplit || hasOver8Lines || curTbl.rows.length >= 7 || (Array.isArray(scannedRows) && scannedRows.some((r) => isRowExtraForActivePlan(r, scannedRows, workPlan, activeKeys, sharedRowOpts))))) {
        // Virtual 8-row SAP Overview fallback: check ALL pages bidirectionally (down + up) so rows 9+ AND shifted rows 1-8 are deleted cleanly!
        let foundExtraOnPg = false;
        const pgDel = await scanItemRowsViaPageDown(
          curTbl,
          curTbl.rows,
          (_acc, pgT) => {
            if (pgT && pgT.rows && pgT.rows.some((r) => isRowExtraForActivePlan(r, pgT.rows, workPlan, activeKeys, sharedRowOpts))) {
              foundExtraOnPg = true;
              return true;
            }
            return false;
          },
          { returnToTop: false, maxHops: 15 }
        );
        if (foundExtraOnPg && pgDel && pgDel.tbl) {
          curTbl = pgDel.tbl;
          extraRows = curTbl.rows.filter((r) => isRowExtraForActivePlan(r, curTbl.rows, workPlan, activeKeys, sharedRowOpts));
        } else if (pgDel && pgDel.tbl && pgDel.tbl.rows && pgDel.tbl.rows.length > 0) {
          curTbl = pgDel.tbl;
        }
      }
      if (extraRows.length === 0) { tbl = curTbl; break; }
      // Safety Guard: NEVER delete a SAP row that matches a Demand SKU previously auto-dropped as missing/scrolled!
      if (autoDroppedMissingKeys.length > 0) {
        const hitHiddenDemand = extraRows.find((r) => autoDroppedMissingKeys.some((dk) => isMatMatch(dk, r.matNorm)));
        if (hitHiddenDemand) {
          lastLineReport = report;
          return {
            ok: false,
            verified: false,
            sharedSoSafeStop: Boolean(isSharedSo),
            hiddenDemandSafeStop: true,
            msg: '⛔ SAFETY STOP: Demand SKU ' + hitHiddenDemand.mat + ' scroll/view ke baad SAP par mila — galat line delete se bachne ke liye ruka gaya! Dubara "2. Match & Prep" dabayein.',
            blockingErrors: ['Refused deleting hidden demand SKU: ' + hitHiddenDemand.mat],
            report,
          };
        }
      }
      if (isSharedSo && extraRows.length >= curTbl.rows.length) {
        const hasActiveInFullScan = Array.isArray(scannedRows) && scannedRows.some((r) => !isRowExtraForActivePlan(r, scannedRows, workPlan, activeKeys, sharedRowOpts));
        if (!hasActiveInFullScan) {
          lastLineReport = report;
          return {
            ok: false,
            verified: false,
            sharedSoSafeStop: true,
            msg: 'Shared SO (' + job.order.salesOrder + ') par sabhi visible lines delete hone wali thi — safety ke liye bot roka gaya. Item No aur party verify karein.',
            blockingErrors: ['Refused deleting all rows on shared SO'],
            report,
          };
        }
      }

      setStatus('[Auto] Deleting ' + extraRows.length + ' extra/short SKU line(s)...');
      await clearStaleBlankRowSelections(curTbl);
      let checkedAny = false;
      for (let i = 0; i < curTbl.rows.length; i++) {
        const rr = curTbl.rows[i];
        if (!rr.chkEl) continue;
        const shouldDel = isRowExtraForActivePlan(rr, curTbl.rows, workPlan, activeKeys, sharedRowOpts);
        const okChk = await setRowChecked(rr, shouldDel);
        if (shouldDel && okChk) checkedAny = true;
      }

      if (!checkedAny) break;
      await delay(140);
      const beforeCount = curTbl.rows.length;
      const beforeSigDel = curTbl.rows.map((r) => (r.itm || '') + ':' + (r.matNorm || '')).join('|');
      const deletedKeysDel = extraRows
        .map((r) => String(normItmNum(r.itm) || '') + '::' + normMat(r.matNorm || r.mat || ''))
        .filter((k) => !k.endsWith('::'));
      const delWaitOpts = { beforeSig: beforeSigDel, deletedKeys: deletedKeysDel };
      const delBtn = findDeleteItemButton(curTbl.headerRow);
      if (pass === 0 && delBtn) {
        flashEl(delBtn, '#dc2626');
        sapClick(delBtn);
      } else if (delBtn && pass >= 1) {
        flashEl(delBtn, '#dc2626');
        sapClick(delBtn);
      } else {
        await triggerDeleteViaMenuOrKey(extraRows[0].chkEl || extraRows[0].matCell || curTbl.headerRow);
      }

      let waitRes = await waitForDeleteConfirmAndShrink(beforeCount, false, delWaitOpts);
      if (!waitRes.shrunk && !waitRes.clickedYes) {
        // Fallback: try Shift+F2 / Edit -> Delete menu!
        await triggerDeleteViaMenuOrKey(extraRows[0].chkEl || extraRows[0].matCell || curTbl.headerRow);
        waitRes = await waitForDeleteConfirmAndShrink(beforeCount, false, delWaitOpts);
      }

      if (waitRes.shrunk && waitRes.tbl) {
        const visRemoved = Math.max(0, beforeCount - waitRes.tbl.rows.length);
        const removed = Math.max(visRemoved, Number(waitRes.removedCount || 0));
        if (visRemoved > extraRows.length) {
          lastLineReport = report;
          return {
            ok: false,
            verified: false,
            sharedSoSafeStop: Boolean(isSharedSo),
            msg: '⛔ SAFETY STOP: Bot ne ' + extraRows.length + ' extra line delete ki thi, lekin SAP ne ' + visRemoved + ' line delete kar di — galat OBD block kiya!',
            blockingErrors: ['Over-deleted rows: expected ' + extraRows.length + ', removed ' + visRemoved],
            report,
          };
        }
        deletedCount += removed;
        extraRows.forEach((r) => {
          const stillThere = waitRes.tbl.rows.some((x) => isMatMatch(r.matNorm, x.matNorm) && (!r.itm || !x.itm || normItmNum(x.itm) === normItmNum(r.itm)));
          if (!stillThere) {
            report.push({ mat: (r.itm ? 'Itm ' + r.itm + ' ' : '') + r.mat, qty: 0, state: 'DELETED' });
          }
        });
        tbl = waitRes.tbl;
        await waitForSapReady(2500, 100);
        if (!detectItemTable()) {
          const tBack = document.activeElement || document.body;
          try {
            const puOpts = { key: 'PageUp', code: 'PageUp', keyCode: 33, which: 33, bubbles: true, cancelable: true };
            tBack.dispatchEvent(new KeyboardEvent('keydown', puOpts));
            tBack.dispatchEvent(new KeyboardEvent('keyup', puOpts));
          } catch (e) {}
          await delay(220);
          await waitForSapReady(2500, 100);
        }
      } else {
        await delay(300);
      }
    }

    const latestTblAfterDel = detectItemTable() || tbl;
    const stillExtra = latestTblAfterDel.rows.filter((r) => isRowExtraForActivePlan(r, latestTblAfterDel.rows, workPlan, activeKeys, { sharedSo: isSharedSo }));
    if (stillExtra.length > 0) {
      const names = stillExtra.map((r) => r.mat).join(', ');
      blockingErrors.push('EXTRA LINE NOT DELETED: ' + names);
      stillExtra.forEach((r) => report.push({ mat: (r.itm ? 'Itm ' + r.itm + ' ' : '') + r.mat, qty: 0, state: 'DELETE FAILED!' }));
      lastLineReport = report;
      return {
        ok: false,
        verified: false,
        sharedSoSafeStop: Boolean(isSharedSo),
        msg: 'STOPPED! Unmatched SKU delete failed (' + names + '). Click "Pick Del" once & select the minus (-) icon.',
        blockingErrors,
        report,
      };
    }

    // 3. Partial Lines: Re-verify live single-line qty FIRST so full lines NEVER get arbitrarily split!
    for (let i = 0; i < partialToSplit.length; i++) {
      const p = partialToSplit[i];
      await waitForSapReady(8000, 120, 'Confirming qty before Batch Split...');
      const liveCheckTbl = detectItemTable();
      if (liveCheckTbl && liveCheckTbl.rows && liveCheckTbl.rows.length > 0 && liveCheckTbl.source !== 'row-first') {
        const liveMatches = matchSapRowsForPlan(liveCheckTbl.rows, p.mk, p.itm);
        if (liveMatches.length > 0) {
          const liveEff = computeSapEffectiveQty(liveMatches, liveCheckTbl.rows.some((r) => !Number.isNaN(r.delivQty)));
          if (liveEff.isReliable && liveEff.qty <= p.wantQty + 0.001) {
            report.push({ mat: p.mat, qty: p.wantQty, state: 'FULL OK (NO SPLIT)' });
            continue;
          }
        }
      }
      emitStep2Beat('Batch Split + Picking (' + (i + 1) + '/' + partialToSplit.length + '): ' + p.mat, true);
      setStatus('[Partial] Batch Split + Picking: ' + p.mat + ' -> ' + p.wantQty + '...');
      let bsRes = await modifyPartialViaBatchSplitAndPicking(p.mk, p.itm, p.wantQty);
      if (!bsRes.ok) {
        emitStep2Beat('SAP slow — retrying ' + p.mat + '...', true);
        setStatus('[Slow-SAP Retry] Retrying Batch Split + Picking: ' + p.mat + '...');
        await waitForSapReady(12000, 220, 'Settling SAP before retry...');
        if (isOnItemDetailsScreen()) {
          await navigateBackFromItemDetails();
          await waitForSapReady(12000, 180, 'Returning to Overview...');
        }
        const retryOvw = findTabByPattern(/^item\\s*overview$/i);
        if (retryOvw && !detectItemTable()) {
          sapClick(retryOvw);
          await waitForSapReady(12000, 180, 'Loading Item Overview...');
        }
        const failedInPickingOrBack = /picking|picked\\s*qty|parent|overview|return|back/i.test(String(bsRes.err || ''));
        const retryTbl = !failedInPickingOrBack ? detectItemTable() : null;
        let alreadyDoneOnRetry = false;
        if (retryTbl && retryTbl.rows && retryTbl.rows.length > 0 && retryTbl.source !== 'row-first') {
          const rMatches = matchSapRowsForPlan(retryTbl.rows, p.mk, p.itm);
          const rEff = rMatches.length > 0 ? computeSapEffectiveQty(rMatches, retryTbl.rows.some((r) => !Number.isNaN(r.delivQty))) : null;
          if (rEff && rEff.isReliable && Math.abs(rEff.qty - p.wantQty) <= 0.001) {
            alreadyDoneOnRetry = true;
            bsRes = { ok: true, allocations: [{ itm: p.itm, qty: p.wantQty }] };
          }
        }
        if (!alreadyDoneOnRetry) {
          bsRes = await modifyPartialViaBatchSplitAndPicking(p.mk, p.itm, p.wantQty);
        }
      }
      if (!bsRes.ok) {
        blockingErrors.push(bsRes.err);
        report.push({ mat: p.mat, qty: p.wantQty, state: 'BATCH/PICK ERR' });
        lastLineReport = report;
        return {
          ok: false,
          verified: false,
          msg: 'STOPPED! ' + bsRes.err,
          blockingErrors,
          report,
        };
      }
      const bCnt = Array.isArray(bsRes.allocations) ? bsRes.allocations.length : 1;
      report.push({ mat: p.mat, qty: p.wantQty, state: bCnt > 1 ? ('BATCH+PICK (' + bCnt + ' batches)') : 'BATCH+PICK OK' });
    }

    // 3B. ATP Short Lines (e.g. Order 10 -> ATP 7): Check & sync Picked Qty with readback verification!
    if (atpAdjustedLines.length > 0) {
      const atpPickRes = await verifyAndSyncPickingForAtpLines(atpAdjustedLines);
      if (atpPickRes && !atpPickRes.ok) {
        const errs = Array.isArray(atpPickRes.errors) && atpPickRes.errors.length > 0 ? atpPickRes.errors : [atpPickRes.err || 'ATP Picked Qty mismatch'];
        errs.forEach((em) => blockingErrors.push(em));
      }
    }

    // 4. Final STRICT Verification Gate: Re-read Item Overview (across scroll if 20+ lines) & confirm 100% match!
    const finalTblRaw = detectItemTable();
    if (!finalTblRaw) {
      blockingErrors.push('Could not re-verify Item Overview after edits');
      lastLineReport = report;
      return { ok: false, verified: false, msg: 'STOPPED! Open Item Overview to verify.', blockingErrors, report };
    }
    let finalRows = finalTblRaw.rows;
    const finalScroller = findVerticalItemScroller(finalTblRaw);
    if (finalScroller) {
      // On multi-OBD splits or 8+ line orders, scan ALL rows (do not stop early) so leftovers past row 8 are caught too!
      const scFinal = await scanAllItemRowsAcrossScroll(
        finalScroller,
        (isMultiObdSplit || activeKeys.length > 7)
          ? null
          : (rowsSoFar) => activeKeys.every((mk) => matchSapRowsForPlan(rowsSoFar, mk, workPlan[mk].itm).length > 0)
      );
      if (scFinal) finalRows = scFinal.rows;
    }
    if (
      activeKeys.some((mk) => matchSapRowsForPlan(finalRows, mk, workPlan[mk].itm).length === 0) ||
      isMultiObdSplit || activeKeys.length > 7 || hasOver8Lines ||
      (!finalScroller && finalRows.length >= 7)
    ) {
      // Virtual 8-row SAP Overview fallback: verify ALL 9+ lines (even if last page shows <7 rows!) across full bidirectional scan!
      const pgFinal = await scanItemRowsViaPageDown(
        finalTblRaw,
        finalRows,
        (isMultiObdSplit || activeKeys.length > 7 || hasOver8Lines)
          ? null
          : (rowsSoFar) => activeKeys.every((mk) => matchSapRowsForPlan(rowsSoFar, mk, workPlan[mk].itm).length > 0),
        { returnToTop: true, maxHops: 15 }
      );
      if (pgFinal && pgFinal.rows) finalRows = pgFinal.rows;
    }

    const leftovers = finalRows.filter((r) => isRowExtraForActivePlan(r, finalRows, workPlan, activeKeys));
    if (leftovers.length > 0) {
      blockingErrors.push('Extra SKU still present: ' + leftovers.map((r) => r.mat).join(', '));
    }
    // STRICT Multi-OBD Safety Guard: ensure exact line count matches & NO SKU was skipped or left behind!
    const finalMainRows = finalRows.filter((r) => !/^9\\d{3,}/.test(String(r.itm || '')));
    if (isMultiObdSplit && (finalMainRows.length !== activeKeys.length || skippedMissingCount > 0)) {
      blockingErrors.push('MULTI-OBD GUARD: SAP has ' + finalMainRows.length + ' line(s), expected EXACT ' + activeKeys.length + ' line(s) for OBD ' + (job.order.splitIndex || 1) + '/' + job.order.splitTotal + (skippedMissingCount > 0 ? ' (' + skippedMissingCount + ' SKU missing!)' : '') + '!');
    }

    let okLines = 0;
    for (let i = 0; i < activeKeys.length; i++) {
      const mk = activeKeys[i];
      const plan = workPlan[mk];
      const wantQty = Number(plan.qty);
      const matches = matchSapRowsForPlan(finalRows, mk, plan.itm);
      const dispMat = (matches[0] && matches[0].mat && normMat(matches[0].mat) !== normMat(plan.mat))
        ? (plan.mat + ' -> ' + matches[0].mat)
        : plan.mat;
      const sumQty = computeSapEffectiveQty(matches, true).qty;
      if (matches.length === 0) {
        blockingErrors.push('Missing after edit: ' + plan.mat);
      } else if (Math.abs(sumQty - wantQty) > 0.001) {
        blockingErrors.push('Qty mismatch ' + dispMat + ': SAP ' + sumQty + ' != Want ' + wantQty);
        report.push({ mat: dispMat, qty: sumQty, state: 'MISMATCH (want ' + wantQty + ')' });
      } else {
        okLines += 1;
        if (!report.some((x) => (x.mat === plan.mat || x.mat === dispMat) && (/^BATCH\\+PICK/.test(x.state) || /^ATP QTY/.test(x.state) || /^FULL OK/.test(x.state)))) {
          report.push({ mat: dispMat, qty: wantQty, state: 'VERIFIED OK' });
        }
      }
    }

    lastLineReport = report;
    const verified = blockingErrors.length === 0 && okLines === activeKeys.length && activeKeys.length > 0;
    if (!verified) {
      return {
        ok: false,
        verified: false,
        msg: 'STOPPED! ' + (blockingErrors[0] || 'Demand mismatch'),
        blockingErrors,
        report,
      };
    }
    await waitForSapReady(10000, 90, 'Settling SAP Overview before Header...');
    return {
      ok: true,
      verified: true,
      msg: (skippedMissingCount > 0 || varianceLines.length > 0 ? 'FORCE/ATP OBD ' : 'VERIFIED ') +
           okLines + '/' + activeKeys.length + ' SKU' +
           (varianceLines.length > 0 ? ' · ⚠ ' + varianceLines.length + ' short/ATP' : '') +
           (skippedMissingCount > 0 ? ' · ' + skippedMissingCount + ' dropped' : '') +
           (deletedCount > 0 ? ' · ' + deletedCount + ' deleted' : '') +
           ' — Proceeding!',
      blockingErrors: [],
      report,
      varianceLines,
      updatedPlan: planAdjusted ? workPlan : null,
      soKey: getJobKey(job),
    };
  }

  function dispatchTabCommit(el) {
    if (!el) return;
    try {
      const opts = { key: 'Tab', code: 'Tab', keyCode: 9, which: 9, bubbles: true, cancelable: true };
      el.dispatchEvent(new KeyboardEvent('keydown', opts));
      el.dispatchEvent(new KeyboardEvent('keyup', opts));
      el.dispatchEvent(new Event('change', { bubbles: true }));
      el.dispatchEvent(new Event('blur', { bubbles: true }));
    } catch (e) {}
  }

  function fillVehicleOutNow(forceEnter) {
    const job = getActiveJob();
    const wantVeh = (job && job.truck) ? normalizeValidVehicleNo(job.truck.vehicleNo) : '';
    if (!job || !wantVeh) {
      lastVerifiedVehJobKey = '';
      return { ok: false, msg: '⛔ Vehicle No missing! Bina Vehicle No ke OBD Save/PGI block kiya.' };
    }
    const vehField = findVehicleOutField();
    if (!vehField) return { ok: false, msg: 'Vehicle No Out not visible yet.' };
    flashEl(vehField, '#1d4ed8');
    setSapInputValue(vehField, wantVeh, Boolean(forceEnter));
    if (!forceEnter) dispatchTabCommit(vehField);
    if (String(vehField.value || '').replace(/\\s+/g, '').trim().toUpperCase() !== wantVeh) {
      setSapInputValue(vehField, wantVeh, true);
    }
    const readBack = String(vehField.value || '').replace(/\\s+/g, '').trim().toUpperCase();
    if (readBack !== wantVeh) {
      lastVerifiedVehJobKey = '';
      return { ok: false, msg: '⛔ Vehicle Out mismatch: SAP has "' + readBack + '", expected "' + wantVeh + '".' };
    }
    lastVerifiedVehJobKey = getJobKey(job);
    return { ok: true, msg: 'Vehicle Out verified: ' + wantVeh, vehicleNo: wantVeh };
  }

  function fillDriverContactOutOptional() {
    try {
      const job = getActiveJob();
      const rawMob = (job && job.truck && job.truck.driverMobile) ? String(job.truck.driverMobile) : '';
      const cleanMob = rawMob.replace(/[^\\d+]/g, '').trim();
      if (!cleanMob || cleanMob.replace(/\\D/g, '').length < 6) {
        return { ok: true, skipped: true };
      }
      const mobEl = findDriverContactOutField();
      if (!mobEl || isDriverContactCandidateInvalid(mobEl)) {
        return { ok: true, skipped: true };
      }
      const curVal = String(mobEl.value || '').replace(/[^\\d+]/g, '').trim();
      if (curVal === cleanMob) {
        return { ok: true, alreadySet: true, driverMobile: cleanMob };
      }
      flashEl(mobEl, '#0284c7');
      setSapInputValue(mobEl, cleanMob, false);
      return { ok: true, filled: true, driverMobile: cleanMob };
    } catch (e) {
      return { ok: true, skipped: true };
    }
  }

  function runStep3HeaderVehicleOnly() {
    const direct = fillVehicleOutNow();
    if (direct.ok) {
      fillDriverContactOutOptional();
      return direct;
    }
    const ct = findCustomTab();
    if (ct) {
      sapClick(ct);
      return { ok: false, pending: true, msg: 'Custom tab clicked...' };
    }
    const hdr = findHeaderButton();
    if (hdr) {
      flashEl(hdr, '#4338ca');
      sapClick(hdr);
      return { ok: false, pending: true, msg: 'Header opened — waiting for Vehicle No Out...' };
    }
    return { ok: false, msg: 'Header / Vehicle No Out not found.' };
  }

  function runClickPgi(saveOnlyMode) {
    if (saveOnlyMode) {
      const saveBtn = findSaveObdButton();
      if (!saveBtn) return { ok: false, msg: 'Save OBD button not found. Use "Pick Save" once.' };
      flashEl(saveBtn, '#059669');
      sapClick(saveBtn);
      return { ok: true, msg: 'Save OBD clicked! Waiting for next Order:* screen...' };
    }
    const pgiBtn = findPgiButton();
    if (!pgiBtn) return { ok: false, msg: 'Post Goods Issue not found. Use "Pick PGI" once.' };
    flashEl(pgiBtn, '#b45309');
    sapClick(pgiBtn);
    return { ok: true, msg: 'PGI clicked! Waiting for next Order:* screen...' };
  }

  /* ---- THROTTLED STATUS-BAR OBD SCANNER (NEVER CAPTURES SALES ORDER NUMBER!) ---- */
  function scanStatusForObd() {
    const job = getActiveJob();
    if (!job) return '';
    const arNow = currentState.autoRun || {};
    const saveClickFresh = localSaveClickedAt > 0 && (Date.now() - localSaveClickedAt) < 90000;
    if (!saveClickFresh && Date.now() < manualStopGuardUntil) {
      return '';
    }
    if (!arNow.running && !saveClickFresh && !readyForNewObdCapture) {
      return '';
    }
    const phaseAllowsObdCapture = !arNow.running || arNow.phase === 'WAIT_BACK' || arNow.phase === 'WAIT_PGI_ACK' || arNow.phase === 'WAIT_PAUSE_PGI' || saveClickFresh;
    // STRICT SYNC LOCK: NEVER capture/mark an OBD while Auto-Run is still on INIT, WAIT_OVW, AT_OVW, WAIT_VERIFY, WAIT_HDR, or AT_HDR!
    if (!phaseAllowsObdCapture) {
      return '';
    }
    if (arNow.running && (arNow.phase === 'INIT' || arNow.phase === 'WAIT_OVW') && !readyForNewObdCapture && !saveClickFresh) {
      return '';
    }
    const curJobKey = getJobKey(job);
    const activeSoUpper = String(job.order.salesOrder || '').trim().toUpperCase();
    const splitTag = getSplitObdTagClient(job.order);
    const els = document.querySelectorAll('#msgarea, .lsMessageBar, [role="status"], [id*="msg"], [id*="STATUS"], .sapMMessageStrip, .sapMToast');
    for (let i = 0; i < els.length; i++) {
      const el = els[i];
      if (hudEl && hudEl.contains(el)) continue;
      const txt = (el.textContent || '').trim();
      if (!txt || txt.length > 260) continue;
      // Reject SAP error/lock/not-saved status messages so they NEVER falsely capture an OBD number!
      if (/\\b(?:cannot|unable|failed|error|not\\s+(?:been\\s+)?(?:saved|created|posted)|no\\s+delivery|locked|blocked|already\\s+being\\s+processed|with\\s+errors?|does\\s+not\\s+exist)\\b/i.test(txt)) continue;
      if (!/\\b(?:saved|created|posted)\\b/i.test(txt)) continue;
      if (!/outbound|delivery|goods\\s*issue/i.test(txt)) continue;

      const cands = [];
      const dm = txt.match(/delivery\\s+([A-Z0-9]{6,12})\\s+(?:has\\s+been\\s+)?(?:saved|created|posted)/i);
      if (dm && dm[1]) cands.push(dm[1].toUpperCase());
      const pnls = txt.match(/\\b(PNL\\d{6,10})\\b/ig) || [];
      for (let j = 0; j < pnls.length; j++) cands.push(pnls[j].toUpperCase());
      const eights = txt.match(/\\b(8\\d{7,9})\\b/g) || [];
      for (let j = 0; j < eights.length; j++) cands.push(eights[j].toUpperCase());

      const obd = cands.find((c) => c && c !== activeSoUpper) || '';
      if (obd && obd !== lastCapturedObd) {
        const seenPrev = capturedObdsSeen[obd];
        if (seenPrev && seenPrev.jobKey && seenPrev.jobKey !== curJobKey) {
          continue;
        }
        const prevLogs = Array.isArray(currentState.log) ? currentState.log : [];
        const dupLogOther = prevLogs.some((l) => l && String(l.obdNo || '').toUpperCase() === obd && (
          normSoKeyClient(l.salesOrder) !== normSoKeyClient(activeSoUpper) ||
          (splitTag && String(l.splitTag || '') !== splitTag) ||
          (job.order.drCode && l.drCode && normPartyCode(l.drCode) !== normPartyCode(job.order.drCode))
        ));
        if (dupLogOther) continue;

        capturedObdsSeen[obd] = { jobKey: curJobKey, ts: Date.now() };
        lastCapturedObd = obd;
        commitVerifiedPlanToLedger(obd);
        try {
          postToTop('OBD_SAVED_CONFIRMED', {
            obd,
            salesOrder: activeSoUpper,
            jobKey: curJobKey,
            splitTag,
            fromSaveClick: Boolean(saveClickFresh),
          });
        } catch (e) {}
        const obdMats = Array.isArray(job.order.lines)
          ? job.order.lines
              .map((ln) => String((ln && (ln.materialNorm || ln.materialCode)) || '').trim().toUpperCase())
              .filter(Boolean)
          : [];
        send({
          type: 'ADD_OBD_LOG',
          entry: {
            demandId: job.truck.demandId,
            vehicleNo: job.truck.vehicleNo,
            salesOrder: job.order.salesOrder,
            drCode: String(job.order.drCode || ''),
            splitTag,
            materials: Array.from(new Set(obdMats)),
            obdNo: obd,
            at: new Date().toISOString(),
          },
        });
        setStatus('CAPTURED OBD: ' + obd + ' (' + job.order.salesOrder + (splitTag ? ' · ' + splitTag : '') + ')');
        return obd;
      }
    }
    return '';
  }

  /* ---- PERSISTENT ZERO-BLINK AUTO-RUN STATE MACHINE (1-CLICK TRUCK LOOP) ---- */
  let lastCursorLocalTs = 0;
  function saveAutoRun(running, phase, extraFields) {
    // Hard guard: never let an in-flight async tick resurrect Auto-Run during an active Stop/Done guard!
    if (running && Date.now() < manualStopGuardUntil) {
      return;
    }
    const prevAr = currentState.autoRun || {};
    const prevTs = Number(prevAr.ts || 0);
    const nextTs = Math.max(Date.now(), prevTs + (running ? 1 : 10));
    const samePhase = running && prevAr.running && prevAr.phase === (phase || 'IDLE');
    const enteredAt = running
      ? (samePhase && prevAr.enteredAt ? Number(prevAr.enteredAt) : nextTs)
      : nextTs;
    const carryScope = running
      ? {
        balanceSweepMode: Boolean(prevAr.balanceSweepMode),
        balanceSweepDemandId: String(prevAr.balanceSweepDemandId || ''),
        onlyDemandIds: Array.isArray(prevAr.onlyDemandIds) ? prevAr.onlyDemandIds.slice() : [],
        onlyOrderKeys: Array.isArray(prevAr.onlyOrderKeys) ? prevAr.onlyOrderKeys.slice() : [],
      }
      : { balanceSweepMode: false, balanceSweepDemandId: '', onlyDemandIds: [], onlyOrderKeys: [] };
    currentState.autoRun = Object.assign(
      { running: Boolean(running), phase: phase || 'IDLE', ts: nextTs, enteredAt },
      carryScope,
      extraFields || {}
    );
    send({ type: 'SET_AUTORUN', autoRun: currentState.autoRun });
    syncHud();
  }

  function hasSavedDeliveryBannerOnPage() {
    try {
      const els = document.querySelectorAll('#msgarea, .lsMessageBar, [role="status"], [id*="msg"], [id*="STATUS"], .sapMMessageStrip, .sapMToast');
      for (let i = 0; i < els.length; i++) {
        const el = els[i];
        if (!el || (hudEl && hudEl.contains(el))) continue;
        const txt = String(el.textContent || '').trim();
        if (!txt || txt.length > 260) continue;
        if (/(?:outbound\\s*)?delivery\\s+[A-Z0-9]{6,12}\\s+(?:has\\s+been\\s+)?saved|material\\s*document\\s+\\d+\\s+created/i.test(txt)) {
          return true;
        }
      }
    } catch (e) {}
    return false;
  }

  function detectSapHeaderErrorBanner() {
    try {
      if (hasSavedDeliveryBannerOnPage()) return '';
      const els = document.querySelectorAll('#msgarea, .lsMessageBar, .sapMMessageStrip, [role="alert"], [id*="msgarea"], [id*="msg"]');
      for (let i = 0; i < els.length; i++) {
        const el = els[i];
        if (!el || (hudEl && hudEl.contains(el)) || !isVisible(el)) continue;
        const txt = String(el.textContent || '').replace(/\\s+/g, ' ').trim();
        if (!txt || txt.length < 8 || txt.length > 240) continue;
        if (/saved|created|posted\\s+successfully/i.test(txt)) continue;
        const hasErrHint = Boolean(el.querySelector && el.querySelector('[class*="Error" i], img[alt*="Error" i], img[title*="Error" i], .sapUiIcon[aria-label*="Error" i]'));
        const isSapErrTxt = /(?:document\\s+is\\s+incomplete|cannot\\s+post\\s+goods\\s*movement|fill\\s+in\\s+all\\s+required|posting\\s*(?:only\\s*)?possible\\s+in\\s+period|deficit\\s+of|enter\\s+vehicle|picked\\s+quantity.*larger|negative\\s+stock|incomplete\\s+data|missing\\s+mandatory)/i.test(txt);
        if (isSapErrTxt || (hasErrHint && /error|incomplete|cannot|invalid|required|deficit|enter\\s+/i.test(txt))) {
          return txt.slice(0, 140);
        }
      }
    } catch (e) {}
    return '';
  }

  function getJobExistingObd(job) {
    if (!job || !job.order) return '';
    const wantSo = normSoKeyClient(job.order.salesOrder);
    const wantDid = String(job.truck && job.truck.demandId || '').trim().toUpperCase();
    const wantDr = String(job.order.drCode || '').trim().toUpperCase();
    const sharedSo = isSharedSoInQueue(job);
    const logs = Array.isArray(currentState.log) ? currentState.log : [];
    for (let i = logs.length - 1; i >= 0; i--) {
      const l = logs[i];
      if (!l || !l.obdNo) continue;
      if (wantSo && normSoKeyClient(l.salesOrder) === wantSo && (!wantDid || !l.demandId || String(l.demandId).trim().toUpperCase() === wantDid)) {
        const logDr = String(l.drCode || '').trim().toUpperCase();
        if (sharedSo || (wantDr && logDr)) {
          if (wantDr !== logDr) continue;
        }
        return String(l.obdNo);
      }
    }
    const lines = Array.isArray(job.order.lines) ? job.order.lines : [];
    for (let i = 0; i < lines.length; i++) {
      const e = findLedgerEntryForLine(job, lines[i]);
      if (e && e.lastStatus === 'DONE' && Array.isArray(e.obds) && e.obds.length > 0) {
        return String(e.obds[e.obds.length - 1] || '');
      }
    }
    return '';
  }

  function formatEtaClock(ms) {
    const sec = Math.max(1, Math.round((Number(ms) || 0) / 1000));
    if (sec < 60) return '~' + sec + 's';
    const m = Math.floor(sec / 60);
    const s = sec % 60;
    return '~' + m + 'm ' + (s < 10 ? '0' : '') + s + 's';
  }

  function stopAutoRun(reason) {
    autoRunSessionSeq += 1;
    manualStopGuardUntil = Date.now() + 8000;
    awaitingCleanInitScreen = false;
    lastVerifiedVehJobKey = '';
    readyForNewObdCapture = false;
    localSaveClickedAt = 0;
    step2AutoRetryMap = {};
    latestScreen.savedObd = '';
    latestScreen.savedJobKey = '';
    latestScreen.savedBannerTs = 0;
    try { send({ type: 'RELAY_TO_FRAMES', payload: { action: 'RESET_OBD_CAPTURE_LOCK' } }); } catch (e) {}
    if (autoNudgeTimer) { clearTimeout(autoNudgeTimer); autoNudgeTimer = null; }
    if (autoLoopTimer) { clearInterval(autoLoopTimer); autoLoopTimer = null; }
    autoBusy = false;
    stopAfterCurrentSo = false;
    enqueueCooldownUntil = 0;
    resetStepBarrier();
    saveAutoRun(false, 'IDLE', { pgiClicked: false, pgiJobKey: '', pgiClickedAt: 0, balanceSweepMode: false, balanceSweepDemandId: '', onlyDemandIds: [], onlyOrderKeys: [] });
    if (reason) {
      try { console.warn('[GD VL01N STOP]', reason); } catch (e) {}
      setStatus(reason);
      if (!/Stopped by user|Stopped by Esc|Stopped by shortcut/i.test(reason)) {
        if (/PAUSED BEFORE PGI|PAUSED BEFORE SAVE|SHORT\\/ATP PAUSE|Confirm Multi-OBD|DC 10 SO|Stopped cleanly after SO/i.test(reason)) {
          notifyBotEvent('pause', '⏸ VL01N Bot Paused', reason);
        } else if (/DONE!|COMPLETE!/i.test(reason)) {
          notifyBotEvent('done', '✅ VL01N Bot Complete', reason);
        } else {
          notifyBotEvent('warn', '⚠️ VL01N Bot Stopped', reason);
        }
      }
    }
  }

  function nudgeAutoTick(delayMs) {
    if (!IS_TOP || !currentState.autoRun || !currentState.autoRun.running || Date.now() < manualStopGuardUntil) return;
    if (autoNudgeTimer) return;
    autoNudgeTimer = setTimeout(async () => {
      autoNudgeTimer = null;
      if (!currentState.autoRun || !currentState.autoRun.running || autoBusy) return;
      autoBusy = true;
      try {
        await runAutoTick();
      } catch (err) {
        const emsg = String(err && err.message ? err.message : err || 'Unknown error');
        stopAutoRun('⏸ Auto-Run stopped (error): ' + emsg);
      } finally {
        autoBusy = false;
      }
    }, typeof delayMs === 'number' ? delayMs : 28);
  }

  function makeOrderScopeKey(demandId, salesOrder, jobId) {
    const base = String(demandId || '').trim().toUpperCase() + '||' + normSoKeyClient(salesOrder || '');
    return jobId ? (base + '::' + String(jobId || '').trim().toUpperCase()) : base;
  }

  function isSlotAllowedByScope(truck, order, onlyDemandIds, onlyOrderKeys) {
    if (Array.isArray(onlyOrderKeys) && onlyOrderKeys.length > 0) {
      const kBase = makeOrderScopeKey(truck && truck.demandId, order && order.salesOrder);
      const kExact = makeOrderScopeKey(truck && truck.demandId, order && order.salesOrder, order && order.jobId);
      return onlyOrderKeys.indexOf(kBase) !== -1 || onlyOrderKeys.indexOf(kExact) !== -1;
    }
    if (Array.isArray(onlyDemandIds) && onlyDemandIds.length > 0) {
      const did = String((truck && truck.demandId) || '').trim().toUpperCase();
      return Boolean(did && onlyDemandIds.indexOf(did) !== -1);
    }
    return true;
  }

  function collectPendingOrderRows(dateFilter) {
    const q = currentState.queue;
    if (!q || !Array.isArray(q.trucks)) return [];
    const skippedArr = Array.isArray(currentState.skippedLog) ? currentState.skippedLog : [];
    const df = dateFilter || 'ALL';
    const rows = [];
    for (let ti = 0; ti < q.trucks.length; ti++) {
      const tr = q.trucks[ti];
      if (!tr || !Array.isArray(tr.orders)) continue;
      if (df !== 'ALL' && String(tr.dateIso || '') !== df) continue;
      const did = String(tr.demandId || '').trim().toUpperCase();
      for (let oi = 0; oi < tr.orders.length; oi++) {
        const ord = tr.orders[oi];
        if (!ord) continue;
        const jobObj = { ti, oi, truck: tr, order: ord };
        const isDone = isJobFullyDoneInLedger(jobObj);
        const skipMatch = skippedArr.find((sk) => isSkipEntryForJob(sk, did, ord.salesOrder, ord.drCode, ord.jobId)) || null;
        let demandBags = 0;
        let remBags = 0;
        let punchedBags = 0;
        const lns = Array.isArray(ord.lines) ? ord.lines : [];
        for (let li = 0; li < lns.length; li++) {
          const ln = lns[li];
          const led = findLedgerEntryForLine(jobObj, ln);
          const dQ = getEffectiveLineDemandQtyClient(ln, led);
          const pQ = led ? Math.max(0, Number(led.punchedQty || 0)) : 0;
          const rQ = led ? Math.max(0, Number(led.remainingQty || 0)) : dQ;
          demandBags += dQ;
          punchedBags += Math.min(dQ, pQ);
          remBags += rQ;
        }
        demandBags = Math.round(demandBags * 100) / 100;
        punchedBags = Math.round(punchedBags * 100) / 100;
        remBags = Math.round(remBags * 100) / 100;
        if (isDone && !skipMatch) continue;
        const statusType = skipMatch ? 'SKIPPED' : (punchedBags > 0.001 && remBags > 0.001 ? 'BALANCE' : 'OPEN');
        const splitLbl = (ord.splitTotal && Number(ord.splitTotal) > 1) ? ('OBD ' + (ord.splitIndex || 1) + '/' + ord.splitTotal) : '';
        const statusLabel = statusType === 'SKIPPED'
          ? 'SKIPPED'
          : (statusType === 'BALANCE' ? ('BAL ' + remBags + 'b') : (splitLbl || 'PENDING'));
        rows.push({
          rowKey: makeOrderScopeKey(did, ord.salesOrder, ord.jobId || ('IDX_' + ti + '_' + oi)),
          orderScopeKey: makeOrderScopeKey(did, ord.salesOrder, ord.jobId || ''),
          ti,
          oi,
          demandId: did,
          vehicleNo: String(tr.vehicleNo || 'TRUCK'),
          colorCode: String(tr.colorCode || ''),
          dateIso: String(tr.dateIso || ''),
          salesOrder: String(ord.salesOrder || ''),
          jobId: String(ord.jobId || ''),
          partyName: String(ord.partyName || ''),
          drCode: String(ord.drCode || ''),
          lineCount: lns.length,
          demandBags,
          remBags,
          punchedBags,
          splitLbl,
          statusType,
          statusLabel,
          reason: skipMatch ? String(skipMatch.reason || 'Skipped') : (statusType === 'BALANCE' ? ('Punched ' + punchedBags + '/' + demandBags + 'b') : (ord.isPartialOrder ? 'Partial Order' : 'Full Order')),
        });
      }
    }
    return rows;
  }

  function findNextScopedSlot(afterTi, afterOi, onlyDemandIds, onlyOrderKeys, skipDone) {
    const q = currentState.queue;
    if (!q || !Array.isArray(q.trucks) || q.trucks.length === 0) return null;
    const shouldSkipDone = Boolean(skipDone);
    const respectIgnoreDone = currentState.ignoreDoneSku !== false;
    for (let ti = Math.max(0, Number(afterTi) || 0); ti < q.trucks.length; ti++) {
      const tr = q.trucks[ti];
      if (!tr || !Array.isArray(tr.orders)) continue;
      const startOi = ti === Math.max(0, Number(afterTi) || 0) ? Math.max(0, (Number(afterOi) || 0) + 1) : 0;
      for (let oi = startOi; oi < tr.orders.length; oi++) {
        const ord = tr.orders[oi];
        if (!ord) continue;
        if (!isSlotAllowedByScope(tr, ord, onlyDemandIds, onlyOrderKeys)) continue;
        if (shouldSkipDone) {
          const candJob = { ti, oi, truck: tr, order: ord };
          const cjk = getJobKey(candJob);
          if (cjk && punchedJobsThisRun[cjk]) continue;
          if (respectIgnoreDone && isJobFullyDoneInLedger(candJob)) continue;
        }
        return { ti, oi };
      }
    }
    return null;
  }

  async function startAutoRun(opts) {
    if (!IS_TOP) return;
    autoRunSessionSeq += 1;
    manualStopGuardUntil = 0;
    const sweepMode = Boolean(opts && opts.balanceSweepMode);
    const sweepDid = String((opts && opts.balanceSweepDemandId) || '').trim().toUpperCase();
    const rawOnlyOrders = (opts && Array.isArray(opts.onlyOrderKeys))
      ? opts.onlyOrderKeys.map((x) => String(x || '').trim().toUpperCase()).filter(Boolean)
      : [];
    const rawOnlyDemands = (opts && Array.isArray(opts.onlyDemandIds))
      ? opts.onlyDemandIds.map((x) => String(x || '').trim().toUpperCase()).filter(Boolean)
      : [];
    let job = getActiveJob();
    if (!job) {
      setStatus('Queue empty — auto-copying from GaadiDispatch...');
      const loaded = await tryAutoPullQueue(true);
      if (loaded) job = getActiveJob();
    }
    if (!job) { setStatus('Queue empty! Open GaadiDispatch & create Demand.'); return; }
    if (!normalizeValidVehicleNo(job.truck && job.truck.vehicleNo)) {
      stopAutoRun('⛔ Vehicle No missing (' + ((job.truck && job.truck.demandId) || 'Truck') + ') — GaadiDispatch me valid Vehicle No hone par hi OBD banega!');
      syncHud();
      return;
    }
    // Strict Demand-Scope Lock: by default NEVER jump to other/old pending demands unless Multi-Demand or Auto-Next-Truck is explicitly ON
    let lockDemandIds = rawOnlyDemands.slice();
    if (!sweepMode && rawOnlyOrders.length === 0 && lockDemandIds.length === 0 && !currentState.autoContinueTruck) {
      const curDid = String((job.truck && job.truck.demandId) || '').trim().toUpperCase();
      if (curDid) lockDemandIds = [curDid];
    }
    const autoDc10 = autoApplyNestleDc10RuleOnJob(job);
    if (autoDc10.applied) {
      job = getActiveJob() || job;
      setStatus('DC 10 Rule applied: ' + autoDc10.summary + ' (' + autoDc10.splitTotal + ' OBDs)');
      syncHud();
    }
    if (isDc10PendingConfirm(job)) {
      stopAutoRun('DC 10 SO! Upar choose karein kitne OBD aur kis line item ka banana hai, phir Confirm dabayein.');
      syncHud();
      return;
    }
    const jk = getJobKey(job);
    const dupObd = getJobExistingObd(job);
    if (currentState.ignoreDoneSku === false && dupObd && (dupConfirmKey !== jk || Date.now() - dupConfirmTs > 12000)) {
      dupConfirmKey = jk;
      dupConfirmTs = Date.now();
      playBotAlertSound('pause');
      setStatus('⚠️ Duplicate Guard: SO ' + job.order.salesOrder + ' already punched (OBD ' + dupObd + ')! Confirm ke liye RUN AUTO dubara dabayein.');
      syncHud();
      return;
    }
    dupConfirmKey = '';
    dupConfirmTs = 0;
    stopAfterCurrentSo = false;
    punchedJobsThisRun = {};
    readyForNewObdCapture = false;
    localSaveClickedAt = 0;
    step2AutoRetryMap = {};
    enqueueCooldownUntil = 0;
    latestScreen.savedBannerTs = 0;
    latestScreen.savedObd = '';
    latestScreen.savedJobKey = '';
    latestScreen.mainBusyTs = 0;
    latestScreen.busyTs = 0;

    const q = currentState.queue;
    let remainingInQueue = 0;
    if (q && Array.isArray(q.trucks)) {
      for (let ti = job.ti; ti < q.trucks.length; ti++) {
        if (sweepDid && String(q.trucks[ti].demandId || '').trim().toUpperCase() !== sweepDid) continue;
        const ords = q.trucks[ti].orders || [];
        const startOi = ti === job.ti ? job.oi : 0;
        for (let oi = startOi; oi < ords.length; oi++) {
          if (!isSlotAllowedByScope(q.trucks[ti], ords[oi], lockDemandIds, rawOnlyOrders)) continue;
          const candJob = { ti, oi, truck: q.trucks[ti], order: ords[oi] };
          if (sweepMode) {
            if (!jobHasBalanceInLedger(candJob)) continue;
          } else if (currentState.ignoreDoneSku !== false && isJobFullyDoneInLedger(candJob)) {
            continue;
          }
          remainingInQueue += 1;
        }
      }
    }
    runProgress = {
      totalToRun: Math.max(1, remainingInQueue),
      completedCount: 0,
      totalElapsedMs: runProgress.totalElapsedMs || 0,
      soStartTs: Date.now(),
    };
    pgiLock = { jobKey: jk, clicked: false, clickedAt: 0, stableInitCount: 0, obdNo: '' };
    saveAutoRun(true, 'INIT', {
      balanceSweepMode: sweepMode,
      balanceSweepDemandId: sweepDid,
      onlyDemandIds: lockDemandIds,
      onlyOrderKeys: rawOnlyOrders,
    });
    const scopeTag = rawOnlyOrders.length > 0
      ? ('[Retry ' + rawOnlyOrders.length + '] ')
      : (lockDemandIds.length > 1
        ? ('[Multi ' + lockDemandIds.length + ' Trucks] ')
        : (sweepMode ? '[Balance Sweep] ' : '[Auto] '));
    setStatus(scopeTag + 'Starting SO ' + job.order.salesOrder + '...');
    ensureAutoTimer();
  }

  async function startBalanceSweepRun(onlyDemandId) {
    if (!IS_TOP) return;
    const wantD = String(onlyDemandId || '').trim().toUpperCase();
    currentState.stockPolicy = 'take_atp';
    currentState.ignoreDoneSku = true;
    strictMatchMode = false;
    send({ type: 'SET_STOCK_POLICY', stockPolicy: 'take_atp' });
    send({ type: 'SET_IGNORE_DONE_SKU', enabled: true });

    let slot = findNextBalanceSlot(0, 0, true, wantD);
    if (!slot) {
      setStatus('Refreshing Queue from GaadiDispatch for Balance Run...');
      await tryAutoPullQueue(true);
      slot = findNextBalanceSlot(0, 0, true, wantD);
    }
    if (!slot) {
      setStatus('Active queue me pending balance order nahi mila — GaadiDispatch me "Send & Run Balance OBDs" click karein.');
      syncHud();
      return;
    }
    lastVerifiedPlan = null;
    lastLineReport = [];
    lastStopWasStock = false;
    lineSelections = {};
    activeSoLinesKey = '';
    currentState.cursor = slot;
    lastCursorLocalTs = Date.now();
    send({ type: 'SET_CURSOR', cursor: slot });
    syncHud();
    await startAutoRun({ balanceSweepMode: true, balanceSweepDemandId: wantD });
  }

  async function jumpToDemandSignalOrder(demandId, targetSo) {
    if (!IS_TOP) return false;
    const wantD = String(demandId || '').trim().toUpperCase();
    const wantSo = normSoKeyClient(targetSo || '');
    const locateSlot = () => {
      const q = currentState.queue;
      if (!q || !Array.isArray(q.trucks)) return null;
      for (let ti = 0; ti < q.trucks.length; ti++) {
        const tr = q.trucks[ti];
        if (!tr || String(tr.demandId || '').trim().toUpperCase() !== wantD) continue;
        const ords = tr.orders || [];
        if (wantSo) {
          for (let oi = 0; oi < ords.length; oi++) {
            if (normSoKeyClient(ords[oi].salesOrder) === wantSo && !isJobFullyDoneInLedger({ ti, oi, truck: tr, order: ords[oi] })) {
              return { ti, oi };
            }
          }
        }
        for (let oi = 0; oi < ords.length; oi++) {
          if (!isJobFullyDoneInLedger({ ti, oi, truck: tr, order: ords[oi] })) {
            return { ti, oi };
          }
        }
        return { ti, oi: 0 };
      }
      return null;
    };
    let slot = locateSlot();
    if (!slot) {
      await tryAutoPullQueue(true);
      slot = locateSlot();
    }
    if (!slot) {
      setStatus('Demand ' + wantD + ' queue me nahi mila — App me Sync / Send Q karein.');
      return false;
    }
    lastVerifiedPlan = null;
    lastLineReport = [];
    lineSelections = {};
    activeSoLinesKey = '';
    currentState.cursor = slot;
    lastCursorLocalTs = Date.now();
    send({ type: 'SET_CURSOR', cursor: slot });
    syncHud();
    return true;
  }

  function ensureAutoTimer() {
    if (!IS_TOP) return;
    const t = getAutoTimings();
    const curSpeed = currentState.speedProfile || 'sync';
    if (autoLoopTimer && autoLoopLastSpeed === curSpeed) return;
    if (autoLoopTimer) { clearInterval(autoLoopTimer); autoLoopTimer = null; }
    autoLoopLastSpeed = curSpeed;
    autoLoopTimer = setInterval(async () => {
      if (!currentState.autoRun || !currentState.autoRun.running) {
        clearInterval(autoLoopTimer);
        autoLoopTimer = null;
        return;
      }
      if ((currentState.speedProfile || 'sync') !== autoLoopLastSpeed) {
        ensureAutoTimer();
        return;
      }
      if (autoBusy) return;
      autoBusy = true;
      try {
        await runAutoTick();
      } catch (err) {
        const emsg = String(err && err.message ? err.message : err || 'Unknown error');
        stopAutoRun('⏸ Auto-Run stopped (error): ' + emsg);
      } finally {
        autoBusy = false;
      }
    }, t.tickMs);
  }

  function queryScreenOnce() {
    dispatchAction('QUERY_SCREEN');
    const localScr = detectLocalScreen();
    if (localScr !== 'UNKNOWN') {
      latestScreen = Object.assign({}, latestScreen, { screen: localScr, ts: Date.now() });
    }
  }

  function tryExitOrderToVl01nInit() {
    if (detectLocalScreen() === 'INITIAL') return { ok: true, atInit: true };
    // 1A. Universal SAP WebGUI Save/Exit confirmation dialog handler — strictly clicks NO (NEVER Yes/Save!)
    const noSaveRes = clickSaveDialogSafeButton('no_save');
    if (noSaveRes.found) {
      if (noSaveRes.clicked) return { ok: true, clickedDialog: 'NO_SAVE' };
      return { ok: false, blockedSaveDialog: true, text: noSaveRes.text || 'Save dialog blocked' };
    }
    // 1B. Check any remaining discard/exit/fatal confirmation dialogs
    const dialogs = document.querySelectorAll('[role="dialog"], [role="alertdialog"], .lsPopup, .urPW, .urMbox, [ct="PW"], [ct="MBOX"], .lsDlg, .urMsgBox, .urPopup');
    for (let i = 0; i < dialogs.length; i++) {
      const dlg = dialogs[i];
      if (hudEl && hudEl.contains(dlg)) continue;
      if (!isVisible(dlg)) continue;
      const txt = cleanHdrText(dlg.textContent);
      if (!txt || /log\\s*off|sign\\s*out|delete\\s+selected\\s+item/i.test(txt)) continue;
      const btns = dlg.querySelectorAll(SAP_BTN_SEL);
      for (let b = 0; b < btns.length; b++) {
        const cand = closestClickable(btns[b]);
        if (!cand || !isVisible(cand) || isButtonDisabled(cand)) continue;
        const texts = getPopupBtnTexts(cand);
        if (texts.some((t) => /\\bsave\\b|\\bpost\\b/i.test(t))) continue;
        if (texts.some((t) => /^(discard|do\\s*not\\s*save|don'?t\\s*save|exit\\s*without\\s*saving|leave)(?:\\s*\\([^)]*\\))?$/i.test(t)) ||
            (/do\\s*you\\s*want\\s*to\\s*(?:exit|leave|cancel)|lose|lost|unsaved/i.test(txt) && texts.some((t) => /^(yes|exit|leave)(?:\\s*\\([^)]*\\))?$/i.test(t)))) {
          flashEl(cand, '#d97706');
          sapClick(cand);
          return { ok: true, clickedDialog: texts[0] || 'DISCARD' };
        }
      }
      // Fatal SAP error popup -> dismiss Close/Cancel/No ONLY (avoid blind OK/Enter if text hints at saving/creating)
      const safeClose = !/save|document|delivery|post|create/i.test(txt);
      const closeBtn = Array.from(btns).map((el) => closestClickable(el)).find((cand) => {
        if (!cand || !isVisible(cand) || isButtonDisabled(cand)) return false;
        const texts = getPopupBtnTexts(cand);
        if (safeClose) return texts.some((t) => /^(ok|close|cancel|continue|enter)(?:\\s*\\([^)]*\\))?$/i.test(t));
        return texts.some((t) => /^(no|close|cancel)(?:\\s*\\([^)]*\\))?$/i.test(t));
      });
      if (closeBtn) {
        sapClick(closeBtn);
        return { ok: true, clickedDialog: 'close' };
      }
    }
    // 2. Click SAP Back / Exit / Cancel toolbar button
    const navBtns = document.querySelectorAll(SAP_BTN_SEL);
    let backBtn = null;
    for (let i = 0; i < navBtns.length; i++) {
      const cand = closestClickable(navBtns[i]);
      if (!cand || (hudEl && hudEl.contains(cand)) || !isVisible(cand) || isButtonDisabled(cand)) continue;
      const lbl = cleanHdrText(getElLabel(cand));
      if (/^(back|exit|cancel)$/i.test(lbl) || /navigate\\s*back|back\\s*\\(f3\\)|exit\\s*\\(shift\\+f3\\)/i.test(lbl)) {
        backBtn = cand;
        break;
      }
    }
    if (backBtn) {
      flashEl(backBtn, '#d97706');
      sapClick(backBtn);
      return { ok: true, clickedBack: true };
    }
    // 3. Fallback: send SAP F3 (Back) key event
    try {
      const target = document.activeElement || document.body;
      target.dispatchEvent(new KeyboardEvent('keydown', { key: 'F3', code: 'F3', keyCode: 114, which: 114, bubbles: true, cancelable: true }));
      target.dispatchEvent(new KeyboardEvent('keyup', { key: 'F3', code: 'F3', keyCode: 114, which: 114, bubbles: true, cancelable: true }));
    } catch (e) {}
    return { ok: false, sentKey: true };
  }

  async function skipCurrentOrderAndContinue(reason, fromAuto) {
    const job = getActiveJob();
    if (!job || !currentState.queue) {
      stopAutoRun(reason || 'Queue empty.');
      return;
    }
    const cleanReason = String(reason || 'Order error').replace(/\\s+/g, ' ').trim().slice(0, 140);
    const entry = {
      demandId: job.truck.demandId || '',
      vehicleNo: job.truck.vehicleNo || '',
      salesOrder: job.order.salesOrder || '',
      jobId: job.order.jobId || '',
      drCode: job.order.drCode || '',
      partyName: job.order.partyName || '',
      reason: cleanReason,
      at: Date.now(),
    };
    const nextSkipped = Array.isArray(currentState.skippedLog) ? currentState.skippedLog.slice() : [];
    const exIdx = nextSkipped.findIndex((x) => isSkipEntryForJob(x, entry.demandId, entry.salesOrder, entry.drCode, entry.jobId));
    if (exIdx >= 0) nextSkipped[exIdx] = entry;
    else nextSkipped.push(entry);
    currentState.skippedLog = nextSkipped;
    send({ type: 'ADD_SKIPPED_ORDER', entry });

    const arNow = currentState.autoRun || {};
    const scopedOrderKeys = Array.isArray(arNow.onlyOrderKeys) ? arNow.onlyOrderKeys : [];
    const scopedDemandIds = Array.isArray(arNow.onlyDemandIds) ? arNow.onlyDemandIds : [];
    const isBalanceSweep = Boolean(arNow.balanceSweepMode);
    const hasScopeLock = isBalanceSweep || scopedOrderKeys.length > 0 || scopedDemandIds.length > 0;
    const wasRunning = Boolean(fromAuto || arNow.running);

    if (hasScopeLock) {
      const nextSlot = isBalanceSweep
        ? findNextBalanceSlot(job.ti, job.oi, false, arNow.balanceSweepDemandId || '')
        : findNextScopedSlot(job.ti, job.oi, scopedDemandIds, scopedOrderKeys, true);
      if (!nextSlot) {
        stopAutoRun('DONE! Selected run finished! ' + nextSkipped.length + ' order(s) skipped. Last: SO ' + entry.salesOrder + ' (' + cleanReason + ').');
        return;
      }
      await advanceCursorSynced({ truckIdx: nextSlot.ti, orderIdx: nextSlot.oi });
    } else {
      const q = currentState.queue;
      const curTruck = q.trucks[job.ti];
      const isLastInTruck = job.oi >= curTruck.orders.length - 1;
      const isLastOverall = isLastInTruck && job.ti >= q.trucks.length - 1;
      const nextPendingAny = findNextScopedSlot(job.ti, job.oi, [], [], true);
      if (isLastOverall || !nextPendingAny) {
        stopAutoRun('DONE! Queue finished! ' + nextSkipped.length + ' order(s) skipped. Last: SO ' + entry.salesOrder + ' (' + cleanReason + ').');
        return;
      }
      await advanceCursorSynced({ truckIdx: nextPendingAny.ti, orderIdx: nextPendingAny.oi });
    }

    const nextJob = getActiveJob();
    const nextLabel = nextJob ? ('SO ' + nextJob.order.salesOrder + (nextJob.truck.vehicleNo !== entry.vehicleNo ? ' (' + nextJob.truck.vehicleNo + ')' : '')) : 'next';
    setStatus('SKIPPED SO ' + entry.salesOrder + ' (' + cleanReason + ') -> Next: ' + nextLabel);

    if (wasRunning) {
      const scr = (Date.now() - latestScreen.ts < 2500) ? latestScreen.screen : detectLocalScreen();
      if (scr === 'INITIAL') {
        saveAutoRun(true, 'INIT');
      } else {
        latestScreen.lastSkipResetTry = 0;
        saveAutoRun(true, 'SKIP_RESET');
      }
      ensureAutoTimer();
    } else {
      syncHud();
    }
  }

  async function runAutoTick() {
    let job = getActiveJob();
    if (!job) {
      stopAutoRun('DONE! Queue finished.');
      return;
    }
    const autoDc10Tick = autoApplyNestleDc10RuleOnJob(job);
    if (autoDc10Tick.applied) {
      job = getActiveJob() || job;
      setStatus('[Auto] DC 10 Rule applied: ' + autoDc10Tick.summary + ' (' + autoDc10Tick.splitTotal + ' OBDs)');
      syncHud();
    }
    if (isDc10PendingConfirm(job)) {
      stopAutoRun('DC 10 SO! Upar choose karein kitne OBD aur kis line item ka banana hai, phir Confirm dabayein.');
      syncHud();
      return;
    }

    const ar = currentState.autoRun;
    const timings = getAutoTimings();
    let age = Date.now() - (ar.ts || 0);
    const curJobKey = getJobKey(job);
    const isSplitActive = Boolean(job.order && Number(job.order.splitTotal || 1) > 1);
    const isSharedActive = isSharedSoInQueue(job);
    const canAutoSkip = currentState.skipOnError !== false && !isSplitActive && !isSharedActive;
    const saveObdMode = Boolean(currentState.saveObdOnly);
    const mainFrameFresh = Date.now() - (latestScreen.mainTs || 0) < 3200;
    const topBusy = isSapBusy() || (mainFrameFresh
      ? (Date.now() - (latestScreen.mainBusyTs || 0) < 1400)
      : (Date.now() - (latestScreen.busyTs || 0) < 1500));
    const barrierBlocked = isStepBarrierBlocking();
    const hardPhaseAge = Date.now() - Number(ar.enteredAt || ar.ts || Date.now());
    const maxBusyResetMs = ar.phase === 'WAIT_BACK' ? 10000 : 22000;
    const waitBackAlreadySaved = ar.phase === 'WAIT_BACK' && Boolean(
      (latestScreen.savedObd && latestScreen.savedJobKey === curJobKey) ||
      (lastCapturedObd && (!latestScreen.savedJobKey || latestScreen.savedJobKey === curJobKey)) ||
      (latestScreen.savedBannerTs > 0 && latestScreen.savedBannerTs >= Number(ar.pgiClickedAt || ar.enteredAt || 0))
    );
    if ((topBusy || barrierBlocked) && !waitBackAlreadySaved && hardPhaseAge < maxBusyResetMs && currentState.autoRun && currentState.autoRun.running &&
        (ar.phase === 'WAIT_OVW' || ar.phase === 'WAIT_VERIFY' || ar.phase === 'WAIT_STEP3_READY' || ar.phase === 'WAIT_HDR' || ar.phase === 'WAIT_PGI_ACK' || ar.phase === 'WAIT_BACK' || ar.phase === 'SKIP_RESET')) {
      currentState.autoRun.ts = Date.now();
      age = 0;
    }
    queryScreenOnce();
    const scr = (Date.now() - latestScreen.ts < 2500) ? latestScreen.screen : 'UNKNOWN';

    if (scr === 'SESSION_EXPIRED' && !topBusy) {
      stopAutoRun('⏸ SAP Session Timeout / Logout! SAP dubara login karke RUN AUTO dabayein.');
      return;
    }
    if (scr === 'FORBIDDEN_VA02' && !topBusy) {
      clickShellBackButton();
      stopAutoRun('⛔ VA02 / Change Sales Order tab block! Bot ne SO lock hone se bachaya — VL01N Initial screen kholkar RUN AUTO dabayein.');
      return;
    }

    if (ar.phase === 'SKIP_RESET') {
      if (scr === 'INITIAL' && !topBusy && !barrierBlocked) {
        await delay(200);
        saveAutoRun(true, 'INIT');
        setStatus('[Auto] Back on VL01N — starting next SO ' + job.order.salesOrder + '...');
      } else if (!topBusy && !barrierBlocked && (!latestScreen.lastSkipResetTry || Date.now() - latestScreen.lastSkipResetTry > 2100)) {
        latestScreen.lastSkipResetTry = Date.now();
        dispatchAction('NAV_BACK_TO_INIT');
      }
      if (age > (topBusy ? 40000 : 20000)) {
        stopAutoRun('Skipped previous SO. Open VL01N initial screen & click RUN AUTO for SO ' + job.order.salesOrder + '.');
      }
      return;
    }

    if (ar.phase === 'INIT') {
      if (barrierBlocked && scr === 'INITIAL' && (stepSyncBarrier.action === 'RUN_FILL_VEH_AND_PGI' || (stepSyncBarrier.jobKey && stepSyncBarrier.jobKey !== curJobKey))) {
        resetStepBarrier();
      } else if (barrierBlocked) {
        setStatus('[SAP Sync] Pichhla step complete hone ka wait...');
        return;
      }
      if (enqueueCooldownUntil > Date.now()) {
        setStatus('[SAP Lock Wait] Pichhla OBD enqueue lock clear ho raha hai...');
        return;
      }
      if (awaitingCleanInitScreen) {
        if (scr === 'INITIAL' && !topBusy) {
          awaitingCleanInitScreen = false;
        } else {
          if (!topBusy && age > 3200 && (!latestScreen.lastSkipResetTry || Date.now() - latestScreen.lastSkipResetTry > 2100)) {
            latestScreen.lastSkipResetTry = Date.now();
            dispatchAction('NAV_BACK_TO_INIT');
          }
          setStatus('[SAP Sync] Pichhla OBD save settle -> Initial screen wait...');
          return;
        }
      }
      const initScopedOrderKeys = Array.isArray(ar.onlyOrderKeys) ? ar.onlyOrderKeys : [];
      const initScopedDemandIds = Array.isArray(ar.onlyDemandIds) ? ar.onlyDemandIds : [];
      const initHasScopeLock = initScopedOrderKeys.length > 0 || initScopedDemandIds.length > 0;
      if (ar.balanceSweepMode) {
        if (!jobHasBalanceInLedger(job)) {
          const nextBal = findNextBalanceSlot(job.ti, job.oi, false, ar.balanceSweepDemandId || '');
          if (!nextBal) {
            stopAutoRun('✓ Balance Sweep COMPLETE! Sabhi remaining qty OBDs create ho gaye.');
            return;
          }
          await advanceCursorSynced({ truckIdx: nextBal.ti, orderIdx: nextBal.oi });
          setStatus('[Balance Sweep] Skipping non-balance SO -> Next Balance...');
          saveAutoRun(true, 'INIT', { pgiClicked: false, pgiJobKey: '', pgiClickedAt: 0 });
          ensureAutoTimer();
          return;
        }
      } else if (initHasScopeLock && !isSlotAllowedByScope(job.truck, job.order, initScopedDemandIds, initScopedOrderKeys)) {
        const nextAllowed = findNextScopedSlot(job.ti, job.oi, initScopedDemandIds, initScopedOrderKeys, true)
          || findNextScopedSlot(0, -1, initScopedDemandIds, initScopedOrderKeys, true);
        if (!nextAllowed) {
          stopAutoRun('DONE! Selected demand / order scope complete.');
          return;
        }
        await advanceCursorSynced({ truckIdx: nextAllowed.ti, orderIdx: nextAllowed.oi });
        saveAutoRun(true, 'INIT', { pgiClicked: false, pgiJobKey: '', pgiClickedAt: 0 });
        ensureAutoTimer();
        return;
      } else if ((curJobKey && punchedJobsThisRun[curJobKey]) || isJobFullyDoneInLedger(job)) {
        if (initHasScopeLock) {
          const nextScopedDone = findNextScopedSlot(job.ti, job.oi, initScopedDemandIds, initScopedOrderKeys, true)
            || findNextScopedSlot(0, -1, initScopedDemandIds, initScopedOrderKeys, true);
          if (!nextScopedDone) {
            const skippedListNow = Array.isArray(currentState.skippedLog) ? currentState.skippedLog : [];
            const isInSkip = skippedListNow.some((sk) => isSkipEntryForJob(sk, job.truck && job.truck.demandId, job.order.salesOrder, job.order.drCode, job.order.jobId));
            stopAutoRun(isInSkip
              ? 'DONE-LOCK: SO ' + job.order.salesOrder + ' pehle se DONE mark hai (double OBD block). Force dubara run karne ke liye "Ignore Done" OFF karein.'
              : 'DONE! Selected demand / order(s) already have OBDs.');
            return;
          }
          setStatus('IGNORED SO ' + job.order.salesOrder + ' (Already punched) -> Next Selected...');
          resetStepBarrier();
          await advanceCursorSynced({ truckIdx: nextScopedDone.ti, orderIdx: nextScopedDone.oi });
          latestScreen.lastStep1Retry = 0;
          latestScreen.step1Retries = 0;
          latestScreen.mainBusyTs = 0;
          latestScreen.busyTs = 0;
          saveAutoRun(true, 'INIT', { pgiClicked: false, pgiJobKey: '', pgiClickedAt: 0 });
          ensureAutoTimer();
          return;
        }
        const nextPendingOverall = findNextScopedSlot(job.ti, job.oi, [], [], true);
        if (!nextPendingOverall) {
          stopAutoRun('DONE! All demand SKUs already have OBDs.');
          return;
        }
        const prevTi = job.ti;
        const prevOi = job.oi;
        setStatus('IGNORED SO ' + job.order.salesOrder + ' (Already punched/done) -> Moving to Next...');
        resetStepBarrier();
        await advanceCursorSynced({ truckIdx: nextPendingOverall.ti, orderIdx: nextPendingOverall.oi });
        latestScreen.lastStep1Retry = 0;
        latestScreen.step1Retries = 0;
        latestScreen.mainBusyTs = 0;
        latestScreen.busyTs = 0;
        const movedJob = getActiveJob();
        if (!movedJob || (movedJob.ti === prevTi && movedJob.oi === prevOi)) {
          stopAutoRun('DONE! All remaining demand SOs already punched.');
          return;
        }
        saveAutoRun(true, 'INIT', { pgiClicked: false, pgiJobKey: '', pgiClickedAt: 0 });
        ensureAutoTimer();
        return;
      }
      if (!normalizeValidVehicleNo(job.truck && job.truck.vehicleNo)) {
        stopAutoRun('⛔ Vehicle No missing (' + ((job.truck && job.truck.demandId) || 'Truck') + ' · SO ' + (job.order.salesOrder || '') + ') — bina Vehicle No ke OBD creation block!');
        return;
      }
      if (scr === 'INITIAL' && !topBusy) {
        lastCapturedObd = '';
        readyForNewObdCapture = true;
        latestScreen.openId = null;
        latestScreen.savedBannerTs = 0;
        latestScreen.savedObd = '';
        latestScreen.savedJobKey = '';
        latestScreen.lastStep1Retry = 0;
        latestScreen.step1Retries = 0;
        pgiLock = { jobKey: curJobKey, clicked: false, clickedAt: 0, stableInitCount: 0, obdNo: '' };
        const splitLbl = isSplitActive
          ? (' (OBD ' + (job.order.splitIndex || 1) + '/' + job.order.splitTotal + ' · Full SO Load)')
          : '';
        setStatus('[Auto 1/4] Pasting SO ' + job.order.salesOrder + splitLbl + ' + Enter...');
        dispatchAction('RUN_STEP_1');
        saveAutoRun(true, 'WAIT_OVW', { pgiClicked: false, pgiJobKey: '', pgiClickedAt: 0 });
      } else if (scr === 'OVERVIEW' && !topBusy) {
        const idCheck = checkOpenOrderMatchesJob(latestScreen.openId, job);
        if (idCheck.status === 'MISMATCH') {
          const queueHint = findQueueMatchNoteForOpenId(latestScreen.openId);
          stopAutoRun('⏸ WRONG SO OPEN! ' + idCheck.reason + queueHint + ' — VL01N Initial screen (Order:*) kholein ya sahi SO select karein.');
          return;
        }
        saveAutoRun(true, 'AT_OVW');
      } else if (scr === 'HEADER' && !topBusy) {
        const idCheck = checkOpenOrderMatchesJob(latestScreen.openId, job);
        if (idCheck.status === 'MISMATCH') {
          const queueHint = findQueueMatchNoteForOpenId(latestScreen.openId);
          stopAutoRun('⏸ WRONG SO OPEN! ' + idCheck.reason + queueHint + ' — VL01N Initial screen (Order:*) kholein ya sahi SO select karein.');
          return;
        }
        saveAutoRun(true, 'AT_HDR');
      } else if (topBusy) {
        setStatus('[SAP Wait] Initial screen load ho raha hai...');
      } else if (age > 26000) {
        stopAutoRun('Paused: Order:* screen not found. Open VL01N & click Auto-Run.');
      }
    } else if (ar.phase === 'WAIT_OVW') {
      if ((scr === 'OVERVIEW' || scr === 'HEADER_TAB') && !topBusy && !barrierBlocked) {
        const ovwCheck = checkOpenOrderMatchesJob(latestScreen.openId, job);
        if (ovwCheck.status === 'MISMATCH' && hardPhaseAge < 6000) {
          setStatus('[SAP Wait] Purana SO clear -> SO ' + job.order.salesOrder + ' load ho raha hai...');
          return;
        }
        if (ovwCheck.status === 'MISMATCH') {
          const queueHintW = findQueueMatchNoteForOpenId(latestScreen.openId);
          stopAutoRun('⏸ WRONG SO OPEN! ' + ovwCheck.reason + queueHintW + ' — VL01N Initial screen (Order:*) kholein ya sahi SO select karein.');
          return;
        }
        saveAutoRun(true, 'AT_OVW');
      } else if (scr === 'HEADER' && !topBusy && !barrierBlocked) {
        const hdrCheck = checkOpenOrderMatchesJob(latestScreen.openId, job);
        if (hdrCheck.status === 'MISMATCH' && hardPhaseAge < 6000) {
          setStatus('[SAP Wait] Header transition -> SO ' + job.order.salesOrder + '...');
          return;
        }
        if (hdrCheck.status === 'MISMATCH') {
          const queueHintH = findQueueMatchNoteForOpenId(latestScreen.openId);
          stopAutoRun('⏸ WRONG SO OPEN! ' + hdrCheck.reason + queueHintH + ' — VL01N Initial screen (Order:*) kholein ya sahi SO select karein.');
          return;
        }
        saveAutoRun(true, 'AT_HDR');
      } else if (topBusy || barrierBlocked) {
        setStatus('[SAP Wait] SO ' + job.order.salesOrder + ' load ho raha hai...');
      } else if (scr === 'INITIAL' && !topBusy && !barrierBlocked && age > 4200 && (latestScreen.step1Retries || 0) < 3 && (!latestScreen.lastStep1Retry || Date.now() - latestScreen.lastStep1Retry > 4200)) {
        // SAP swallowed Enter during post-PGI reset — automatically re-paste SO + Enter!
        latestScreen.step1Retries = (latestScreen.step1Retries || 0) + 1;
        latestScreen.lastStep1Retry = Date.now();
        readyForNewObdCapture = true;
        setStatus('[Auto 1/4] Re-pasting SO ' + job.order.salesOrder + ' (' + latestScreen.step1Retries + '/3)...');
        dispatchAction('RUN_STEP_1');
      } else if (!barrierBlocked && age > 1800 && age < 40000 && (!latestScreen.lastPopupTry || Date.now() - latestScreen.lastPopupTry > 1800)) {
        latestScreen.lastPopupTry = Date.now();
        dispatchAction('DISMISS_SAFE_POPUP');
      } else if (age > 45000) {
        if (canAutoSkip) {
          await skipCurrentOrderAndContinue('Overview did not load after SO ' + job.order.salesOrder, true);
        } else {
          stopAutoRun('⏸ Paused on SO ' + job.order.salesOrder + ' (Overview load nahi hua). Check SAP msg bar.');
        }
      }
    } else if (ar.phase === 'AT_OVW') {
      if (topBusy || barrierBlocked) {
        currentState.autoRun.ts = Date.now();
        setStatus('[SAP Wait] Item Overview settle ho raha hai...');
        return;
      }
      if (age < timings.ovwSettleMs) {
        setStatus('[SAP Sync] SO ' + job.order.salesOrder + ' settle ho raha hai...');
        return;
      }
      const atOvwCheck = checkOpenOrderMatchesJob(latestScreen.openId, job);
      if (atOvwCheck.status === 'MISMATCH') {
        const queueHintO = findQueueMatchNoteForOpenId(latestScreen.openId);
        stopAutoRun('⏸ WRONG SO OPEN! ' + atOvwCheck.reason + queueHintO + ' — VL01N Initial screen (Order:*) kholein ya sahi SO select karein.');
        return;
      }
      const freshPlan = ensureLineSelectionsForJob(job);
      setStatus('[Auto 2/4] Verifying Demand lines + Batch Split/Picking/Delete...');
      dispatchAction('RUN_STEP_2', {
        plan: freshPlan,
        stockPolicy: currentState.stockPolicy || 'take_atp',
        fromAuto: true,
      });
      saveAutoRun(true, 'WAIT_VERIFY');
    } else if (ar.phase === 'WAIT_VERIFY') {
      if (age > (topBusy ? 80000 : 55000)) {
        if (canAutoSkip) {
          await skipCurrentOrderAndContinue('Demand line verification stalled', true);
        } else {
          stopAutoRun('⏸ Paused on SO ' + job.order.salesOrder + (isSplitActive ? ' (Multi-OBD Safe Guard)' : '') + ': Line verification stalled.');
        }
      }
    } else if (ar.phase === 'WAIT_STEP3_READY') {
      if (topBusy || barrierBlocked) {
        setStatus('[SAP Wait] Step 2 verify settle ho raha hai — Header se pehle sync wait...');
        return;
      }
      setStatus('[Sync 3/4] Verified! Opening Header...');
      latestScreen.lastHdrTry = Date.now();
      dispatchAction('RUN_STEP_3');
      saveAutoRun(true, 'WAIT_HDR');
    } else if (ar.phase === 'WAIT_HDR') {
      if (scr === 'HEADER' && !topBusy && !barrierBlocked) {
        saveAutoRun(true, 'AT_HDR');
      } else if (topBusy || barrierBlocked) {
        setStatus('[SAP Wait] Header / Custom tab open ho raha hai...');
      } else if (age > 3800 && (!latestScreen.lastHdrTry || Date.now() - latestScreen.lastHdrTry > 3600)) {
        latestScreen.lastHdrTry = Date.now();
        dispatchAction('RUN_STEP_3');
      } else if (age > 32000) {
        if (canAutoSkip) {
          await skipCurrentOrderAndContinue('Vehicle No Out not found', true);
        } else {
          stopAutoRun('⏸ Paused on SO ' + job.order.salesOrder + ': Vehicle No Out nahi mila.');
        }
      }
    } else if (ar.phase === 'AT_HDR') {
      if (topBusy || barrierBlocked) {
        currentState.autoRun.ts = Date.now();
        setStatus('[SAP Wait] Header fields settle ho rahe hain...');
        return;
      }
      if (age < timings.hdrSettleMs) {
        setStatus('[SAP Sync] Header settle ho raha hai...');
        return;
      }
      if (currentState.pauseBeforePgi) {
        setStatus(saveObdMode
          ? '[Verify Mode] Vehicle No Out bhar kar Save OBD se pehle ruk raha hai...'
          : '[Verify Mode] Vehicle No Out bhar kar PGI se pehle ruk raha hai...');
        dispatchAction('RUN_FILL_VEH_ONLY', { saveObdOnly: saveObdMode });
        saveAutoRun(true, 'WAIT_PAUSE_PGI');
      } else {
        const nowTs = Date.now();
        pgiLock = { jobKey: curJobKey, clicked: true, clickedAt: nowTs, stableInitCount: 0, obdNo: '' };
        latestScreen.lastPgiRetry = nowTs;
        latestScreen.pgiRetries = 0;
        latestScreen.savedBannerTs = 0;
        latestScreen.savedObd = '';
        latestScreen.savedJobKey = '';
        lastCapturedObd = '';
        setStatus(saveObdMode
          ? '[Auto 3/4] Filling Vehicle Out & clicking Save OBD (No PGI)...'
          : '[Auto 3/4] Filling Vehicle Out & clicking PGI...');
        dispatchAction('RUN_FILL_VEH_AND_PGI', { saveObdOnly: saveObdMode });
        saveAutoRun(true, 'WAIT_BACK', { pgiClicked: true, pgiJobKey: curJobKey, pgiClickedAt: nowTs });
      }
    } else if (ar.phase === 'WAIT_PGI_ACK') {
      // Backward compatibility if resuming an older v7.9/v7.10 session state
      saveAutoRun(true, 'WAIT_BACK', { pgiClicked: true, pgiJobKey: curJobKey, pgiClickedAt: ar.pgiClickedAt || Date.now() });
    } else if (ar.phase === 'WAIT_PAUSE_PGI') {
      if (!topBusy && !barrierBlocked && age > 4000 && age <= 16000 && (!latestScreen.lastVehTry || Date.now() - latestScreen.lastVehTry > 4000)) {
        latestScreen.lastVehTry = Date.now();
        dispatchAction('RUN_FILL_VEH_ONLY', { saveObdOnly: saveObdMode });
      } else if (age > 20000) {
        stopAutoRun(saveObdMode
          ? '⏸ PAUSED BEFORE SAVE: SO, Batch/Picking & Vehicle No Out check karein -> sahi ho to "4. Save OBD (No PGI)" dabayein.'
          : '⏸ PAUSED BEFORE PGI: SO, Batch/Picking & Vehicle No Out check karein -> sahi ho to "4. Post Goods Issue" dabayein.');
      }
    } else if (ar.phase === 'WAIT_BACK') {
      const pgiAt = (pgiLock.clicked && pgiLock.jobKey === curJobKey && pgiLock.clickedAt)
        ? pgiLock.clickedAt
        : Number(ar.pgiClickedAt || ar.ts || 0);
      const elapsedAfterPgi = pgiAt > 0 ? (Date.now() - pgiAt) : age;
      const savedBannerFresh = Boolean(latestScreen.savedBannerTs > 0 && latestScreen.savedBannerTs >= pgiAt);
      const obdConfirmedForJob = Boolean(
        (latestScreen.savedObd && latestScreen.savedJobKey === curJobKey) ||
        (lastCapturedObd && (!latestScreen.savedJobKey || latestScreen.savedJobKey === curJobKey))
      );
      const savedBannerSeen = Boolean(
        obdConfirmedForJob ||
        hasSavedDeliveryBannerOnPage() ||
        (savedBannerFresh && elapsedAfterPgi >= Math.max(timings.pgiSettleMs, 1500))
      );
      if ((obdConfirmedForJob || (savedBannerFresh && elapsedAfterPgi >= Math.max(timings.pgiSettleMs, 1500))) && stepSyncBarrier.active) {
        resetStepBarrier();
      }
      const barrierNow = isStepBarrierBlocking();
      const postSaveReadyScreen =
        scr === 'INITIAL' ||
        (obdConfirmedForJob && elapsedAfterPgi >= Math.max(timings.pgiSettleMs, 900) && (scr !== 'HEADER' || elapsedAfterPgi >= Math.max(timings.pgiSettleMs, 2200))) ||
        (savedBannerFresh && elapsedAfterPgi >= Math.max(timings.pgiSettleMs, 1200) && (scr !== 'HEADER' || elapsedAfterPgi >= Math.max(timings.pgiSettleMs, 2600)));
      const canFinishBack =
        postSaveReadyScreen &&
        !barrierNow &&
        elapsedAfterPgi >= timings.pgiSettleMs &&
        (!topBusy || savedBannerSeen || elapsedAfterPgi >= Math.max(timings.pgiSettleMs, 2200));
      if (canFinishBack) {
        const confirmedObd = latestScreen.savedObd && latestScreen.savedJobKey === curJobKey
          ? latestScreen.savedObd
          : (lastCapturedObd || '');
        if (confirmedObd) lastCapturedObd = confirmedObd;
        scanStatusForObd();
        const finalObd = (latestScreen.savedObd && latestScreen.savedJobKey === curJobKey)
          ? latestScreen.savedObd
          : (lastCapturedObd || '');
        // STRICT v8.4 LOCK: NEVER mark DONE or advance to next order without a real captured OBD number!
        if (!finalObd) {
          if (scr === 'INITIAL' && elapsedAfterPgi >= Math.max(timings.pgiSettleMs, 2800)) {
            stopAutoRun('⛔ OBD Number nahi mila (SO ' + job.order.salesOrder + (job.order.partyName ? ' · ' + job.order.partyName : '') + '): Bina OBD ke DONE mark nahi kiya gaya. SAP / VL02N check karein.');
            return;
          }
          setStatus('[SAP Sync] Real OBD number confirm ho raha hai...');
          return;
        }
        commitVerifiedPlanToLedger(finalObd);
        if (curJobKey) {
          punchedJobsThisRun[curJobKey] = {
            salesOrder: job.order.salesOrder || '',
            obdNo: finalObd,
            ts: Date.now(),
          };
        }
        readyForNewObdCapture = false;
        resetStepBarrier();
        latestScreen.mainBusyTs = 0;
        latestScreen.busyTs = 0;
        latestScreen.savedObd = '';
        latestScreen.savedJobKey = '';
        latestScreen.savedBannerTs = 0;
        latestScreen.lastStep1Retry = 0;
        latestScreen.step1Retries = 0;
        const soElapsed = runProgress.soStartTs > 0 ? Math.min(180000, Math.max(3000, Date.now() - runProgress.soStartTs)) : 0;
        runProgress.completedCount = (runProgress.completedCount || 0) + 1;
        if (soElapsed > 0) runProgress.totalElapsedMs = (runProgress.totalElapsedMs || 0) + soElapsed;
        runProgress.soStartTs = Date.now();
        const q = currentState.queue;
        const curTruck = q.trucks[job.ti];
        const isLastInTruck = job.oi >= curTruck.orders.length - 1;
        const isLastOverall = isLastInTruck && job.ti >= q.trucks.length - 1;

        if (ar.balanceSweepMode) {
          if (stopAfterCurrentSo) {
            const nextStopSlot = findNextBalanceSlot(job.ti, job.oi, false, ar.balanceSweepDemandId || '');
            if (nextStopSlot) {
              await advanceCursorSynced({ truckIdx: nextStopSlot.ti, orderIdx: nextStopSlot.oi });
            }
            stopAutoRun('⏹ Stopped cleanly after SO ' + job.order.salesOrder + ' (OBD ' + (lastCapturedObd || 'saved') + '). Next balance order ready!');
            return;
          }
          const nextBalSlot = findNextBalanceSlot(job.ti, job.oi, false, ar.balanceSweepDemandId || '');
          if (!nextBalSlot) {
            stopAutoRun('✓ Balance Sweep COMPLETE! Sabhi remaining qty OBDs ban gaye (' + runProgress.completedCount + ' OBD).');
            return;
          }
          await advanceCursorSynced({ truckIdx: nextBalSlot.ti, orderIdx: nextBalSlot.oi });
          const nextBalJob = getActiveJob();
          awaitingCleanInitScreen = (scr !== 'INITIAL');
          saveAutoRun(true, 'INIT', { pgiClicked: false, pgiJobKey: '', pgiClickedAt: 0 });
          ensureAutoTimer();
          nudgeAutoTick(awaitingCleanInitScreen ? 120 : 35);
          if (nextBalJob) {
            if (normSoKeyClient(nextBalJob.order.salesOrder) === normSoKeyClient(job.order.salesOrder)) {
              enqueueCooldownUntil = Date.now() + 950;
            }
            setStatus('[Balance Sweep] Next Balance SO ' + nextBalJob.order.salesOrder + ' (' + nextBalJob.truck.vehicleNo + ')...');
          }
        } else {
          const scopedOrderKeys = Array.isArray(ar.onlyOrderKeys) ? ar.onlyOrderKeys : [];
          const scopedDemandIds = Array.isArray(ar.onlyDemandIds) ? ar.onlyDemandIds : [];
          const hasScopeLock = scopedOrderKeys.length > 0 || scopedDemandIds.length > 0;
          const nextScopedSlot = hasScopeLock
            ? (findNextScopedSlot(job.ti, job.oi, scopedDemandIds, scopedOrderKeys, true)
              || findNextScopedSlot(0, -1, scopedDemandIds, scopedOrderKeys, true))
            : null;
          if (stopAfterCurrentSo) {
            if (hasScopeLock) {
              if (nextScopedSlot) await advanceCursorSynced({ truckIdx: nextScopedSlot.ti, orderIdx: nextScopedSlot.oi });
            } else if (!isLastOverall) {
              const nextStopOverall = findNextScopedSlot(job.ti, job.oi, [], [], true);
              if (nextStopOverall) await advanceCursorSynced({ truckIdx: nextStopOverall.ti, orderIdx: nextStopOverall.oi });
            }
            stopAutoRun('⏹ Stopped cleanly after SO ' + job.order.salesOrder + ' (OBD ' + (lastCapturedObd || 'saved') + '). Next SO ready!');
            return;
          }
          if (hasScopeLock) {
            if (!nextScopedSlot) {
              const trTally = computeTruckTallyClient(curTruck);
              const tallyTxt = trTally.status === 'MATCH'
                ? ('Tally OK (' + trTally.punchedQty + '/' + trTally.demandQty + ' CS)')
                : (trTally.status === 'SHORT'
                  ? ('Short: -' + trTally.shortQty + ' CS (' + trTally.punchedQty + '/' + trTally.demandQty + ')')
                  : '');
              const doneMsg = scopedOrderKeys.length > 0
                ? ('✓ Selected Run COMPLETE! ' + runProgress.completedCount + ' order(s) processed.')
                : (scopedDemandIds.length > 1
                  ? ('✓ Multi-Demand COMPLETE! ' + scopedDemandIds.length + ' selected truck(s) processed (' + runProgress.completedCount + ' OBD).')
                  : ('DONE! Truck ' + curTruck.vehicleNo + ' COMPLETE!' + (tallyTxt ? ' ' + tallyTxt : '')));
              stopAutoRun(doneMsg);
              return;
            }
            const prevSoNorm = normSoKeyClient(job.order.salesOrder);
            await advanceCursorSynced({ truckIdx: nextScopedSlot.ti, orderIdx: nextScopedSlot.oi });
            const nextJob = getActiveJob();
            if (!nextJob) {
              stopAutoRun('DONE! Selected order(s) processed.');
              return;
            }
            if (nextJob.ti !== job.ti) {
              const trTally = computeTruckTallyClient(curTruck);
              const tallyNote = trTally.status === 'MATCH'
                ? ('Tally OK (' + trTally.punchedQty + '/' + trTally.demandQty + ' CS)')
                : (trTally.status === 'SHORT'
                  ? ('Short: -' + trTally.shortQty + ' CS (' + trTally.punchedQty + '/' + trTally.demandQty + ')')
                  : 'Moving to next selected truck');
              notifyBotEvent('done', 'Truck ' + curTruck.vehicleNo + ' Complete -> ' + nextJob.truck.vehicleNo, tallyNote);
            }
            awaitingCleanInitScreen = (scr !== 'INITIAL');
            saveAutoRun(true, 'INIT', { pgiClicked: false, pgiJobKey: '', pgiClickedAt: 0 });
            ensureAutoTimer();
            nudgeAutoTick(awaitingCleanInitScreen ? 120 : 35);
            const isSameSoReload = normSoKeyClient(nextJob.order.salesOrder) === prevSoNorm;
            if (isSameSoReload) {
              enqueueCooldownUntil = Date.now() + 950;
              setStatus('[Same SO Reload] OBD ' + (job.order.splitIndex || 1) + '/' + (job.order.splitTotal || 1) + ' done! Lock clear wait (1s) -> SO ' + nextJob.order.salesOrder + ' OBD ' + (nextJob.order.splitIndex || 2) + '/' + (nextJob.order.splitTotal || 2) + '...');
            } else {
              setStatus('[Auto] Next SO: ' + nextJob.order.salesOrder + (nextJob.ti !== job.ti ? ' (' + nextJob.truck.vehicleNo + ')' : '') + '...');
            }
            return;
          }
          const nextPendingSlotAll = findNextScopedSlot(job.ti, job.oi, [], [], true);
          if (isLastOverall || !nextPendingSlotAll) {
            const skipCnt = Array.isArray(currentState.skippedLog) ? currentState.skippedLog.length : 0;
            const trTally = computeTruckTallyClient(curTruck);
            const tallyTxt = trTally.status === 'MATCH'
              ? ('Tally OK (' + trTally.punchedQty + '/' + trTally.demandQty + ' CS)')
              : (trTally.status === 'SHORT'
                ? ('Short: -' + trTally.shortQty + ' CS (' + trTally.punchedQty + '/' + trTally.demandQty + ')')
                : '');
            stopAutoRun('DONE! All SOs processed' + (tallyTxt ? ' · ' + tallyTxt : '') + (skipCnt > 0 ? ' (' + skipCnt + ' skipped).' : '.'));
            return;
          }
          const isNextDifferentTruck = nextPendingSlotAll.ti !== job.ti;
          if ((isLastInTruck || isNextDifferentTruck) && !currentState.autoContinueTruck) {
            const trTally = computeTruckTallyClient(curTruck);
            const tallyMsg = trTally.status === 'MATCH'
              ? ('Tally OK (' + trTally.punchedQty + '/' + trTally.demandQty + ' CS)')
              : (trTally.status === 'SHORT'
                ? ('Short Punch: -' + trTally.shortQty + ' CS (' + trTally.punchedQty + '/' + trTally.demandQty + ')')
                : 'Ready for next truck.');
            stopAutoRun('DONE! Truck ' + curTruck.vehicleNo + ' COMPLETE! ' + tallyMsg);
            return;
          }
          if (isLastInTruck || isNextDifferentTruck) {
            const trTally = computeTruckTallyClient(curTruck);
            const tallyNote = trTally.status === 'MATCH'
              ? ('Tally OK (' + trTally.punchedQty + '/' + trTally.demandQty + ' CS)')
              : (trTally.status === 'SHORT'
                ? ('Short: -' + trTally.shortQty + ' CS (' + trTally.punchedQty + '/' + trTally.demandQty + ')')
                : 'Auto Next Truck ON');
            notifyBotEvent('done', 'Truck ' + curTruck.vehicleNo + ' Complete -> Next Truck', tallyNote);
          }
          const prevTi = job.ti;
          const prevOi = job.oi;
          const prevSoNorm = normSoKeyClient(job.order.salesOrder);
          await advanceCursorSynced({ truckIdx: nextPendingSlotAll.ti, orderIdx: nextPendingSlotAll.oi });
          const nextJob = getActiveJob();
          if (!nextJob || (nextJob.ti === prevTi && nextJob.oi === prevOi)) {
            stopAutoRun('DONE! All SOs processed.');
            return;
          }
          awaitingCleanInitScreen = (scr !== 'INITIAL');
          saveAutoRun(true, 'INIT', { pgiClicked: false, pgiJobKey: '', pgiClickedAt: 0 });
          ensureAutoTimer();
          nudgeAutoTick(awaitingCleanInitScreen ? 120 : 35);
          const isSameSoReload = normSoKeyClient(nextJob.order.salesOrder) === prevSoNorm;
          if (isSameSoReload) {
            enqueueCooldownUntil = Date.now() + 950;
            setStatus('[Same SO Reload] OBD ' + (job.order.splitIndex || 1) + '/' + (job.order.splitTotal || 1) + ' done! Lock clear wait (1s) -> SO ' + nextJob.order.salesOrder + ' OBD ' + (nextJob.order.splitIndex || 2) + '/' + (nextJob.order.splitTotal || 2) + '...');
          } else {
            setStatus('[Auto] Next SO: ' + nextJob.order.salesOrder + '...');
          }
        }
      } else if (hardPhaseAge > 55000 && !obdConfirmedForJob) {
        stopAutoRun(saveObdMode
          ? ('⏸ Paused after Save OBD on SO ' + job.order.salesOrder + ': Real OBD confirm nahi hua / Initial screen nahi aaya. VL02N aur message bar check karein.')
          : ('⏸ Paused after PGI on SO ' + job.order.salesOrder + ': Real OBD confirm nahi hua / Initial screen nahi aaya. VL02N aur message bar check karein.'));
      } else if (obdConfirmedForJob) {
        setStatus('[SAP Sync] OBD saved — next order load ho raha hai...');
      } else if (!topBusy && !barrierNow && scr === 'HEADER' && elapsedAfterPgi > 1800 && latestScreen.headerErr && (Date.now() - (latestScreen.headerErrTs || 0) < 4000)) {
        stopAutoRun('⛔ SAP Save/PGI Error (SO ' + job.order.salesOrder + '): ' + latestScreen.headerErr);
      } else if (topBusy || barrierNow) {
        setStatus(saveObdMode ? '[SAP Wait] OBD Save ho raha hai...' : '[SAP Wait] Post Goods Issue save ho raha hai...');
      } else if (scr === 'HEADER' && !topBusy && !barrierNow && age > 5500 && (latestScreen.pgiRetries || 0) < 2 && (!latestScreen.lastPgiRetry || Date.now() - latestScreen.lastPgiRetry > 5500)) {
        // Still on Header after first click — retry once cleanly!
        latestScreen.pgiRetries = (latestScreen.pgiRetries || 0) + 1;
        latestScreen.lastPgiRetry = Date.now();
        setStatus(saveObdMode
          ? ('[Auto 3/4] Retrying Save OBD click (' + latestScreen.pgiRetries + '/2)...')
          : ('[Auto 3/4] Retrying PGI click (' + latestScreen.pgiRetries + '/2)...'));
        dispatchAction('RUN_FILL_VEH_AND_PGI', { saveObdOnly: saveObdMode });
      } else if (scr === 'INITIAL' && elapsedAfterPgi < timings.pgiSettleMs) {
        setStatus(saveObdMode ? '[SAP Sync] OBD Save done — starting next SO...' : '[SAP Sync] PGI done — starting next SO...');
      } else if (!barrierNow && age > 2400 && age < 45000 && (!latestScreen.lastPopupTry || Date.now() - latestScreen.lastPopupTry > 2000)) {
        latestScreen.lastPopupTry = Date.now();
        dispatchAction('DISMISS_SAFE_POPUP');
      } else if (age > 2600) {
        setStatus('[SAP Sync] Waiting for next Initial screen...');
      }
    }
  }

  /* ---- CALIBRATION CLICK PICKER ---- */
  function startPick(fieldKey, label) {
    pickMode = fieldKey;
    setStatus('CLICK NOW inside SAP: ' + label);
  }

  document.addEventListener('click', (e) => {
    if (!pickMode) return;
    if (hudEl && hudEl.contains(e.target)) return;
    e.preventDefault();
    e.stopPropagation();
    const key = pickMode;
    pickMode = null;
    const rawTarget = e.target;
    const targetEl = (key === 'pgiBtn' || key === 'saveBtn' || key === 'headerBtn' || key === 'customTab') ? closestClickable(rawTarget) : rawTarget;
    const sel = buildUniqueSelector(targetEl);
    if (sel) {
      const obj = {};
      obj[key] = sel;
      flashEl(targetEl, '#1d4ed8');
      send({ type: 'SAVE_CALIBRATION', host: HOST_KEY, fields: obj }).then(() => {
        reportResult({ ok: true, msg: 'Saved selector for ' + key + '!' });
      });
    }
  }, true);

  function computeTruckTallyClient(truck) {
    if (!truck || !Array.isArray(truck.orders) || truck.orders.length === 0) {
      return { demandQty: 0, punchedQty: 0, shortQty: 0, doneOrders: 0, totalOrders: 0, status: 'EMPTY' };
    }
    let demandQty = 0;
    let punchedQty = 0;
    let doneOrders = 0;
    const seenKeys = {};
    const orders = truck.orders;
    for (let oi = 0; oi < orders.length; oi++) {
      const ord = orders[oi];
      if (!ord) continue;
      const lines = Array.isArray(ord.lines) ? ord.lines : [];
      let allDone = lines.length > 0;
      for (let li = 0; li < lines.length; li++) {
        const ln = lines[li];
        if (!ln) continue;
        demandQty += Math.max(0, Number(ln.qty || 0));
        const e = findLedgerEntryForLine({ truck, order: ord }, ln);
        if (!e || e.lastStatus !== 'DONE') allDone = false;
        const lk = makeSkuLedgerKeyClient(truck.demandId, ord.salesOrder, ln.materialNorm || ln.materialCode, ln.itemNo, getSplitObdTagClient(ord), ord.drCode);
        if (e && !seenKeys[lk]) {
          seenKeys[lk] = true;
          punchedQty += Math.max(0, Number(e.punchedQty || 0));
        }
      }
      if (allDone) doneOrders += 1;
    }
    demandQty = Math.round(demandQty * 100) / 100;
    punchedQty = Math.round(Math.min(demandQty, punchedQty) * 100) / 100;
    const shortQty = Math.max(0, Math.round((demandQty - punchedQty) * 100) / 100);
    const status = demandQty <= 0 ? 'EMPTY' : (punchedQty <= 0.001 ? 'OPEN' : (shortQty <= 0.001 ? 'MATCH' : 'SHORT'));
    return { demandQty, punchedQty, shortQty, doneOrders, totalOrders: orders.length, status };
  }

  function publishVl01nLiveStatusToAppPage(statusObj) {
    if (!IS_TOP || IS_SAP_PAGE || !statusObj) return;
    try {
      localStorage.setItem('gd_vl01n_bot_live_status_v1', JSON.stringify(statusObj));
      window.postMessage({ source: 'GD_BOT_LIVE_STATUS', status: statusObj }, '*');
    } catch (e) {}
  }

  function handleVl01nHotkeyAction(cmd) {
    if (!IS_TOP) return;
    const active = Boolean(currentState.hudOpen || (currentState.autoRun && currentState.autoRun.running));
    if (!active) return;
    if (cmd === 'RUN_PAUSE') {
      if (currentState.autoRun && currentState.autoRun.running) stopAutoRun('Paused by Alt+P.');
      else void startAutoRun();
    } else if (cmd === 'NEXT_SKIP') {
      if (currentState.autoRun && currentState.autoRun.running) {
        skipCurrentOrderAndContinue('Skipped by Alt+N.', true);
      } else {
        stepOrder(1);
        setStatus('Moved to next SO (Alt+N).');
      }
    } else if (cmd === 'MINI_TOGGLE') {
      const next = !(currentState.hudStyle && currentState.hudStyle.collapsed);
      currentState.hudStyle = Object.assign({}, currentState.hudStyle || {}, { collapsed: next });
      send({ type: 'SET_HUD_STYLE', style: currentState.hudStyle });
      applyHudStyle(currentState.hudStyle);
    } else if (cmd === 'SYNC_APP') {
      setStatus('SAP Sync (Alt+S): GaadiDispatch queue pull ho raha hai...');
      void tryAutoPullQueue(true);
    }
  }

  /* ---- KEYBOARD SHORTCUTS (Edge & Chrome): Alt+Shift+B HUD · Alt+P Run/Pause · Alt+S Sync · Alt+N Next/Skip · Alt+M Mini · Esc Stop ---- */
  document.addEventListener('keydown', (e) => {
    if (e.altKey && e.shiftKey && (e.key === 'B' || e.key === 'b' || e.code === 'KeyB')) {
      e.preventDefault();
      if (IS_TOP) {
        send({ type: 'TOGGLE_HUD', open: !currentState.hudOpen });
      } else {
        window.top.postMessage({ source: 'GD_VL01N_BOT', action: 'TOGGLE_HUD_KEY' }, '*');
      }
    } else if (e.altKey && !e.shiftKey && !e.ctrlKey && !e.metaKey) {
      const k = String(e.key || '').toLowerCase();
      const c = String(e.code || '');
      let hk = '';
      if (k === 'p' || c === 'KeyP') hk = 'RUN_PAUSE';
      else if (k === 'n' || c === 'KeyN') hk = 'NEXT_SKIP';
      else if (k === 'm' || c === 'KeyM') hk = 'MINI_TOGGLE';
      else if (k === 's' || c === 'KeyS') hk = 'SYNC_APP';
      if (hk) {
        if (IS_TOP) {
          if (currentState.hudOpen || (currentState.autoRun && currentState.autoRun.running)) {
            e.preventDefault();
            handleVl01nHotkeyAction(hk);
          }
        } else {
          window.top.postMessage({ source: 'GD_VL01N_BOT', action: 'HOTKEY_ACTION', cmd: hk }, '*');
        }
      }
    } else if (e.key === 'Escape') {
      if (pickMode) {
        pickMode = null;
        setStatus('Calibration cancelled.');
      } else if (IS_TOP) {
        if ((currentState.autoRun && currentState.autoRun.running) || autoLoopTimer) {
          stopAutoRun('Stopped by Esc.');
          send({ type: 'REMOTE_STOP_AUTORUN', reason: 'Stopped by Esc.' });
        }
      } else {
        window.top.postMessage({ source: 'GD_VL01N_BOT', action: 'ESC_STOP' }, '*');
      }
    }
  }, true);
  window.addEventListener('keydown', (e) => {
    if (e.key !== 'Escape') return;
    if (pickMode) {
      pickMode = null;
      setStatus('Calibration cancelled.');
      return;
    }
    if (IS_TOP) {
      if ((currentState.autoRun && currentState.autoRun.running) || autoLoopTimer) {
        stopAutoRun('Stopped by Esc.');
        send({ type: 'REMOTE_STOP_AUTORUN', reason: 'Stopped by Esc.' });
      }
    } else {
      window.top.postMessage({ source: 'GD_VL01N_BOT', action: 'ESC_STOP' }, '*');
    }
  }, true);

  /* ---- MESSAGE BRIDGE (GAADIDISPATCH AUTO-LOAD + TOP FRAME <-> CHILD SAP IFRAMES) ---- */
  window.addEventListener('message', async (ev) => {
    const d = ev.data;
    if (!d) return;

    // 1. Direct AUTO-LOAD Queue + Settings + Live Status bridge from GaadiDispatch Web App
    if (d.source === 'GD_APP_QUEUE' && ev.source === window) {
      if (d.action === 'LOAD_QUEUE' && d.queue && d.queue.app === 'GaadiDispatch-Fiori-VL01N' && Array.isArray(d.queue.trucks) && d.queue.trucks.length > 0) {
        send({
          type: 'SET_QUEUE',
          payload: d.queue,
          autoOpenSap: true,
          preserveCursor: d.preserveCursor !== false,
          replaceAll: Boolean(d.replaceAll),
          autoContinueTruck: typeof d.autoContinueTruck === 'boolean'
            ? d.autoContinueTruck
            : (typeof d.queue.autoContinueTruck === 'boolean' ? d.queue.autoContinueTruck : undefined),
        });
      } else if (d.action === 'CLEAR_QUEUE') {
        send({ type: 'CLEAR_ALL' });
      } else if (d.action === 'SET_AUTO_NEXT_TRUCK') {
        send({ type: 'SET_AUTO_NEXT_TRUCK', enabled: Boolean(d.enabled) });
      } else if (d.action === 'SET_PAUSE_BEFORE_PGI') {
        send({ type: 'SET_PAUSE_BEFORE_PGI', enabled: Boolean(d.enabled), ts: Number(d.ts || Date.now()) });
      } else if (d.action === 'SET_SAVE_OBD_ONLY') {
        send({ type: 'SET_SAVE_OBD_ONLY', enabled: Boolean(d.enabled), ts: Number(d.ts || Date.now()) });
      } else if (d.action === 'SET_BATCH_SPLIT_MODE') {
        send({ type: 'SET_BATCH_SPLIT_MODE', mode: d.mode === 'with_picking_plus' ? 'with_picking_plus' : 'button_only', ts: Number(d.ts || Date.now()) });
      } else if (d.action === 'SET_DC10_SEPARATE_SKUS' && d.patterns) {
        send({ type: 'SET_DC10_SEPARATE_SKUS', patterns: d.patterns });
      } else if (d.action === 'REQUEST_LIVE_STATUS' && CAN_BRIDGE_APP) {
        const resp = await send({ type: 'GET_LIVE_STATUS' });
        if (resp && resp.ok && resp.status) publishVl01nLiveStatusToAppPage(resp.status);
      } else if (d.action === 'REMOTE_STOP_AUTORUN' && CAN_BRIDGE_APP) {
        await send({ type: 'REMOTE_STOP_AUTORUN' });
      } else if (d.action === 'REMOTE_START_AUTORUN' && CAN_BRIDGE_APP) {
        await send({ type: 'REMOTE_START_AUTORUN', focusTab: d.focusTab !== false });
      } else if (d.action === 'REMOTE_OPEN_SAP_APP' && CAN_BRIDGE_APP) {
        await send({ type: 'REMOTE_OPEN_SAP_APP', target: String(d.target || 'vl01n') });
      } else if (d.action === 'REMOTE_STEP_ORDER' && CAN_BRIDGE_APP) {
        await send({ type: 'REMOTE_STEP_ORDER', delta: Number(d.delta || 1) });
      } else if (d.action === 'REMOTE_SET_SPEED' && CAN_BRIDGE_APP) {
        await send({ type: 'SET_SPEED_PROFILE', profile: d.profile });
      } else if (d.action === 'REMOTE_SET_IGNORE_DONE' && CAN_BRIDGE_APP) {
        await send({ type: 'SET_IGNORE_DONE_SKU', enabled: Boolean(d.enabled) });
      } else if (d.action === 'REMOTE_SET_SKIP_ERR' && CAN_BRIDGE_APP) {
        await send({ type: 'SET_SKIP_ON_ERROR', enabled: Boolean(d.enabled) });
      } else if (d.action === 'REMOTE_STEP_ACTION' && CAN_BRIDGE_APP) {
        await send({ type: 'REMOTE_STEP_ACTION', stepAction: String(d.stepAction || ''), focusTab: d.focusTab !== false });
      } else if (d.action === 'REMOTE_CLEAR_SKIPPED_LOG' && CAN_BRIDGE_APP) {
        await send({ type: 'CLEAR_SKIPPED_LOG' });
      }
      return;
    }

    if (d.source !== 'GD_VL01N_BOT') return;

    if (d.action === 'TOGGLE_HUD_KEY' && IS_TOP) {
      send({ type: 'TOGGLE_HUD', open: !currentState.hudOpen });
    } else if (d.action === 'HOTKEY_ACTION' && IS_TOP) {
      handleVl01nHotkeyAction(d.cmd);
    } else if (d.action === 'ESC_STOP' && IS_TOP) {
      stopAutoRun('Stopped by Esc.');
      send({ type: 'REMOTE_STOP_AUTORUN', reason: 'Stopped by Esc.' });
    } else if (d.action === 'STEP2_VERIFIED' && IS_TOP) {
      handleStep2Verified(d);
    } else if (d.action === 'SAP_LINES_SCANNED' && IS_TOP) {
      if (d.soKey && d.sapLines) {
        lineSelections[d.soKey] = d.sapLines;
        activeSoLinesKey = '';
      }
      if (Array.isArray(d.report)) lastLineReport = d.report;
      if (d.msg) setStatus(d.msg);
      syncHud();
    } else if (d.action === 'RESULT' && IS_TOP) {
      if (d.msg) setStatus(d.msg);
      if (Array.isArray(d.report)) {
        lastLineReport = d.report;
        syncHud();
      }
    } else if (d.action === 'SCREEN_STATE' && IS_TOP) {
      const nowS = Date.now();
      if (d.fromMain) {
        latestScreen.mainTs = nowS;
        if (d.busy) latestScreen.mainBusyTs = nowS;
        else latestScreen.mainBusyTs = 0;
      }
      if (d.busy) latestScreen.busyTs = nowS;
      else if (d.screen && d.screen !== 'UNKNOWN' && d.fromMain) latestScreen.busyTs = 0;
      if (d.savedBanner) latestScreen.savedBannerTs = nowS;
      if (d.screen && d.screen !== 'UNKNOWN') {
        latestScreen.screen = d.screen;
        latestScreen.ts = nowS;
        if (d.openId !== undefined) latestScreen.openId = d.openId || null;
      }
    } else if (d.action === 'CLICK_SHELL_BACK' && IS_TOP) {
      clickShellBackButton();
    } else {
      await handleFrameAction(d.action, d);
    }
  });

  const pendingActionTimers = {};
  const pendingActionAcked = {};

  function postToTop(action, extra) {
    const payload = Object.assign({ action }, extra || {});
    if (IS_TOP) {
      handleFrameReport(payload);
    } else {
      send({ type: 'REPORT_TO_TOP', payload });
    }
  }

  function handleFrameReport(d) {
    if (!IS_TOP || !d) return;
    if (d.action === 'CLICK_SHELL_BACK_SAFE') {
      if (d.reason === 'batch_split_return') {
        clickShellBackButton();
        setTimeout(() => { clickSaveDialogSafeButton('cancel'); }, 350);
      }
      return;
    }
    if (d.action === 'ACTION_ACK' && d.reqId) {
      pendingActionAcked[d.reqId] = true;
      ackStepBarrier(d.reqId);
      if (pendingActionTimers[d.reqId]) {
        clearTimeout(pendingActionTimers[d.reqId]);
        delete pendingActionTimers[d.reqId];
      }
      return;
    }
    if (d.action === 'SCREEN_STATE') {
      const nowS = Date.now();
      if (d.fromMain) {
        latestScreen.mainTs = nowS;
        if (d.busy) latestScreen.mainBusyTs = nowS;
        else latestScreen.mainBusyTs = 0;
      }
      if (d.busy) latestScreen.busyTs = nowS;
      else if (d.screen && d.screen !== 'UNKNOWN' && d.fromMain) latestScreen.busyTs = 0;
      if (d.savedBanner) latestScreen.savedBannerTs = nowS;
      if (d.headerErr) {
        latestScreen.headerErr = String(d.headerErr);
        latestScreen.headerErrTs = nowS;
      } else if (d.screen && d.screen !== 'UNKNOWN' && !d.busy) {
        latestScreen.headerErr = '';
        latestScreen.headerErrTs = 0;
      }
      if (d.screen && d.screen !== 'UNKNOWN') {
        const prevScr = latestScreen.screen;
        latestScreen.screen = d.screen;
        latestScreen.ts = nowS;
        if (d.openId !== undefined) latestScreen.openId = d.openId || null;
        if (currentState.autoRun && currentState.autoRun.running && !d.busy && prevScr !== d.screen) {
          const ph = currentState.autoRun.phase;
          if ((ph === 'WAIT_OVW' && (d.screen === 'OVERVIEW' || d.screen === 'HEADER')) ||
              (ph === 'WAIT_HDR' && d.screen === 'HEADER') ||
              ((ph === 'WAIT_BACK' || ph === 'INIT') && d.screen === 'INITIAL')) {
            nudgeAutoTick(25);
          }
        }
      }
    } else if (d.action === 'OBD_SAVED_CONFIRMED') {
      const arNowObd = currentState.autoRun || {};
      if (arNowObd.running && arNowObd.phase !== 'WAIT_BACK' && arNowObd.phase !== 'WAIT_PGI_ACK' && arNowObd.phase !== 'WAIT_PAUSE_PGI') {
        return;
      }
      if (!arNowObd.running && !d.fromSaveClick && !readyForNewObdCapture && !(localSaveClickedAt > 0 && (Date.now() - localSaveClickedAt) < 90000)) {
        return;
      }
      if (d.obd) {
        lastCapturedObd = String(d.obd).trim().toUpperCase();
        lastVerifiedVehJobKey = '';
        latestScreen.savedObd = lastCapturedObd;
        latestScreen.savedBannerTs = Date.now();
        if (d.jobKey) {
          latestScreen.savedJobKey = String(d.jobKey);
          committedJobKeys[String(d.jobKey)] = lastCapturedObd;
        }
        if (stepSyncBarrier.active && stepSyncBarrier.action === 'RUN_FILL_VEH_AND_PGI') {
          resetStepBarrier();
        }
        setStatus('CAPTURED OBD: ' + lastCapturedObd + (d.salesOrder ? (' (' + d.salesOrder + (d.splitTag ? ' · ' + d.splitTag : '') + ')') : ''));
        if (currentState.autoRun && currentState.autoRun.running && currentState.autoRun.phase === 'WAIT_BACK') {
          nudgeAutoTick(60);
        }
      }
    } else if (d.action === 'STEP2_HEARTBEAT') {
      if (stepSyncBarrier.active) {
        stepSyncBarrier.lastBeatTs = Date.now();
      }
      if (currentState.autoRun && currentState.autoRun.running && (currentState.autoRun.phase === 'WAIT_VERIFY' || currentState.autoRun.phase === 'WAIT_STEP3_READY')) {
        currentState.autoRun.ts = Date.now();
      }
      if (d.note) setStatus((d.busy ? '[SAP Wait] ' : '[Auto 2/4] ') + d.note);
    } else if (d.action === 'STEP2_VERIFIED') {
      if (d.reqId) pendingActionAcked[d.reqId] = true;
      completeStepBarrier(d.reqId, 'RUN_STEP_2');
      handleStep2Verified(d);
    } else if (d.action === 'SAP_LINES_SCANNED') {
      if (d.reqId) pendingActionAcked[d.reqId] = true;
      completeStepBarrier(d.reqId, 'SCAN_SAP_LINES');
      if (d.soKey && d.sapLines) {
        lineSelections[d.soKey] = d.sapLines;
        activeSoLinesKey = '';
      }
      if (Array.isArray(d.report)) lastLineReport = d.report;
      if (d.msg) setStatus(d.msg);
      syncHud();
    } else if (d.action === 'RESULT') {
      if (d.reqId) pendingActionAcked[d.reqId] = true;
      completeStepBarrier(d.reqId, d.fromAction || '');
      if (d.soKey && d.updatedPlan) {
        lineSelections[d.soKey] = d.updatedPlan;
        activeSoLinesKey = '';
      }
      if (d.ok) lastStopWasStock = false;
      else if (d.hasStockShortage || /MISSING SKU|ZERO STOCK|SHORT QTY/i.test(String(d.msg || ''))) lastStopWasStock = true;
      if (d.blockedSave) {
        stopAutoRun('⛔ Save Document popup blocked! Bot ne galat/baki lines ko save nahi kiya: ' + d.blockedSave);
        syncHud();
        return;
      }
      if (d.fatalPopup) {
        const aj = getActiveJob();
        const isSplitFatal = Boolean(aj && aj.order && Number(aj.order.splitTotal || 1) > 1);
        const isSharedFatal = isSharedSoInQueue(aj);
        if (currentState.autoRun && currentState.autoRun.running && currentState.skipOnError !== false && !isSplitFatal && !isSharedFatal) {
          skipCurrentOrderAndContinue('SAP Block: ' + d.fatalPopup, true);
          return;
        }
        stopAutoRun((isSplitFatal ? '⛔ MULTI-OBD SAFE STOP: ' : (isSharedFatal ? '⛔ 03 RETAIL SAFE STOP (No Skip / No Exit): ' : 'SAP Block: ')) + d.fatalPopup);
        syncHud();
        return;
      }
      if (d.fromAction === 'RUN_PGI' && d.ok) {
        localSaveClickedAt = Date.now();
        readyForNewObdCapture = true;
      }
      if (d.fromAction === 'RUN_FILL_VEH_AND_PGI') {
        const aj = getActiveJob();
        if (d.pgiClicked && aj) {
          localSaveClickedAt = Date.now();
          readyForNewObdCapture = true;
          const jkNow = getJobKey(aj);
          const nowTs = Date.now();
          pgiLock = { jobKey: jkNow, clicked: true, clickedAt: nowTs, stableInitCount: 0, obdNo: '' };
          if (currentState.autoRun && currentState.autoRun.running && (currentState.autoRun.phase === 'WAIT_PGI_ACK' || currentState.autoRun.phase === 'AT_HDR' || currentState.autoRun.phase === 'WAIT_BACK')) {
            saveAutoRun(true, 'WAIT_BACK', { pgiClicked: true, pgiJobKey: jkNow, pgiClickedAt: nowTs });
          }
        } else if (!d.pgiClicked) {
          pgiLock = { jobKey: '', clicked: false, clickedAt: 0, stableInitCount: 0, obdNo: '' };
          if (currentState.autoRun && currentState.autoRun.running) {
            stopAutoRun(d.msg || 'Save OBD / PGI blocked — Header & Vehicle Out check karein.');
            syncHud();
            return;
          }
        }
      }
      if (d.pauseBeforePgiDone && currentState.autoRun && currentState.autoRun.running) {
        stopAutoRun(d.msg || (currentState.saveObdOnly
          ? '⏸ PAUSED BEFORE SAVE: Vehicle No Out check karein → sahi ho to "4. Save OBD (No PGI)" dabayein.'
          : '⏸ PAUSED BEFORE PGI: Vehicle No Out check karein → sahi ho to "4. Post Goods Issue" dabayein.'));
        syncHud();
        return;
      }
      if (d.msg) setStatus(d.msg);
      if (Array.isArray(d.report)) {
        lastLineReport = d.report;
      }
      syncHud();
    }
  }

  async function handleFrameAction(action, d) {
    const reqId = d && d.reqId ? d.reqId : '';
    if (action !== 'QUERY_SCREEN' && isForbiddenVa02Page()) {
      return;
    }
    if (action === 'RESET_OBD_CAPTURE_LOCK') {
      readyForNewObdCapture = false;
      localSaveClickedAt = 0;
      return;
    }
    if (action === 'NAV_BACK_TO_INIT') {
      const navRes = tryExitOrderToVl01nInit();
      if (navRes && navRes.blockedSaveDialog) {
        postToTop('RESULT', { reqId, fromAction: action, ok: false, blockedSave: navRes.text || 'Save Document dialog blocked on Back/Exit' });
      }
      return;
    }
    if (action === 'DISMISS_SAFE_POPUP') {
      const pRes = autoAcceptSafeInfoDialog();
      if (pRes && pRes.blockedSave) {
        postToTop('RESULT', { reqId, fromAction: action, ok: false, blockedSave: pRes.blockedSave, msg: '⛔ Save Document popup blocked! Bot ne bina permission save nahi kiya.' });
      } else if (pRes && pRes.fatal) {
        postToTop('RESULT', { reqId, fromAction: action, ok: false, fatalPopup: pRes.fatal, msg: 'SAP Block: ' + pRes.fatal });
      } else if (pRes && pRes.clicked) {
        postToTop('RESULT', { reqId, fromAction: action, ok: true, msg: '[Auto] Info/Warning popup accepted — loading lines...' });
      }
      return;
    }
    if (action === 'START_PICK') {
      startPick(d.fieldKey, d.label);
      return;
    }
    if (action === 'QUERY_SCREEN') {
      const scr = detectLocalScreen();
      const busy = isSapBusy();
      const openId = (scr === 'OVERVIEW' || scr === 'HEADER' || scr === 'HEADER_TAB') ? detectOpenOrderIdentity() : null;
      const savedBanner = scr === 'INITIAL' ? hasSavedDeliveryBannerOnPage() : false;
      const headerErr = (scr === 'HEADER' && !busy) ? detectSapHeaderErrorBanner() : '';
      const fromMain = scr === 'INITIAL' || scr === 'OVERVIEW' || scr === 'HEADER' || scr === 'HEADER_TAB';
      if (scr !== 'UNKNOWN' || busy || savedBanner || headerErr) {
        postToTop('SCREEN_STATE', { screen: scr, busy, openId, savedBanner, headerErr, fromMain });
      }
      return;
    }
    if (!currentState.queue) {
      const st = await send({ type: 'GET_STATE' });
      if (st) currentState = st;
    }
    if (!IS_TOP && d && d.expectedCursor) {
      const curJobNow = getActiveJob();
      const curJkNow = getJobKey(curJobNow);
      const curSoNow = curJobNow ? normSoKeyClient(curJobNow.order.salesOrder) : '';
      const curDrNow = curJobNow ? normPartyCode(curJobNow.order.drCode) : '';
      const expDrNorm = d.expectedDrCode ? normPartyCode(d.expectedDrCode) : '';
      if ((d.expectedJobKey && curJkNow !== d.expectedJobKey) || (d.expectedSalesOrder && curSoNow !== normSoKeyClient(d.expectedSalesOrder)) || (expDrNorm && curDrNow !== expDrNorm)) {
        const stFresh = await send({ type: 'GET_STATE' });
        if (stFresh) currentState = stFresh;
      }
      currentState.cursor = d.expectedCursor;
    }
    if (action === 'RUN_STEP_1' || action === 'RUN_STEP_2') {
      localSaveClickedAt = 0;
    }
    if (action === 'RUN_STEP_2') {
      readyForNewObdCapture = false;
    }
    if (action === 'RUN_STEP_1' || action === 'RUN_FILL_VEH_AND_PGI' || action === 'RUN_PGI') {
      readyForNewObdCapture = true;
    }
    if (action === 'RUN_STEP_1') {
      if (!findSoField()) return;
      postToTop('ACTION_ACK', { reqId });
      const r = await runStep1PasteSo();
      postToTop('RESULT', { reqId, fromAction: action, ok: Boolean(r.ok), msg: r.msg, report: r.report });
      return;
    }
    if (action === 'RUN_STEP_2') {
      const hasTbl = Boolean(detectItemTable() || findTabByPattern(/^item\\s*overview$/i) || findPgiButton() || findSaveObdButton());
      if (!hasTbl) return;
      const tblNow = detectItemTable();
      // Only claim ownership if this frame actually has the All Items table OR an open Delete items popup!
      if (!tblNow && !/delete\\s+selected\\s+item/i.test((document.body && document.body.innerText) || '')) return;
      postToTop('ACTION_ACK', { reqId });
      const r = await runStep2FillSkus(d.plan || null, d.stockPolicy || null);
      if (d.fromAuto) {
        postToTop('STEP2_VERIFIED', { reqId, verified: Boolean(r.verified), hasStockShortage: Boolean(r.hasStockShortage), wrongOpenOrder: Boolean(r.wrongOpenOrder), sharedSoSafeStop: Boolean(r.sharedSoSafeStop), alreadyDoneLocked: Boolean(r.alreadyDoneLocked), tableNotSettled: Boolean(r.tableNotSettled), msg: r.msg, report: r.report, varianceLines: r.varianceLines || [], updatedPlan: r.updatedPlan, soKey: r.soKey });
      } else {
        postToTop('RESULT', { reqId, fromAction: action, ok: Boolean(r.ok), hasStockShortage: Boolean(r.hasStockShortage), wrongOpenOrder: Boolean(r.wrongOpenOrder), sharedSoSafeStop: Boolean(r.sharedSoSafeStop), alreadyDoneLocked: Boolean(r.alreadyDoneLocked), tableNotSettled: Boolean(r.tableNotSettled), msg: r.msg, report: r.report, varianceLines: r.varianceLines || [], updatedPlan: r.updatedPlan, soKey: r.soKey });
      }
      return;
    }
    if (action === 'SCAN_SAP_LINES') {
      if (!detectItemTable()) return;
      postToTop('ACTION_ACK', { reqId });
      const r = scanSapLinesIntoPanel();
      if (r.ok) {
        postToTop('SAP_LINES_SCANNED', { reqId, soKey: r.soKey, sapLines: r.sapLines, msg: r.msg, report: r.report });
      } else {
        postToTop('RESULT', { reqId, fromAction: action, ok: false, msg: r.msg, report: r.report });
      }
      return;
    }
    if (action === 'RUN_STEP_3') {
      if (!findVehicleOutField() && !findHeaderButton() && !findCustomTab()) return;
      postToTop('ACTION_ACK', { reqId });
      const r = runStep3HeaderVehicleOnly();
      postToTop('RESULT', { reqId, fromAction: action, ok: Boolean(r.ok), msg: r.msg, report: r.report });
      return;
    }
    if (action === 'RUN_FILL_VEH_ONLY') {
      if (!findVehicleOutField()) return;
      postToTop('ACTION_ACK', { reqId });
      const saveOnlyMode = Boolean((d && d.saveObdOnly !== undefined) ? d.saveObdOnly : currentState.saveObdOnly);
      fillDriverContactOutOptional();
      const v = fillVehicleOutNow(false);
      if (v.ok) {
        const wantVeh = String(v.vehicleNo || '').replace(/\\s+/g, '').trim().toUpperCase();
        await delay(140);
        await waitForSapReady(4000, 140, 'Confirming Vehicle Out...');
        let vfCheck = findVehicleOutField();
        let gotVeh = vfCheck ? String(vfCheck.value || '').replace(/\\s+/g, '').trim().toUpperCase() : '';
        if (gotVeh !== wantVeh && vfCheck && wantVeh) {
          setSapInputValue(vfCheck, wantVeh, true);
          await delay(180);
          await waitForSapReady(4500, 160, 'Re-confirming Vehicle Out...');
          vfCheck = findVehicleOutField();
          gotVeh = vfCheck ? String(vfCheck.value || '').replace(/\\s+/g, '').trim().toUpperCase() : '';
        }
        if (gotVeh !== wantVeh) {
          lastVerifiedVehJobKey = '';
          postToTop('RESULT', { reqId, fromAction: action, ok: false, msg: '⛔ SAP SYNC STOP: Vehicle Out "' + wantVeh + '" SAP field me retain nahi hua (got "' + gotVeh + '")!' });
          return;
        }
        lastVerifiedVehJobKey = getJobKey(getActiveJob());
        const actionBtn = saveOnlyMode ? findSaveObdButton() : findPgiButton();
        if (actionBtn) flashEl(actionBtn, '#059669');
        postToTop('RESULT', {
          reqId,
          fromAction: action,
          ok: true,
          pauseBeforePgiDone: true,
          msg: saveOnlyMode
            ? ('⏸ PAUSED BEFORE SAVE (' + v.msg + '). SAP check karein → sahi lage to "4. Save OBD (No PGI)" dabayein!')
            : ('⏸ PAUSED BEFORE PGI (' + v.msg + '). SAP check karein → sahi lage to "4. Post Goods Issue" dabayein!'),
        });
      } else {
        postToTop('RESULT', { reqId, fromAction: action, ok: false, msg: v.msg });
      }
      return;
    }
    if (action === 'RUN_FILL_VEH_AND_PGI') {
      if (!findVehicleOutField()) return;
      postToTop('ACTION_ACK', { reqId });
      const saveOnlyMode = Boolean((d && d.saveObdOnly !== undefined) ? d.saveObdOnly : currentState.saveObdOnly);
      // Commit Vehicle Out via Enter immediately so SAP WebGUI LightSpeed saves it server-side BEFORE PGI/Save click!
      fillDriverContactOutOptional();
      const v = fillVehicleOutNow(true);
      if (v.ok) {
        const wantVeh = String(v.vehicleNo || '').replace(/\\s+/g, '').trim().toUpperCase();
        await delay(saveOnlyMode ? 220 : 140);
        await waitForSapReady(6000, saveOnlyMode ? 220 : 160, saveOnlyMode ? 'Syncing Vehicle Out before Save OBD...' : 'Syncing Vehicle Out before PGI...');
        if (saveOnlyMode) await delay(240);
        let vfCheck = findVehicleOutField();
        let gotVeh = vfCheck ? String(vfCheck.value || '').replace(/\\s+/g, '').trim().toUpperCase() : '';
        if (gotVeh !== wantVeh) {
          if (vfCheck && wantVeh) {
            setSapInputValue(vfCheck, wantVeh, true);
            await delay(220);
            await waitForSapReady(6000, 220, 'Committing Vehicle Out via Enter...');
            await delay(200);
          }
          vfCheck = findVehicleOutField();
          gotVeh = vfCheck ? String(vfCheck.value || '').replace(/\\s+/g, '').trim().toUpperCase() : '';
          if (gotVeh !== wantVeh) {
            lastVerifiedVehJobKey = '';
            postToTop('RESULT', { reqId, fromAction: 'RUN_FILL_VEH_AND_PGI', pgiClicked: false, ok: false, msg: 'SAP SYNC STOP: Vehicle Out "' + wantVeh + '" SAP field me save nahi hua (got "' + gotVeh + '")! Bina Vehicle No ke OBD save block kiya.' });
            return;
          }
        }
        const actionBtn = saveOnlyMode ? findSaveObdButton() : findPgiButton();
        if (!actionBtn) {
          postToTop('RESULT', {
            reqId,
            fromAction: 'RUN_FILL_VEH_AND_PGI',
            pgiClicked: false,
            ok: false,
            msg: saveOnlyMode
              ? 'Save OBD button not found. Use "Pick Save" once.'
              : 'Post Goods Issue button not found. Use "Pick PGI" once.',
          });
          return;
        }
        lastVerifiedVehJobKey = '';
        // Send ACK BEFORE clicking Save/PGI so SAP iframe reload/navigation can never drop the confirmation!
        postToTop('RESULT', {
          reqId,
          fromAction: 'RUN_FILL_VEH_AND_PGI',
          pgiClicked: true,
          saveObdOnly: saveOnlyMode,
          ok: true,
          msg: saveOnlyMode ? 'Save OBD clicked! Waiting for next Order:* screen...' : 'PGI clicked! Waiting for next Order:* screen...',
        });
        localSaveClickedAt = Date.now();
        flashEl(actionBtn, saveOnlyMode ? '#059669' : '#b45309');
        sapClick(actionBtn);
      } else {
        postToTop('RESULT', { reqId, fromAction: 'RUN_FILL_VEH_AND_PGI', pgiClicked: false, ok: false, msg: v.msg });
      }
      return;
    }
    if (action === 'RUN_PGI') {
      const saveOnlyMode = Boolean((d && d.saveObdOnly !== undefined) ? d.saveObdOnly : currentState.saveObdOnly);
      if (saveOnlyMode ? !findSaveObdButton() : !findPgiButton()) return;
      postToTop('ACTION_ACK', { reqId });
      const jobNow = getActiveJob();
      const curJk = getJobKey(jobNow);
      const wantVeh = (jobNow && jobNow.truck) ? normalizeValidVehicleNo(jobNow.truck.vehicleNo) : '';
      if (!jobNow || !wantVeh) {
        lastVerifiedVehJobKey = '';
        postToTop('RESULT', { reqId, fromAction: action, ok: false, msg: '⛔ Vehicle No missing! Bina Vehicle No ke OBD Save/PGI block kiya.' });
        return;
      }
      let vfCheck = findVehicleOutField();
      if (vfCheck) {
        fillDriverContactOutOptional();
        let gotVeh = String(vfCheck.value || '').replace(/\\s+/g, '').trim().toUpperCase();
        if (gotVeh !== wantVeh) {
          const fv = fillVehicleOutNow(true);
          if (!fv.ok) {
            postToTop('RESULT', { reqId, fromAction: action, ok: false, msg: fv.msg });
            return;
          }
          await delay(160);
          await waitForSapReady(5000, 160, 'Syncing Vehicle Out before Save/PGI...');
          vfCheck = findVehicleOutField();
          gotVeh = vfCheck ? String(vfCheck.value || '').replace(/\\s+/g, '').trim().toUpperCase() : '';
          if (gotVeh !== wantVeh && vfCheck) {
            setSapInputValue(vfCheck, wantVeh, true);
            await delay(180);
            await waitForSapReady(5000, 160, 'Committing Vehicle Out via Enter...');
            vfCheck = findVehicleOutField();
            gotVeh = vfCheck ? String(vfCheck.value || '').replace(/\\s+/g, '').trim().toUpperCase() : '';
          }
          if (gotVeh !== wantVeh) {
            lastVerifiedVehJobKey = '';
            postToTop('RESULT', { reqId, fromAction: action, ok: false, msg: '⛔ SAP Vehicle Out mismatch — got "' + gotVeh + '", want "' + wantVeh + '" — bina Vehicle No ke OBD block!' });
            return;
          }
        }
      } else if (!curJk || lastVerifiedVehJobKey !== curJk) {
        postToTop('RESULT', { reqId, fromAction: action, ok: false, msg: '⛔ Pehle "3. Header → Veh Out" verify karein — bina Vehicle No check ke OBD Save/PGI block!' });
        return;
      }
      localSaveClickedAt = Date.now();
      lastVerifiedVehJobKey = '';
      const r = runClickPgi(saveOnlyMode);
      postToTop('RESULT', { reqId, fromAction: action, ok: Boolean(r.ok), msg: r.msg, report: r.report });
    }
  }

  function handleStep2Verified(d) {
    if (d.soKey && d.updatedPlan) {
      lineSelections[d.soKey] = d.updatedPlan;
      activeSoLinesKey = '';
    }
    if (Array.isArray(d.report)) lastLineReport = d.report;
    if (d.verified) {
      lastStopWasStock = false;
      const job = getActiveJob();
      if (job) {
        delete step2AutoRetryMap[getJobKey(job)];
      }
      const vLines = Array.isArray(d.varianceLines) ? d.varianceLines : [];
      if (job) {
        const effPlan = d.updatedPlan || lineSelections[getJobKey(job)] || ensureLineSelectionsForJob(job);
        captureVerifiedPlanForLedger(job, effPlan, vLines);
      }
      const hasVar = Boolean(lastVerifiedPlan && Array.isArray(lastVerifiedPlan.varianceLines) && lastVerifiedPlan.varianceLines.length > 0);
      if (job && currentState.autoRun && currentState.autoRun.running && currentState.autoRun.phase === 'WAIT_VERIFY') {
        if (currentState.pauseOnShort && hasVar) {
          const vSum = lastVerifiedPlan.varianceLines.map((x) => x.materialCode + ': ' + x.punchedQty + '/' + x.demandQty).join(', ');
          stopAutoRun('⚠ SHORT/ATP PAUSE: Kam qty detect hui (' + vSum + ') — verify karke "3. Header → Veh Out" dabayein.');
          syncHud();
          return;
        }
        setStatus(d.msg || '[Sync 2/4] Verified! Opening Header...');
        latestScreen.lastHdrTry = 0;
        saveAutoRun(true, 'WAIT_STEP3_READY');
        nudgeAutoTick(25);
      } else {
        const manualMsg = String(d.msg || 'VERIFIED OK').replace(/—\\s*Proceeding!/i, '— Ready! Click "3. Header → Veh Out".');
        setStatus(manualMsg);
      }
    } else {
      lastStopWasStock = Boolean(d.hasStockShortage) || /MISSING SKU|ZERO STOCK|SHORT QTY/i.test(String(d.msg || ''));
      const activeJ = getActiveJob();
      const activeJk = getJobKey(activeJ);
      if (activeJ && d.tableNotSettled && currentState.autoRun && currentState.autoRun.running && currentState.autoRun.phase === 'WAIT_VERIFY') {
        const tried = Number(step2AutoRetryMap[activeJk] || 0);
        if (tried < 2) {
          step2AutoRetryMap[activeJk] = tried + 1;
          setStatus('[SAP Wait] Table headers settle ho rahe hain — auto retry (' + (tried + 1) + '/2)...');
          saveAutoRun(true, 'AT_OVW');
          nudgeAutoTick(1200);
          syncHud();
          return;
        }
      }
      const isSplitJob = Boolean(activeJ && activeJ.order && Number(activeJ.order.splitTotal || 1) > 1);
      if (d.hasStockShortage && !d.wrongOpenOrder && activeJ && (currentState.stockPolicy === 'take_atp' || currentState.stockPolicy === 'skip_short')) {
        const zeroLines = [];
        const splitTagZ = getSplitObdTagClient(activeJ.order);
        const nowZ = Date.now();
        const nextLedZ = Object.assign({}, currentState.skuLedger || {});
        (activeJ.order.lines || []).forEach((ln) => {
          const led = findLedgerEntryForLine(activeJ, ln);
          if (isLineLockedDoneClient(activeJ, ln, led, true)) return;
          const origD = getEffectiveLineDemandQtyClient(ln, led);
          if (origD <= 0.001) return;
          const key = makeSkuLedgerKeyClient(activeJ.truck.demandId, activeJ.order.salesOrder, ln.materialCode, ln.itemNo, splitTagZ, activeJ.order.drCode);
          if (!nextLedZ[key]) {
            nextLedZ[key] = {
              key,
              demandId: activeJ.truck.demandId || '',
              vehicleNo: activeJ.truck.vehicleNo || '',
              salesOrder: activeJ.order.salesOrder || '',
              drCode: activeJ.order.drCode || '',
              partyName: activeJ.order.partyName || '',
              itemNo: ln.itemNo || '',
              materialCode: String(ln.materialCode || '').toUpperCase(),
              materialNorm: stripMatSuffix(ln.materialCode),
              splitObdTag: splitTagZ,
              isSplitSlice: Boolean(splitTagZ),
              demandQty: origD,
              punchedQty: 0,
              remainingQty: origD,
              obds: [],
              lastStatus: 'PENDING',
              updatedAt: nowZ,
            };
          }
          zeroLines.push({
            demandId: activeJ.truck.demandId || '',
            vehicleNo: activeJ.truck.vehicleNo || '',
            salesOrder: activeJ.order.salesOrder || '',
            drCode: activeJ.order.drCode || '',
            partyName: activeJ.order.partyName || '',
            itemNo: ln.itemNo || '',
            materialCode: ln.materialCode || '',
            origDemandQty: origD,
            punchedNow: 0,
            isSplitSlice: Boolean(splitTagZ),
            splitObdTag: splitTagZ,
          });
        });
        if (zeroLines.length > 0) {
          currentState.skuLedger = nextLedZ;
          send({ type: 'RECORD_SKU_PUNCH', lines: zeroLines, obdNo: '' });
        }
      }
      const isSharedJob = isSharedSoInQueue(activeJ);
      const canSkipVerifiedErr = currentState.skipOnError !== false && !isSplitJob && !isSharedJob && !d.sharedSoSafeStop && !d.hiddenDemandSafeStop;
      if (d.wrongOpenOrder) {
        stopAutoRun('⏸ ' + (d.msg || 'Wrong Sales Order open on SAP! Open VL01N Initial screen.'));
      } else if (d.sharedSoSafeStop || isSharedJob) {
        stopAutoRun('⛔ 03 RETAIL SAFE STOP (No Delete / No Skip): ' + (d.msg || 'Shared SO safety stop.'));
      } else if (d.hiddenDemandSafeStop) {
        stopAutoRun(d.msg || '⛔ SAFETY STOP: Hidden demand SKU found after scroll — paused safely!');
      } else if (d.alreadyDoneLocked && currentState.autoRun && currentState.autoRun.running && canSkipVerifiedErr) {
        skipCurrentOrderAndContinue(d.msg || 'All lines already have OBDs (Done-Line Lock)', true);
      } else if (currentState.autoRun && currentState.autoRun.running && canSkipVerifiedErr) {
        skipCurrentOrderAndContinue(d.msg || 'Demand mismatch', true);
      } else {
        stopAutoRun((isSplitJob ? '⛔ MULTI-OBD SAFE STOP (No Skip / No Save): ' : '') + (d.msg || 'STOPPED: Demand mismatch.'));
      }
    }
    syncHud();
  }

  function hasChildFrames() {
    return document.querySelectorAll('iframe, frame').length > 0;
  }

  function reportResult(res) {
    postToTop('RESULT', { ok: Boolean(res.ok), msg: res.msg, report: res.report });
  }

  const STEP_BARRIER_ACTIONS = ['RUN_STEP_1', 'RUN_STEP_2', 'RUN_STEP_3', 'RUN_FILL_VEH_ONLY', 'RUN_FILL_VEH_AND_PGI', 'RUN_PGI'];

  function dispatchAction(action, extra) {
    const reqId = action + '_' + Date.now() + '_' + Math.random().toString(36).slice(2, 6);
    const ajDispatch = getActiveJob();
    const syncMeta = (IS_TOP && action !== 'QUERY_SCREEN' && ajDispatch) ? {
      expectedCursor: currentState.cursor,
      expectedJobKey: getJobKey(ajDispatch),
      expectedSalesOrder: String(ajDispatch.order.salesOrder || ''),
      expectedDrCode: String(ajDispatch.order.drCode || ''),
    } : {};
    const payload = Object.assign({ action, reqId }, syncMeta, extra || {});
    if (IS_TOP && STEP_BARRIER_ACTIONS.indexOf(action) !== -1) {
      beginStepBarrier(action, reqId, getJobKey(ajDispatch));
    }
    // Broadcast to EVERY frame at ANY nesting depth via background.js (beats 2-level nested SAP WebGUI iframes!)
    send({ type: 'RELAY_TO_FRAMES', payload });

    if (IS_TOP && (action === 'RUN_STEP_2' || action === 'SCAN_SAP_LINES' || action === 'RUN_STEP_1' || action === 'RUN_PGI')) {
      pendingActionAcked[reqId] = false;
      const fireMiss = (retryCount) => {
        if (pendingActionAcked[reqId]) return;
        const busyNow = isSapBusy() || (Date.now() - (latestScreen.busyTs || 0) < 3000);
        if (busyNow && retryCount < 4) {
          setStatus('[SAP Wait] SAP load ho raha hai (' + (retryCount + 1) + '/4) — action wait kar raha hai...');
          pendingActionTimers[reqId] = setTimeout(() => fireMiss(retryCount + 1), 3500);
          return;
        }
        const msgMap = {
          RUN_STEP_2: 'All Items table not found in any SAP frame. Open Item Overview -> All Items.',
          SCAN_SAP_LINES: 'All Items table not found in any SAP frame.',
          RUN_STEP_1: 'Order:* input not found in any SAP frame. Open VL01N initial screen.',
          RUN_PGI: 'Post Goods Issue button not found. Click "Pick PGI" once.',
        };
        if (action === 'RUN_STEP_2' && extra && extra.fromAuto) {
          const aj2 = getActiveJob();
          const isSplitMiss = Boolean(aj2 && aj2.order && Number(aj2.order.splitTotal || 1) > 1);
          const isSharedMiss = isSharedSoInQueue(aj2);
          if (currentState.autoRun && currentState.autoRun.running && currentState.skipOnError !== false && !isSplitMiss && !isSharedMiss) {
            skipCurrentOrderAndContinue(msgMap[action], true);
          } else {
            stopAutoRun((isSplitMiss ? '⛔ MULTI-OBD SAFE STOP (No Skip): ' : (isSharedMiss ? '⛔ 03 RETAIL SAFE STOP (No Skip): ' : '')) + msgMap[action]);
          }
        } else {
          setStatus(msgMap[action] || 'Field not found on SAP screen.');
        }
      };
      pendingActionTimers[reqId] = setTimeout(() => fireMiss(0), getAutoTimings().fireMissMs);
    }
  }

  /* ---- ZERO-BLINK STABLE HUD (BUILT ONCE, ONLY TEXT/STYLE UPDATED!) ---- */
  function el(tag, styleText, text) {
    const node = document.createElement(tag);
    if (styleText) node.style.cssText = styleText;
    if (text !== undefined) node.textContent = text;
    return node;
  }

  function makeBtn(label, bg, fg, onClick) {
    const b = el(
      'button',
      'border:1px solid rgba(15,23,42,0.16);border-radius:4px;padding:4px 7px;font-size:10.5px;font-weight:700;letter-spacing:0.01em;cursor:pointer;background:' + bg + ';color:' + fg + ';transition:filter 0.12s ease;',
      label
    );
    b.type = 'button';
    b.addEventListener('click', onClick);
    return b;
  }

  const HUD_SIZE_PRESETS = {
    S: { width: 282, maxHeight: 0, preset: 'S', fontScale: 0.94 },
    M: { width: 356, maxHeight: 0, preset: 'M', fontScale: 1.0 },
    L: { width: 452, maxHeight: 0, preset: 'L', fontScale: 1.06 },
  };

  function applyHudSize(rawSize) {
    if (!hudEl) return;
    const src = (rawSize && typeof rawSize === 'object') ? rawSize : (currentState.hudSize || HUD_SIZE_PRESETS.M);
    const w = Math.max(260, Math.min(Math.min(680, Math.max(280, window.innerWidth - 16)), Math.round(Number(src.width) || 356)));
    const mh = Number(src.maxHeight) > 0
      ? Math.max(260, Math.min(Math.max(300, window.innerHeight - 16), Math.round(Number(src.maxHeight))))
      : Math.max(320, Math.round(window.innerHeight * 0.90));
    const fs = (!Number.isNaN(Number(src.fontScale)) && Number(src.fontScale) >= 0.85 && Number(src.fontScale) <= 1.25)
      ? Math.round(Number(src.fontScale) * 100) / 100
      : (w <= 298 ? 0.94 : w >= 420 ? 1.06 : 1.0);
    const preset = (src.preset === 'S' || src.preset === 'M' || src.preset === 'L' || src.preset === 'custom')
      ? src.preset
      : (w <= 298 ? 'S' : w >= 420 ? 'L' : 'M');
    currentState.hudSize = { width: w, maxHeight: Number(src.maxHeight) > 0 ? mh : 0, preset, fontScale: fs };
    hudEl.style.width = w + 'px';
    hudEl.style.maxHeight = mh + 'px';
    hudEl.style.fontSize = (Math.round(11.5 * fs * 10) / 10) + 'px';
    if (ui && ui.sizeBtns) {
      ['S', 'M', 'L'].forEach((k) => {
        const b = ui.sizeBtns[k];
        if (!b) return;
        const active = preset === k;
        b.style.background = active ? '#0284c7' : '#1e293b';
        b.style.color = active ? '#ffffff' : '#cbd5e1';
        b.style.borderColor = active ? '#38bdf8' : '#334155';
      });
    }
    const r = hudEl.getBoundingClientRect();
    if (r.width > 0 && hudEl.style.left && hudEl.style.left !== 'auto') {
      const curLeft = parseFloat(hudEl.style.left) || 0;
      if (curLeft + w > window.innerWidth - 6) {
        hudEl.style.left = Math.max(4, window.innerWidth - w - 6) + 'px';
      }
    }
  }

  function enableResize(handle, box, dir) {
    let resizing = false, sx = 0, sy = 0, sw = 0, sh = 0, sLeft = 0;
    handle.addEventListener('mousedown', (e) => {
      e.preventDefault();
      e.stopPropagation();
      resizing = true;
      const r = box.getBoundingClientRect();
      sx = e.clientX;
      sy = e.clientY;
      sw = r.width;
      sh = r.height;
      sLeft = r.left;
      if (dir === 'se') {
        box.style.right = 'auto';
        box.style.left = sLeft + 'px';
      }
    });
    window.addEventListener('mousemove', (e) => {
      if (!resizing) return;
      const dx = e.clientX - sx;
      const dy = e.clientY - sy;
      let nextW = sw;
      if (dir === 'w' || dir === 'sw') nextW = sw - dx;
      else if (dir === 'se') nextW = sw + dx;
      nextW = Math.max(260, Math.min(Math.min(680, window.innerWidth - 16), Math.round(nextW)));
      const nextMh = (dir === 'sw' || dir === 'se')
        ? Math.max(260, Math.min(window.innerHeight - 16, Math.round(sh + dy)))
        : (currentState.hudSize && currentState.hudSize.maxHeight) || 0;
      const fs = nextW <= 298 ? 0.94 : nextW >= 420 ? 1.06 : 1.0;
      applyHudSize({ width: nextW, maxHeight: nextMh, preset: 'custom', fontScale: fs });
    });
    window.addEventListener('mouseup', () => {
      if (!resizing) return;
      resizing = false;
      send({ type: 'SET_HUD_SIZE', size: currentState.hudSize });
    });
  }

  const HUD_THEMES = {
    light: { bg: '#f8fafc', text: '#0f172a', border: '#94a3b8', hdrBg: '#0f172a', hdrText: '#f8fafc', cardBg: '#ffffff', cardBorder: '#cbd5e1', subBg: '#ffffff', subBorder: '#cbd5e1', barBg: '#f1f5f9', muted: '#475569', accent: '#0f766e', accentText: '#ffffff', btnOffBg: '#1e293b', btnOffText: '#cbd5e1' },
    dark: { bg: '#0f172a', text: '#e2e8f0', border: '#334155', hdrBg: '#020617', hdrText: '#f8fafc', cardBg: '#1e293b', cardBorder: '#334155', subBg: '#1e293b', subBorder: '#475569', barBg: '#111827', muted: '#94a3b8', accent: '#0284c7', accentText: '#ffffff', btnOffBg: '#1e293b', btnOffText: '#cbd5e1' },
    fiori: { bg: '#f5f6f7', text: '#1d2d3e', border: '#89919a', hdrBg: '#0057a3', hdrText: '#ffffff', cardBg: '#ffffff', cardBorder: '#d9dfe6', subBg: '#ffffff', subBorder: '#d9dfe6', barBg: '#eaeef2', muted: '#556b82', accent: '#0a6ed1', accentText: '#ffffff', btnOffBg: '#0854a0', btnOffText: '#e8f2fd' },
    high: { bg: '#000000', text: '#fef08a', border: '#facc15', hdrBg: '#18181b', hdrText: '#facc15', cardBg: '#09090b', cardBorder: '#facc15', subBg: '#09090b', subBorder: '#facc15', barBg: '#18181b', muted: '#fde047', accent: '#facc15', accentText: '#000000', btnOffBg: '#27272a', btnOffText: '#fef08a' },
  };

  function applyHudStyle(rawStyle) {
    if (!hudEl) return;
    const src = (rawStyle && typeof rawStyle === 'object') ? rawStyle : (currentState.hudStyle || {});
    const theme = HUD_THEMES[src.theme] ? src.theme : 'light';
    const density = (src.density === 'compact' || src.density === 'comfort') ? src.density : 'normal';
    const opNum = Number(src.opacity);
    const opacity = (opNum === 0.92 || opNum === 0.82) ? opNum : 1;
    const dock = src.dock === 'left' ? 'left' : 'right';
    const collapsed = Boolean(src.collapsed);
    const showCal = src.showCal !== false;
    const posLeft = (src.posLeft !== null && src.posLeft !== undefined && !Number.isNaN(Number(src.posLeft))) ? Number(src.posLeft) : null;
    const posTop = (src.posTop !== null && src.posTop !== undefined && !Number.isNaN(Number(src.posTop))) ? Number(src.posTop) : null;
    currentState.hudStyle = { theme, density, opacity, dock, collapsed, showCal, posLeft, posTop };

    const pal = HUD_THEMES[theme];
    hudEl.style.background = pal.bg;
    hudEl.style.color = pal.text;
    hudEl.style.borderColor = pal.border;
    hudEl.style.opacity = String(opacity);
    if (posLeft !== null && posTop !== null) {
      hudEl.style.right = 'auto';
      hudEl.style.left = Math.max(4, Math.min(window.innerWidth - 120, posLeft)) + 'px';
      hudEl.style.top = Math.max(4, Math.min(window.innerHeight - 46, posTop)) + 'px';
    } else if (dock === 'left') {
      hudEl.style.right = 'auto';
      hudEl.style.left = '14px';
    } else {
      hudEl.style.left = 'auto';
      hudEl.style.right = '14px';
    }

    if (ui) {
      if (ui.hdr) {
        ui.hdr.style.background = pal.hdrBg;
        ui.hdr.style.color = pal.hdrText;
      }
      if (ui.quickBar) {
        ui.quickBar.style.background = pal.barBg;
        ui.quickBar.style.borderBottomColor = pal.subBorder;
      }
      if (ui.tabBar) {
        ui.tabBar.style.background = pal.cardBg;
        ui.tabBar.style.borderBottomColor = pal.subBorder;
      }
      if (ui.card) {
        ui.card.style.background = pal.cardBg;
        ui.card.style.borderColor = pal.cardBorder;
      }
      if (ui.vehText) ui.vehText.style.color = (theme === 'dark' || theme === 'high') ? pal.text : '#0f172a';
      if (ui.soTitle) ui.soTitle.style.color = pal.text;
      if (ui.partyTitle) ui.partyTitle.style.color = pal.muted;
      if (ui.lineBox) {
        ui.lineBox.style.background = pal.subBg;
        ui.lineBox.style.borderColor = pal.subBorder;
        ui.lineBox.style.maxHeight = density === 'compact' ? '88px' : density === 'comfort' ? '146px' : '118px';
      }
      if (ui.reportBox) {
        ui.reportBox.style.background = pal.subBg;
        ui.reportBox.style.borderColor = pal.subBorder;
        ui.reportBox.style.color = pal.text;
      }
      if (ui.hotkeyFooter) {
        ui.hotkeyFooter.style.color = pal.muted;
      }
      if (ui.body) {
        ui.body.style.display = collapsed ? 'none' : 'flex';
        ui.body.style.padding = density === 'compact' ? '5px 7px 7px' : density === 'comfort' ? '10px 12px 12px' : '8px 10px 9px';
        ui.body.style.gap = density === 'compact' ? '4px' : density === 'comfort' ? '8px' : '6px';
      }
      if (ui.contentWrap) {
        ui.contentWrap.style.gap = density === 'compact' ? '4px' : density === 'comfort' ? '8px' : '6px';
      }
      if (ui.miniBar) {
        ui.miniBar.style.display = collapsed ? 'flex' : 'none';
        ui.miniBar.style.background = pal.subBg;
        ui.miniBar.style.color = pal.text;
        ui.miniBar.style.borderTopColor = pal.subBorder;
      }
      if (ui.collapseBtn) {
        ui.collapseBtn.textContent = collapsed ? '+' : '—';
        ui.collapseBtn.title = collapsed ? 'Expand Workstation Panel' : 'Collapse to Compact Bar';
      }
      if (ui.designBox) {
        ui.designBox.style.display = (!collapsed && designDrawerOpen) ? 'flex' : 'none';
        ui.designBox.style.background = pal.barBg;
        ui.designBox.style.borderColor = pal.subBorder;
        ui.designBox.style.color = pal.text;
      }
      if (ui.designBtn) {
        ui.designBtn.style.background = designDrawerOpen ? pal.accent : pal.btnOffBg;
        ui.designBtn.style.color = designDrawerOpen ? pal.accentText : pal.btnOffText;
      }
      if (ui.calBar) {
        ui.calBar.style.display = showCal ? 'flex' : 'none';
      }
      if (ui.calToggleBtn) {
        ui.calToggleBtn.textContent = showCal ? 'Calibration & Pick Tools ▲' : 'Calibration & Pick Tools ▼';
      }
      if (ui.themeBtns) {
        Object.keys(ui.themeBtns).forEach((k) => {
          const b = ui.themeBtns[k];
          const act = k === theme;
          b.style.background = act ? pal.accent : (theme === 'dark' || theme === 'high' ? '#1e293b' : '#ffffff');
          b.style.color = act ? pal.accentText : pal.text;
          b.style.borderColor = act ? pal.border : pal.subBorder;
        });
      }
      if (ui.densityBtns) {
        Object.keys(ui.densityBtns).forEach((k) => {
          const b = ui.densityBtns[k];
          const act = k === density;
          b.style.background = act ? pal.accent : (theme === 'dark' || theme === 'high' ? '#1e293b' : '#ffffff');
          b.style.color = act ? pal.accentText : pal.text;
          b.style.borderColor = act ? pal.border : pal.subBorder;
        });
      }
      if (ui.opacityBtns) {
        Object.keys(ui.opacityBtns).forEach((k) => {
          const b = ui.opacityBtns[k];
          const act = Number(k) === opacity;
          b.style.background = act ? pal.accent : (theme === 'dark' || theme === 'high' ? '#1e293b' : '#ffffff');
          b.style.color = act ? pal.accentText : pal.text;
          b.style.borderColor = act ? pal.border : pal.subBorder;
        });
      }
      if (ui.dockBtns) {
        Object.keys(ui.dockBtns).forEach((k) => {
          const b = ui.dockBtns[k];
          const act = k === dock && posLeft === null;
          b.style.background = act ? pal.accent : (theme === 'dark' || theme === 'high' ? '#1e293b' : '#ffffff');
          b.style.color = act ? pal.accentText : pal.text;
          b.style.borderColor = act ? pal.border : pal.subBorder;
        });
      }
    }
  }

  function mountHudOnce() {
    if (!IS_TOP || hudEl) return;
    const oldHud = document.querySelector('[data-gd-vl01n-hud="1"]');
    if (oldHud && oldHud.parentNode) oldHud.parentNode.removeChild(oldHud);
    hudEl = el('div', 'position:fixed;top:52px;right:14px;width:356px;max-height:90vh;display:flex;flex-direction:column;z-index:2147483640;background:#f8fafc;border:1px solid #94a3b8;border-radius:6px;box-shadow:0 12px 28px rgba(15,23,42,0.22);font-family:Segoe UI,system-ui,sans-serif;font-size:11.5px;color:#0f172a;overflow:hidden;');
    hudEl.setAttribute('data-gd-vl01n-hud', '1');

    const hdr = el('div', 'background:#0f172a;color:#f8fafc;padding:6px 8px;display:flex;align-items:center;justify-content:space-between;gap:4px;cursor:move;user-select:none;flex-shrink:0;border-bottom:1px solid #1e293b;');
    hdr.appendChild(el('span', 'font-weight:700;font-size:11px;letter-spacing:0.01em;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;font-family:Consolas,Segoe UI,monospace;', 'GD · VL01N v8.17'));
    const hdrRight = el('div', 'display:flex;align-items:center;gap:3px;flex-shrink:0;');
    const hdrStopBtn = el('button', 'background:#dc2626;color:#fff;border:1px solid #ef4444;border-radius:3px;padding:2px 6px;cursor:pointer;font-size:9.5px;font-weight:800;line-height:1.15;white-space:nowrap;', '■ STOP');
    hdrStopBtn.type = 'button';
    hdrStopBtn.title = 'Turant Bot STOP karein (Esc / Alt+Shift+S)';
    hdrStopBtn.addEventListener('click', (ev) => {
      ev.stopPropagation();
      stopAutoRun('Stopped by user (Header STOP).');
      send({ type: 'REMOTE_STOP_AUTORUN', reason: 'Stopped by user (Header STOP).' });
    });
    hdrRight.appendChild(hdrStopBtn);
    const designBtn = el('button', 'background:#1e293b;color:#cbd5e1;border:1px solid #334155;border-radius:3px;padding:1px 5px;cursor:pointer;font-size:9px;font-weight:700;line-height:1.25;', 'UI');
    designBtn.type = 'button';
    designBtn.title = 'Theme, Spacing, Opacity & Dock Side';
    designBtn.addEventListener('click', (ev) => {
      ev.stopPropagation();
      designDrawerOpen = !designDrawerOpen;
      if (designDrawerOpen && currentState.hudStyle && currentState.hudStyle.collapsed) {
        currentState.hudStyle.collapsed = false;
        send({ type: 'SET_HUD_STYLE', style: currentState.hudStyle });
      }
      applyHudStyle(currentState.hudStyle);
    });
    hdrRight.appendChild(designBtn);
    const collapseBtn = el('button', 'background:#1e293b;color:#cbd5e1;border:1px solid #334155;border-radius:3px;padding:1px 6px;cursor:pointer;font-size:10px;font-weight:800;line-height:1.2;', '—');
    collapseBtn.type = 'button';
    collapseBtn.title = 'Collapse / Expand Panel';
    collapseBtn.addEventListener('click', (ev) => {
      ev.stopPropagation();
      const next = !(currentState.hudStyle && currentState.hudStyle.collapsed);
      currentState.hudStyle = Object.assign({}, currentState.hudStyle || {}, { collapsed: next });
      send({ type: 'SET_HUD_STYLE', style: currentState.hudStyle });
      applyHudStyle(currentState.hudStyle);
    });
    hdrRight.appendChild(collapseBtn);
    const sizeBtns = {};
    ['S', 'M', 'L'].forEach((k) => {
      const sb = el('button', 'background:#1e293b;color:#cbd5e1;border:1px solid #334155;border-radius:3px;padding:1px 4px;cursor:pointer;font-size:9px;font-weight:800;line-height:1.2;', k);
      sb.type = 'button';
      sb.title = 'Panel size ' + (k === 'S' ? 'Small (282px)' : k === 'M' ? 'Medium (356px)' : 'Large (452px)') + ' · ya edge drag karein';
      sb.addEventListener('click', (ev) => {
        ev.stopPropagation();
        const preset = HUD_SIZE_PRESETS[k];
        applyHudSize(preset);
        send({ type: 'SET_HUD_SIZE', size: currentState.hudSize });
      });
      sizeBtns[k] = sb;
      hdrRight.appendChild(sb);
    });
    const closeBtn = el('button', 'background:#334155;color:#fff;border:1px solid #475569;border-radius:3px;padding:1px 5px;margin-left:1px;cursor:pointer;font-weight:700;font-size:10px;line-height:1.2;', 'X');
    closeBtn.title = 'Close panel in ALL tabs (Alt+Shift+B to open here)';
    closeBtn.addEventListener('click', () => { stopAutoRun(); send({ type: 'TOGGLE_HUD', open: false, closeAll: true }); });
    hdrRight.appendChild(closeBtn);
    hdr.appendChild(hdrRight);
    enableDrag(hdr, hudEl);
    hudEl.appendChild(hdr);

    // Sticky Quick Command Toolbar
    const quickBar = el('div', 'display:grid;grid-template-columns:1.25fr 0.85fr 1fr 0.95fr;gap:4px;padding:4px 6px;background:#f1f5f9;border-bottom:1px solid #cbd5e1;flex-shrink:0;');
    const qRunBtn = makeBtn('▶ Run', '#0f766e', '#fff', () => {
      if (currentState.autoRun && currentState.autoRun.running) {
        stopAutoRun('Stopped by user.');
        send({ type: 'REMOTE_STOP_AUTORUN', reason: 'Stopped by user.' });
      } else {
        startAutoRun();
      }
    });
    qRunBtn.style.padding = '3px 4px';
    qRunBtn.style.fontSize = '9.5px';
    qRunBtn.title = 'Start / Stop Auto-Run (Alt+P)';
    const qStopSoBtn = makeBtn('⏹ @SO', '#475569', '#fff', () => {
      if (!(currentState.autoRun && currentState.autoRun.running)) {
        stopAutoRun('Stopped by user.');
        send({ type: 'REMOTE_STOP_AUTORUN', reason: 'Stopped by user.' });
        return;
      }
      stopAfterCurrentSo = !stopAfterCurrentSo;
      setStatus(stopAfterCurrentSo ? '⏹ Current SO / OBD PGI ke baad bot cleanly ruk jayega.' : '▶ Stop-After-SO cancelled — full loop chalegi.');
      syncHud();
    });
    qStopSoBtn.style.padding = '3px 3px';
    qStopSoBtn.style.fontSize = '9.5px';
    qStopSoBtn.title = 'Current SO poora hone par cleanly ruk jayega';
    const qSyncBtn = makeBtn('↻ Sync', '#0284c7', '#fff', async () => {
      setStatus('SAP Sync: GaadiDispatch queue pull ho raha hai...');
      await tryAutoPullQueue(true);
    });
    qSyncBtn.style.padding = '3px 3px';
    qSyncBtn.style.fontSize = '9.5px';
    qSyncBtn.title = 'App se fresh Demand/Queue Sync karein (Alt+S)';
    const qStockBtn = makeBtn('Stock', '#334155', '#fff', () => {
      send({ type: 'OPEN_APP_VIEW', view: 'fg_pipeline' }, (res) => {
        if (!res || !res.ok) setStatus('GaadiDispatch tab open nahi mila — pehle app tab kholein.');
        else setStatus('Opened FG Stock / Pipeline view in GaadiDispatch!');
      });
    });
    qStockBtn.style.padding = '3px 3px';
    qStockBtn.style.fontSize = '9.5px';
    qStockBtn.title = 'GaadiDispatch FG Stock / MB52 screen kholein';
    quickBar.appendChild(qRunBtn);
    quickBar.appendChild(qStopSoBtn);
    quickBar.appendChild(qSyncBtn);
    quickBar.appendChild(qStockBtn);
    hudEl.appendChild(quickBar);

    // Sticky 3-Tab Workstation Switcher (Run | Pending | Short)
    const tabBar = el('div', 'display:grid;grid-template-columns:1fr 1.15fr 1.1fr;gap:0;padding:0 6px;background:#ffffff;border-bottom:1px solid #cbd5e1;flex-shrink:0;');
    const tabRunBtn = makeBtn('Run', 'transparent', '#0f172a', () => {
      hudActiveTab = 'run';
      syncHud();
    });
    tabRunBtn.style.cssText = 'border:none;border-bottom:2px solid #0f766e;border-radius:0;padding:5px 4px;font-size:10px;font-weight:700;cursor:pointer;background:transparent;color:#0f172a;';
    const tabPendBtn = makeBtn('Pending (0)', 'transparent', '#475569', () => {
      hudActiveTab = 'pending';
      if (ui) ui.lastPendingUiSig = '';
      syncHud();
    });
    tabPendBtn.style.cssText = 'border:none;border-bottom:2px solid transparent;border-radius:0;padding:5px 4px;font-size:10px;font-weight:700;cursor:pointer;background:transparent;color:#475569;';
    const tabShortBtn = makeBtn('Short (0)', 'transparent', '#475569', () => {
      hudActiveTab = 'short';
      if (ui) ui.lastShortUiSig = '';
      syncHud();
    });
    tabShortBtn.style.cssText = 'border:none;border-bottom:2px solid transparent;border-radius:0;padding:5px 4px;font-size:10px;font-weight:700;cursor:pointer;background:transparent;color:#475569;';
    tabBar.appendChild(tabRunBtn);
    tabBar.appendChild(tabPendBtn);
    tabBar.appendChild(tabShortBtn);
    hudEl.appendChild(tabBar);

    // Inline Sticky Short-OBD / ATP Variance Alert Banner
    const varAlertBanner = el('div', 'display:none;align-items:center;justify-content:space-between;gap:5px;padding:4px 7px;background:#fef2f2;border-bottom:1px solid #ef4444;color:#991b1b;flex-shrink:0;');
    const varAlertMsg = el('span', 'flex:1;min-width:0;font-size:9.5px;font-weight:700;line-height:1.25;', '');
    const varAlertBtns = el('div', 'display:flex;align-items:center;gap:3px;flex-shrink:0;');
    const varViewBtn = makeBtn('View Table', '#dc2626', '#fff', () => {
      hudActiveTab = 'short';
      lastVarianceAlert = null;
      if (ui) ui.lastShortUiSig = '';
      syncHud();
    });
    varViewBtn.style.padding = '2px 5px';
    varViewBtn.style.fontSize = '8.5px';
    const varDismissBtn = makeBtn('✓ Ack', '#fee2e2', '#991b1b', () => {
      lastVarianceAlert = null;
      currentState.varianceLog = (Array.isArray(currentState.varianceLog) ? currentState.varianceLog : []).map((x) => x ? Object.assign({}, x, { ack: true }) : x);
      send({ type: 'ACK_VARIANCE_ENTRY', key: '' });
      if (ui) ui.lastShortUiSig = '';
      syncHud();
    });
    varDismissBtn.style.padding = '2px 5px';
    varDismissBtn.style.fontSize = '8.5px';
    varAlertBtns.appendChild(varViewBtn);
    varAlertBtns.appendChild(varDismissBtn);
    varAlertBanner.appendChild(varAlertMsg);
    varAlertBanner.appendChild(varAlertBtns);
    hudEl.appendChild(varAlertBanner);

    const miniBar = el('div', 'display:none;align-items:center;justify-content:space-between;gap:6px;padding:5px 8px;border-top:1px solid #cbd5e1;flex-shrink:0;');
    const miniText = el('span', 'font-size:10px;font-weight:700;font-family:Consolas,Segoe UI,monospace;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;flex:1;', 'Ready');
    const miniPlayBtn = makeBtn('▶ Run', '#0f766e', '#fff', () => {
      if (currentState.autoRun && currentState.autoRun.running) {
        stopAutoRun('Stopped from Mini-Pill.');
        send({ type: 'REMOTE_STOP_AUTORUN', reason: 'Stopped from Mini-Pill.' });
      } else {
        startAutoRun();
      }
    });
    miniPlayBtn.style.padding = '3px 8px';
    miniPlayBtn.style.fontSize = '10px';
    miniPlayBtn.style.flexShrink = '0';
    miniBar.appendChild(miniText);
    miniBar.appendChild(miniPlayBtn);
    hudEl.appendChild(miniBar);

    const designBox = el('div', 'display:none;flex-direction:column;gap:4px;padding:6px 9px;border-bottom:1px solid #cbd5e1;background:#f8fafc;flex-shrink:0;');
    const themeBtns = {};
    const tRow = el('div', 'display:flex;align-items:center;gap:3px;');
    tRow.appendChild(el('span', 'font-size:9px;font-weight:800;min-width:44px;', 'Theme:'));
    [
      { id: 'light', label: 'Light' },
      { id: 'dark', label: 'Dark' },
      { id: 'fiori', label: 'Fiori' },
      { id: 'high', label: 'Contrast' },
    ].forEach((t) => {
      const tb = makeBtn(t.label, '#fff', '#0f172a', () => {
        currentState.hudStyle = Object.assign({}, currentState.hudStyle || {}, { theme: t.id });
        send({ type: 'SET_HUD_STYLE', style: currentState.hudStyle });
        applyHudStyle(currentState.hudStyle);
      });
      tb.style.flex = '1';
      tb.style.padding = '2px 4px';
      tb.style.fontSize = '9px';
      themeBtns[t.id] = tb;
      tRow.appendChild(tb);
    });
    designBox.appendChild(tRow);

    const dRow = el('div', 'display:flex;align-items:center;gap:3px;');
    dRow.appendChild(el('span', 'font-size:9px;font-weight:800;min-width:44px;', 'Spacing:'));
    const densityBtns = {};
    [
      { id: 'compact', label: 'Compact' },
      { id: 'normal', label: 'Normal' },
      { id: 'comfort', label: 'Comfort' },
    ].forEach((d) => {
      const db = makeBtn(d.label, '#fff', '#0f172a', () => {
        currentState.hudStyle = Object.assign({}, currentState.hudStyle || {}, { density: d.id });
        send({ type: 'SET_HUD_STYLE', style: currentState.hudStyle });
        applyHudStyle(currentState.hudStyle);
      });
      db.style.flex = '1';
      db.style.padding = '2px 4px';
      db.style.fontSize = '9px';
      densityBtns[d.id] = db;
      dRow.appendChild(db);
    });
    designBox.appendChild(dRow);

    const oRow = el('div', 'display:flex;align-items:center;gap:3px;');
    oRow.appendChild(el('span', 'font-size:9px;font-weight:800;min-width:44px;', 'Opacity:'));
    const opacityBtns = {};
    [
      { v: 1, label: '100%' },
      { v: 0.92, label: '92%' },
      { v: 0.82, label: '82%' },
    ].forEach((o) => {
      const ob = makeBtn(o.label, '#fff', '#0f172a', () => {
        currentState.hudStyle = Object.assign({}, currentState.hudStyle || {}, { opacity: o.v });
        send({ type: 'SET_HUD_STYLE', style: currentState.hudStyle });
        applyHudStyle(currentState.hudStyle);
      });
      ob.style.flex = '1';
      ob.style.padding = '2px 4px';
      ob.style.fontSize = '9px';
      opacityBtns[String(o.v)] = ob;
      oRow.appendChild(ob);
    });
    const dockBtns = {};
    [
      { id: 'left', label: '◀ L' },
      { id: 'right', label: 'R ▶' },
    ].forEach((dk) => {
      const dkb = makeBtn(dk.label, '#fff', '#0f172a', () => {
        currentState.hudStyle = Object.assign({}, currentState.hudStyle || {}, { dock: dk.id, posLeft: null, posTop: null });
        hudEl.style.top = '52px';
        send({ type: 'SET_HUD_STYLE', style: currentState.hudStyle });
        applyHudStyle(currentState.hudStyle);
      });
      dkb.style.padding = '2px 6px';
      dkb.style.fontSize = '9px';
      dockBtns[dk.id] = dkb;
      oRow.appendChild(dkb);
    });
    designBox.appendChild(oRow);
    hudEl.appendChild(designBox);

    const body = el('div', 'padding:8px 10px 10px;display:flex;flex-direction:column;gap:6px;overflow-y:auto;flex:1 1 auto;min-height:0;');

    const emptyMsg = el('div', 'color:#475569;padding:8px 0;font-weight:600;text-align:center;', 'Queue empty. App se pending / aaj ka demand pull karein:');
    const loadClipEmpty = makeBtn('Load Pending / App Queue', '#0f766e', '#fff', async () => {
      await tryAutoPullQueue(true);
    });
    emptyMsg.appendChild(document.createElement('br'));
    loadClipEmpty.style.marginTop = '6px';
    emptyMsg.appendChild(loadClipEmpty);
    body.appendChild(emptyMsg);

    const contentWrap = el('div', 'display:flex;flex-direction:column;gap:6px;');

    let activeDateFilter = 'ALL';
    const dateFilterWrap = el('div', 'display:none;align-items:center;gap:3px;');
    dateFilterWrap.appendChild(el('span', 'font-size:9.5px;font-weight:800;color:#1e3a8a;white-space:nowrap;', 'Date:'));
    const dateSelect = document.createElement('select');
    dateSelect.style.cssText = 'flex:1;min-width:0;font-size:10px;font-weight:700;border:1px solid #93c5fd;border-radius:5px;background:#fff;color:#0f172a;padding:2px 4px;';
    dateSelect.addEventListener('change', () => {
      activeDateFilter = dateSelect.value || 'ALL';
      const trucksNow = (currentState.queue && Array.isArray(currentState.queue.trucks)) ? currentState.queue.trucks : [];
      if (activeDateFilter !== 'ALL') {
        const idx = trucksNow.findIndex((tr) => String(tr.dateIso || '') === activeDateFilter);
        if (idx >= 0) {
          currentState.cursor = { truckIdx: idx, orderIdx: 0 };
          send({ type: 'SET_CURSOR', cursor: currentState.cursor });
        }
      }
      if (ui) ui.lastDemandSelSig = '';
      setStatus(activeDateFilter === 'ALL' ? 'Showing all dates in queue.' : ('Filtered queue to Date: ' + activeDateFilter));
      syncHud();
    });
    dateFilterWrap.appendChild(dateSelect);
    contentWrap.appendChild(dateFilterWrap);

    const demandSelWrap = el('div', 'display:none;align-items:center;gap:3px;');
    demandSelWrap.appendChild(el('span', 'font-size:9.5px;font-weight:800;color:#1e3a8a;white-space:nowrap;', 'Demand:'));
    const demandSelect = document.createElement('select');
    demandSelect.style.cssText = 'flex:1;min-width:0;font-size:10.5px;font-weight:700;border:1px solid #93c5fd;border-radius:5px;background:#fff;color:#0f172a;padding:3px 4px;';
    demandSelect.addEventListener('change', () => {
      const ti = Number(demandSelect.value);
      if (Number.isNaN(ti) || !currentState.queue || !currentState.queue.trucks[ti]) return;
      const tr = currentState.queue.trucks[ti];
      let targetOi = 0;
      for (let oi = 0; oi < (tr.orders || []).length; oi++) {
        if (!isJobFullyDoneInLedger({ ti, oi, truck: tr, order: tr.orders[oi] })) {
          targetOi = oi;
          break;
        }
      }
      lastVerifiedPlan = null;
      lastLineReport = [];
      lastStopWasStock = false;
      activeSoLinesKey = '';
      lastCapturedObd = '';
      currentState.cursor = { truckIdx: ti, orderIdx: targetOi };
      setStatus('Loaded Demand ' + tr.demandId + ' (' + tr.vehicleNo + ')');
      syncHud();
      send({ type: 'SET_CURSOR', cursor: currentState.cursor });
    });
    const syncAppBtn = makeBtn('Sync', '#e0f2fe', '#0369a1', async () => {
      await tryAutoPullQueue(true);
    });
    syncAppBtn.title = 'App se fresh pending / changed material demands pull karein';
    syncAppBtn.style.padding = '2px 5px';
    syncAppBtn.style.fontSize = '9px';
    const reObdDemandBtn = makeBtn('Re-OBD', '#fef3c7', '#92400e', () => {
      const job = getActiveJob();
      if (!job || !job.truck) return;
      const wantD = String(job.truck.demandId || '').trim().toUpperCase();
      manualReObdDemands[wantD] = true;
      const nextLedger = Object.assign({}, currentState.skuLedger || {});
      Object.keys(nextLedger).forEach((k) => {
        if (nextLedger[k] && String(nextLedger[k].demandId || '').trim().toUpperCase() === wantD) {
          delete nextLedger[k];
        }
      });
      currentState.skuLedger = nextLedger;
      lastVerifiedPlan = null;
      lineSelections = {};
      lineSelectionSigs = {};
      activeSoLinesKey = '';
      if (ui) ui.lastDemandSelSig = '';
      send({
        type: 'CLEAR_SKU_LEDGER_FOR_DEMAND',
        demandId: wantD,
        vehicleNo: job.truck.vehicleNo || '',
        activateReObd: true,
        forceOverrideArchive: true,
        reason: 'Manual Re-OBD from HUD',
      });
      setStatus('Re-OBD ACTIVE (' + wantD + ')! Done lock hata — ab is gadi ka fresh OBD dubara punch kar sakte hain.');
      syncHud();
    });
    reObdDemandBtn.title = 'Cancelled/Updated OBD ke liye Done-Line lock reset karein (Re-OBD)';
    reObdDemandBtn.style.padding = '2px 5px';
    reObdDemandBtn.style.fontSize = '9px';

    const markDemandDoneBtn = makeBtn('✓ Done', '#dcfce7', '#166534', () => {
      const job = getActiveJob();
      if (!job || !job.truck) return;
      markDemandDoneBotOnly(job.truck.demandId, job.truck.vehicleNo || '', job.truck);
    });
    markDemandDoneBtn.title = 'Sirf BOT ke liye is gadi ka pending COMPLETE mark karein (manual bill ho chuka ho to — App data nahi badlega)';
    markDemandDoneBtn.style.padding = '2px 5px';
    markDemandDoneBtn.style.fontSize = '9px';

    demandSelWrap.appendChild(demandSelect);
    demandSelWrap.appendChild(syncAppBtn);
    demandSelWrap.appendChild(reObdDemandBtn);
    demandSelWrap.appendChild(markDemandDoneBtn);
    contentWrap.appendChild(demandSelWrap);

    const multiDemandBar = el('div', 'display:flex;align-items:center;justify-content:space-between;gap:4px;margin-top:-2px;');
    const multiDemandToggleBtn = makeBtn('☑ Multi-Demand Run', '#eff6ff', '#1e40af', () => {
      multiDemandOpen = !multiDemandOpen;
      if (ui) ui.lastMultiDemandSig = '';
      syncHud();
    });
    multiDemandToggleBtn.style.padding = '2px 6px';
    multiDemandToggleBtn.style.fontSize = '9.5px';
    multiDemandToggleBtn.style.border = '1px solid #93c5fd';
    multiDemandToggleBtn.title = 'Multiple pending trucks checkbox se select karke sirf unko ek saath run karein';
    const multiDemandRunQuickBtn = makeBtn('▶ Run Selected (0)', '#047857', '#fff', async () => {
      const q = currentState.queue;
      const pickedIds = Object.keys(selectedDemandIds).filter((k) => selectedDemandIds[k]);
      if (!q || !Array.isArray(q.trucks) || pickedIds.length === 0) {
        setStatus('Pehle kam se kam 1 demand checkbox select karein.');
        return;
      }
      let firstSlot = null;
      for (let ti = 0; ti < q.trucks.length; ti++) {
        const tr = q.trucks[ti];
        const did = String((tr && tr.demandId) || '').trim().toUpperCase();
        if (did && pickedIds.indexOf(did) !== -1 && Array.isArray(tr.orders) && tr.orders.length > 0) {
          firstSlot = { truckIdx: ti, orderIdx: 0 };
          break;
        }
      }
      if (!firstSlot) {
        setStatus('Selected demand(s) active queue me nahi mile.');
        return;
      }
      multiDemandOpen = false;
      await advanceCursorSynced(firstSlot);
      void startAutoRun({ onlyDemandIds: pickedIds });
    });
    multiDemandRunQuickBtn.style.display = 'none';
    multiDemandRunQuickBtn.style.padding = '2px 6px';
    multiDemandRunQuickBtn.style.fontSize = '9.5px';
    multiDemandBar.appendChild(multiDemandToggleBtn);
    multiDemandBar.appendChild(multiDemandRunQuickBtn);
    contentWrap.appendChild(multiDemandBar);

    const multiDemandBox = el('div', 'display:none;flex-direction:column;gap:4px;padding:5px 6px;border:1.5px solid #60a5fa;background:#eff6ff;border-radius:6px;');
    const multiDemandActions = el('div', 'display:flex;align-items:center;justify-content:space-between;gap:4px;');
    const multiDemandBtnsLeft = el('div', 'display:flex;align-items:center;gap:3px;');
    const mdAllPendBtn = makeBtn('All Pending', '#dbeafe', '#1e40af', () => {
      const q = currentState.queue;
      if (!q || !Array.isArray(q.trucks)) return;
      const df = activeDateFilter || 'ALL';
      q.trucks.forEach((tr, ti) => {
        if (df !== 'ALL' && String(tr.dateIso || '') !== df) return;
        const ords = Array.isArray(tr.orders) ? tr.orders : [];
        const allDone = ords.length > 0 && ords.every((o, oi) => isJobFullyDoneInLedger({ ti, oi, truck: tr, order: o }));
        const did = String(tr.demandId || '').trim().toUpperCase();
        if (did && !allDone) selectedDemandIds[did] = true;
      });
      if (ui) ui.lastMultiDemandSig = '';
      syncHud();
    });
    mdAllPendBtn.style.padding = '1px 5px';
    mdAllPendBtn.style.fontSize = '9px';
    const mdClearBtn = makeBtn('Clear', '#fff', '#475569', () => {
      selectedDemandIds = {};
      if (ui) ui.lastMultiDemandSig = '';
      syncHud();
    });
    mdClearBtn.style.padding = '1px 5px';
    mdClearBtn.style.fontSize = '9px';
    multiDemandBtnsLeft.appendChild(mdAllPendBtn);
    multiDemandBtnsLeft.appendChild(mdClearBtn);
    multiDemandActions.appendChild(el('span', 'font-size:9px;font-weight:800;color:#1e3a8a;', 'Select Trucks to Run:'));
    multiDemandActions.appendChild(multiDemandBtnsLeft);
    const multiDemandList = el('div', 'max-height:110px;overflow-y:auto;display:flex;flex-direction:column;gap:2px;');
    multiDemandBox.appendChild(multiDemandActions);
    multiDemandBox.appendChild(multiDemandList);
    contentWrap.appendChild(multiDemandBox);

    const actionBannerWrap = el('div', 'display:none;flex-direction:column;gap:4px;');
    const reObdBanner = el('div', 'display:none;align-items:center;justify-content:space-between;gap:5px;padding:4px 6px;border-radius:5px;border:1.5px solid #f59e0b;background:#fef3c7;color:#78350f;');
    const reObdMsg = el('span', 'flex:1;min-width:0;font-size:9.5px;font-weight:800;line-height:1.25;', '');
    const reObdBannerBtns = el('div', 'display:flex;align-items:center;gap:3px;flex-shrink:0;');
    const reObdRunNowBtn = makeBtn('⚡ Auto Re-OBD', '#b45309', '#fff', async () => {
      const job = getActiveJob();
      const allRe = Object.keys(currentState.reObdDemands || {});
      const targetDid = (job && job.truck && currentState.reObdDemands && currentState.reObdDemands[String(job.truck.demandId || '').trim().toUpperCase()])
        ? String(job.truck.demandId || '').trim().toUpperCase()
        : (allRe[0] || '');
      if (!targetDid) return;
      const sig = (currentState.reObdDemands || {})[targetDid] || {};
      const ok = await jumpToDemandSignalOrder(targetDid, sig.salesOrder || '');
      send({ type: 'DISMISS_DEMAND_SIGNAL', signalType: 'REOBD_ACTIVE', demandId: targetDid });
      if (currentState.reObdDemands) delete currentState.reObdDemands[targetDid];
      if (ok) void startAutoRun();
    });
    reObdRunNowBtn.style.padding = '2px 6px';
    reObdRunNowBtn.style.fontSize = '9px';
    const reObdDismissBtn = makeBtn('✕', '#fde68a', '#78350f', () => {
      const job = getActiveJob();
      const allRe = Object.keys(currentState.reObdDemands || {});
      const targetDid = (job && job.truck && currentState.reObdDemands && currentState.reObdDemands[String(job.truck.demandId || '').trim().toUpperCase()])
        ? String(job.truck.demandId || '').trim().toUpperCase()
        : (allRe[0] || '');
      if (!targetDid) return;
      if (currentState.reObdDemands) delete currentState.reObdDemands[targetDid];
      send({ type: 'DISMISS_DEMAND_SIGNAL', signalType: 'REOBD_ACTIVE', demandId: targetDid });
      syncHud();
    });
    reObdDismissBtn.style.padding = '2px 5px';
    reObdDismissBtn.style.fontSize = '9px';
    reObdBannerBtns.appendChild(reObdRunNowBtn);
    reObdBannerBtns.appendChild(reObdDismissBtn);
    reObdBanner.appendChild(reObdMsg);
    reObdBanner.appendChild(reObdBannerBtns);

    const newOrderBanner = el('div', 'display:none;align-items:center;justify-content:space-between;gap:5px;padding:4px 6px;border-radius:5px;border:1.5px solid #0284c7;background:#e0f2fe;color:#075985;');
    const newOrderMsg = el('span', 'flex:1;min-width:0;font-size:9.5px;font-weight:800;line-height:1.25;', '');
    const newOrderBannerBtns = el('div', 'display:flex;align-items:center;gap:3px;flex-shrink:0;');
    const newOrderRunBtn = makeBtn('▶ Create New OBD', '#0369a1', '#fff', async () => {
      const job = getActiveJob();
      const allNew = Object.keys(currentState.newOrderAlerts || {});
      const targetDid = (job && job.truck && currentState.newOrderAlerts && currentState.newOrderAlerts[String(job.truck.demandId || '').trim().toUpperCase()])
        ? String(job.truck.demandId || '').trim().toUpperCase()
        : (allNew[0] || '');
      if (!targetDid) return;
      const sig = (currentState.newOrderAlerts || {})[targetDid] || {};
      currentState.ignoreDoneSku = true;
      send({ type: 'SET_IGNORE_DONE_SKU', enabled: true });
      const ok = await jumpToDemandSignalOrder(targetDid, sig.salesOrder || '');
      send({ type: 'DISMISS_DEMAND_SIGNAL', signalType: 'NEW_ORDER_ADDED', demandId: targetDid });
      if (currentState.newOrderAlerts) delete currentState.newOrderAlerts[targetDid];
      if (ok) void startAutoRun();
    });
    newOrderRunBtn.style.padding = '2px 6px';
    newOrderRunBtn.style.fontSize = '9px';
    const newOrderDismissBtn = makeBtn('✕', '#bae6fd', '#075985', () => {
      const job = getActiveJob();
      const allNew = Object.keys(currentState.newOrderAlerts || {});
      const targetDid = (job && job.truck && currentState.newOrderAlerts && currentState.newOrderAlerts[String(job.truck.demandId || '').trim().toUpperCase()])
        ? String(job.truck.demandId || '').trim().toUpperCase()
        : (allNew[0] || '');
      if (!targetDid) return;
      if (currentState.newOrderAlerts) delete currentState.newOrderAlerts[targetDid];
      send({ type: 'DISMISS_DEMAND_SIGNAL', signalType: 'NEW_ORDER_ADDED', demandId: targetDid });
      syncHud();
    });
    newOrderDismissBtn.style.padding = '2px 5px';
    newOrderDismissBtn.style.fontSize = '9px';
    newOrderBannerBtns.appendChild(newOrderRunBtn);
    newOrderBannerBtns.appendChild(newOrderDismissBtn);
    newOrderBanner.appendChild(newOrderMsg);
    newOrderBanner.appendChild(newOrderBannerBtns);

    actionBannerWrap.appendChild(reObdBanner);
    actionBannerWrap.appendChild(newOrderBanner);
    contentWrap.appendChild(actionBannerWrap);

    const card = el('div', 'background:#ffffff;border:1px solid #cbd5e1;border-radius:5px;padding:7px 8px;');
    const vehTitle = el('div', 'font-weight:700;color:#0f172a;font-size:11.5px;display:flex;align-items:center;justify-content:space-between;gap:4px;', '');
    const vehText = el('span', 'font-family:Consolas,Segoe UI,monospace;', '');
    const badgeWrap = el('span', 'display:inline-flex;align-items:center;gap:3px;shrink:0;');
    const dcBadge = el('span', 'display:none;font-size:9px;font-weight:800;padding:1px 5px;border-radius:3px;border:1px solid transparent;font-family:Consolas,monospace;', '');
    const dupBadge = el('span', 'display:none;font-size:9px;font-weight:800;padding:1px 5px;border-radius:3px;background:#ecfdf5;color:#065f46;border:1px solid #10b981;font-family:Consolas,monospace;', '');
    const splitBadge = el('span', 'display:none;font-size:9px;font-weight:800;padding:1px 5px;border-radius:3px;background:#fffbeb;color:#92400e;border:1px solid #f59e0b;font-family:Consolas,monospace;', '');
    badgeWrap.appendChild(dupBadge);
    badgeWrap.appendChild(dcBadge);
    badgeWrap.appendChild(splitBadge);
    vehTitle.appendChild(vehText);
    vehTitle.appendChild(badgeWrap);
    const soTitle = el('div', 'font-weight:700;color:#0f172a;margin-top:2px;font-family:Consolas,Segoe UI,monospace;', '');
    const partyTitle = el('div', 'font-size:10px;color:#475569;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;', '');
    const soMeta = el('div', 'font-size:10px;margin-top:2px;font-weight:700;', '');
    const progWrap = el('div', 'display:none;flex-direction:column;gap:2px;margin-top:4px;');
    const progText = el('div', 'font-size:9.5px;font-weight:700;color:#1e40af;display:flex;justify-content:space-between;font-family:Consolas,monospace;', '');
    const progTrack = el('div', 'height:4px;background:#e2e8f0;border-radius:2px;overflow:hidden;');
    const progFill = el('div', 'height:100%;width:0%;background:#0f766e;transition:width 0.25s ease;');
    progTrack.appendChild(progFill);
    progWrap.appendChild(progText);
    progWrap.appendChild(progTrack);
    const tallyRow = el('div', 'display:none;align-items:center;justify-content:space-between;gap:6px;margin-top:3px;font-size:9.5px;font-weight:800;font-family:Consolas,monospace;');
    const tallyBadge = el('span', 'padding:1px 5px;border-radius:3px;border:1px solid transparent;', '');
    const tallyOrdersLbl = el('span', 'opacity:0.85;', '');
    tallyRow.appendChild(tallyBadge);
    tallyRow.appendChild(tallyOrdersLbl);
    card.appendChild(vehTitle);
    card.appendChild(soTitle);
    card.appendChild(partyTitle);
    card.appendChild(soMeta);
    const splitChipsWrap = el('div', 'display:none;flex-wrap:wrap;gap:3px;margin-top:4px;');
    const pipeBar = el('div', 'display:grid;grid-template-columns:repeat(4,1fr);gap:3px;margin-top:5px;');
    const pipePills = {};
    [
      { id: 's1', label: '1.SO' },
      { id: 's2', label: '2.Pick' },
      { id: 's3', label: '3.Hdr' },
      { id: 's4', label: '4.PGI' },
    ].forEach((st) => {
      const pp = el('span', 'text-align:center;font-size:8.5px;font-weight:800;font-family:Consolas,monospace;padding:2px 2px;border-radius:3px;background:#f1f5f9;color:#475569;border:1px solid #cbd5e1;white-space:nowrap;', st.label);
      pipePills[st.id] = pp;
      pipeBar.appendChild(pp);
    });
    card.appendChild(pipeBar);
    card.appendChild(progWrap);
    card.appendChild(tallyRow);
    card.appendChild(splitChipsWrap);
    contentWrap.appendChild(card);

    // Multi-OBD Split Planner (Auto Nestle DC 10 Rule + Optional Manual 2-4 Override)
    const dc10Box = el('div', 'display:none;background:#fffbeb;border:1px solid #f59e0b;border-radius:6px;padding:5px 8px;flex-direction:column;gap:4px;');
    dc10Box.appendChild(el('div', 'font-size:10px;font-weight:800;color:#92400e;', 'OBD Split Planner (Default 1 OBD · Optional 2-4):'));
    const dc10CntRow = el('div', 'display:flex;align-items:center;gap:4px;');
    const dc10Btns = [];
    for (let n = 1; n <= 4; n++) {
      const nb = makeBtn(n === 1 ? '1 (Auto)' : String(n), '#fff', '#92400e', () => {
        const job = getActiveJob();
        if (!job) return;
        const jk = getJobKey(job);
        if (n === 1) {
          delete dc10Draft[jk];
          if (job.order.splitConfirmed === false) {
            job.order.splitConfirmed = true;
          }
          activeSoLinesKey = '';
          syncHud();
          return;
        }
        const cur = dc10Draft[jk] || { count: n, assign: {}, qtySplits: [] };
        cur.count = n;
        if (job.order.lines && job.order.lines.length === 1) {
          const totalQ = Number(job.order.lines[0].qty || 0);
          const parts = [];
          const base = Math.floor(totalQ / n);
          let rem = Math.round((totalQ - base * n) * 1000) / 1000;
          for (let k = 0; k < n; k++) {
            const add = rem >= 1 ? 1 : (k === n - 1 ? rem : 0);
            parts.push(Math.round((base + add) * 1000) / 1000);
            rem = Math.round((rem - add) * 1000) / 1000;
          }
          cur.qtySplits = parts;
        } else {
          cur.assign = buildSmartSoloPlusRestAssign(job.order.lines || [], n);
        }
        dc10Draft[jk] = cur;
        activeSoLinesKey = '';
        syncHud();
      });
      nb.style.flex = n === 1 ? '1.5' : '1';
      nb.style.padding = '3px 0';
      nb.style.fontSize = '10px';
      dc10Btns.push(nb);
      dc10CntRow.appendChild(nb);
    }
    dc10Box.appendChild(dc10CntRow);
    const dc10PresetBtn = makeBtn('⚡ Apply DC 10 Rule (Solo + Rest 1 OBD)', '#4338ca', '#fff', () => {
      const job = getActiveJob();
      if (!job || !job.order || !Array.isArray(job.order.lines) || job.order.lines.length < 2) return;
      const autoRes = autoApplyNestleDc10RuleOnJob(job);
      if (autoRes.applied) {
        setStatus('Nestle DC 10 Rule applied: ' + autoRes.summary + ' (' + autoRes.splitTotal + ' OBDs).');
        syncHud();
        return;
      }
      if (job.order.lines.length >= 3) {
        const jk = getJobKey(job);
        dc10Draft[jk] = { count: 3, assign: buildSmartSoloPlusRestAssign(job.order.lines, 3), qtySplits: [] };
        activeSoLinesKey = '';
        syncHud();
      }
    });
    dc10PresetBtn.style.display = 'none';
    dc10PresetBtn.style.padding = '3px 6px';
    dc10PresetBtn.style.fontSize = '9.5px';
    dc10Box.appendChild(dc10PresetBtn);
    const dc10QtyRow = el('div', 'display:none;flex-wrap:wrap;gap:4px;align-items:center;');
    dc10Box.appendChild(dc10QtyRow);
    const dc10Hint = el('div', 'font-size:9.5px;color:#78350f;', '');
    dc10Box.appendChild(dc10Hint);
    const dc10ApplyBtn = makeBtn('Confirm & Apply OBD Split', '#b45309', '#fff', () => applyDc10DraftFromHud());
    dc10ApplyBtn.style.padding = '4px 8px';
    dc10ApplyBtn.style.fontSize = '10px';
    dc10Box.appendChild(dc10ApplyBtn);
    contentWrap.appendChild(dc10Box);

    const autoBtn = makeBtn('▶ RUN AUTO (Match → Split/Pick → PGI)', '#0f766e', '#fff', () => {
      if (currentState.autoRun && currentState.autoRun.running) stopAutoRun('Stopped by user.');
      else startAutoRun();
    });
    autoBtn.style.padding = '8px';
    autoBtn.style.fontSize = '11px';
    contentWrap.appendChild(autoBtn);

    const stopAfterBtn = makeBtn('⏹ Stop After Current SO', '#475569', '#fff', () => {
      if (!(currentState.autoRun && currentState.autoRun.running)) return;
      stopAfterCurrentSo = !stopAfterCurrentSo;
      setStatus(stopAfterCurrentSo
        ? '⏹ Current SO poora hone par bot cleanly ruk jayega (OBD save karke).'
        : '▶ Stop-After-SO cancelled — full queue chalegi.');
      syncHud();
    });
    stopAfterBtn.style.display = 'none';
    stopAfterBtn.style.padding = '4px 6px';
    stopAfterBtn.style.fontSize = '9.5px';
    contentWrap.appendChild(stopAfterBtn);

    // Stock-Short / ATP Policy Selector (Force OBD ATP [Default] | Skip Short | Strict Stop)
    const policyWrap = el('div', 'display:flex;flex-direction:column;gap:3px;');
    policyWrap.appendChild(el('div', 'font-size:9.5px;font-weight:700;color:#475569;', 'Stock Missing / Kam Hone Par (ATP Policy):'));
    const policyRow = el('div', 'display:grid;grid-template-columns:1.15fr 1fr 0.9fr;gap:4px;');
    const policyOpts = [
      { id: 'take_atp', label: 'Force OBD (ATP)', tip: 'SAP jo 0-stock line drop kare usko chhod kar + jitna ATP stock hai (e.g. 7/10) forcefully OBD banaye' },
      { id: 'skip_short', label: 'Skip Short', tip: 'Jiska stock kam/missing/0 hai use chhod kar sirf full lines ka OBD' },
      { id: 'strict', label: 'Strict (Stop)', tip: 'Stock kam ya SAP line missing ho to ruk jao' },
    ];
    const policyBtns = {};
    policyOpts.forEach((opt) => {
      const pb = makeBtn(opt.label, '#f8fafc', '#334155', () => {
        currentState.stockPolicy = opt.id;
        strictMatchMode = (opt.id === 'strict');
        lastStopWasStock = false;
        const job = getActiveJob();
        if (job) resetLineSelectionsForJob(job);
        send({ type: 'SET_STOCK_POLICY', stockPolicy: opt.id });
        syncHud();
      });
      pb.title = opt.tip;
      pb.style.padding = '4px 3px';
      pb.style.fontSize = '9.5px';
      policyBtns[opt.id] = pb;
      policyRow.appendChild(pb);
    });
    policyWrap.appendChild(policyRow);
    contentWrap.appendChild(policyWrap);

    const g1 = el('div', 'display:grid;grid-template-columns:1fr 1fr;gap:5px;');
    g1.appendChild(makeBtn('1. Paste SO + Enter', '#1d4ed8', '#fff', () => dispatchAction('RUN_STEP_1')));
    g1.appendChild(makeBtn('2. Match & Prep', '#059669', '#fff', () => {
      const job = getActiveJob();
      const plan = job ? (lineSelections[getJobKey(job)] || ensureLineSelectionsForJob(job)) : null;
      dispatchAction('RUN_STEP_2', { plan, stockPolicy: currentState.stockPolicy || 'take_atp' });
    }));
    g1.appendChild(makeBtn('3. Header → Veh Out', '#4338ca', '#fff', () => dispatchAction('RUN_STEP_3')));
    const step4Btn = makeBtn('4. Post Goods Issue', '#b45309', '#fff', () => dispatchAction('RUN_PGI', { saveObdOnly: Boolean(currentState.saveObdOnly) }));
    g1.appendChild(step4Btn);
    contentWrap.appendChild(g1);

    // Line-Item-Wise PGI Bar + Interactive Checklist (built per jobKey, zero blinking)
    const lineHdr = el('div', 'display:flex;align-items:center;justify-content:space-between;gap:4px;margin-top:1px;');
    lineHdr.appendChild(el('span', 'font-size:10px;font-weight:700;color:#334155;', 'Demand Line Items (Tick & Qty):'));
    const scanBtn = makeBtn('Scan SAP Lines', '#e0f2fe', '#0369a1', () => dispatchAction('SCAN_SAP_LINES'));
    scanBtn.style.padding = '2px 6px';
    scanBtn.style.fontSize = '9.5px';
    lineHdr.appendChild(scanBtn);
    contentWrap.appendChild(lineHdr);

    const lineBox = el('div', 'max-height:118px;overflow-y:auto;border:1px solid #cbd5e1;border-radius:6px;background:#f8fafc;padding:4px;display:flex;flex-direction:column;gap:3px;');
    contentWrap.appendChild(lineBox);

    const reportBox = el('div', 'display:none;max-height:58px;overflow-y:auto;border:1px solid #e2e8f0;border-radius:5px;background:#f1f5f9;padding:3px 5px;font-family:Consolas,monospace;font-size:9.5px;white-space:pre-wrap;color:#334155;');
    contentWrap.appendChild(reportBox);

    const nav = el('div', 'display:grid;grid-template-columns:1fr 1fr 1.15fr auto;gap:4px;');
    nav.appendChild(makeBtn('< Prev', '#f1f5f9', '#0f172a', () => stepOrder(-1)));
    nav.appendChild(makeBtn('Next >', '#0f172a', '#fff', () => stepOrder(1)));
    nav.appendChild(makeBtn('Skip -> Next', '#fef3c7', '#92400e', () => {
      skipCurrentOrderAndContinue('Manual skip', Boolean(currentState.autoRun && currentState.autoRun.running));
    }));
    nav.appendChild(makeBtn('Clear Q', '#fee2e2', '#991b1b', () => {
      stopAutoRun();
      lineSelections = {};
      dc10Draft = {};
      lastLineReport = [];
      activeSoLinesKey = '';
      punchedJobsThisRun = {};
      committedJobKeys = {};
      capturedObdsSeen = {};
      lastVerifiedVehJobKey = '';
      readyForNewObdCapture = false;
      send({ type: 'CLEAR_ALL' });
      setStatus('Queue cleared!');
    }));
    contentWrap.appendChild(nav);

    const skipOptRow = el('div', 'display:grid;grid-template-columns:1fr 1fr;gap:4px;');
    const skipErrToggleBtn = makeBtn('Auto-Skip Err: ON', '#047857', '#fff', () => {
      const nextVal = !(currentState.skipOnError !== false);
      currentState.skipOnError = nextVal;
      send({ type: 'SET_SKIP_ON_ERROR', enabled: nextVal });
      syncHud();
    });
    skipErrToggleBtn.style.padding = '3px 4px';
    skipErrToggleBtn.style.fontSize = '9.5px';
    const ignoreDoneToggleBtn = makeBtn('Ignore Done: ON', '#1d4ed8', '#fff', () => {
      const nextVal = !(currentState.ignoreDoneSku !== false);
      currentState.ignoreDoneSku = nextVal;
      lineSelections = {};
      activeSoLinesKey = '';
      send({ type: 'SET_IGNORE_DONE_SKU', enabled: nextVal });
      syncHud();
    });
    ignoreDoneToggleBtn.style.padding = '3px 4px';
    ignoreDoneToggleBtn.style.fontSize = '9.5px';
    skipOptRow.appendChild(skipErrToggleBtn);
    skipOptRow.appendChild(ignoreDoneToggleBtn);
    contentWrap.appendChild(skipOptRow);

    const pauseShortBtn = makeBtn('⚠ Pause on Short/ATP: OFF (Auto ATP)', '#475569', '#fff', () => {
      const nextVal = !Boolean(currentState.pauseOnShort);
      currentState.pauseOnShort = nextVal;
      send({ type: 'SET_PAUSE_ON_SHORT', enabled: nextVal });
      setStatus(nextVal
        ? '⚠ Pause on Short/ATP ON: Kam stock / ATP partial qty detect hote hi Step 2 par rukega.'
        : '▶ Pause on Short/ATP OFF: Kam qty par alert + Short table record hokar auto aage badhega.');
      syncHud();
    });
    pauseShortBtn.style.padding = '4px 6px';
    pauseShortBtn.style.fontSize = '9.5px';
    pauseShortBtn.title = 'ON par SAP me koi item kam/ATP partial ya 0-stock hote hi bot Step 2 par pause kar dega taaki aap check kar sakein';
    contentWrap.appendChild(pauseShortBtn);

    const pausePgiBtn = makeBtn('⏸ Pause @ PGI: OFF (Full Auto)', '#475569', '#fff', () => {
      const nextVal = !Boolean(currentState.pauseBeforePgi);
      const ts = Date.now();
      currentState.pauseBeforePgi = nextVal;
      currentState.pauseBeforePgiTs = ts;
      try {
        if (IS_TOP && !IS_SAP_PAGE) {
          localStorage.setItem('gd_vl01n_pause_before_pgi_mirror', JSON.stringify({ enabled: nextVal, ts }));
          window.postMessage({ source: 'GD_BOT_PAUSE_BEFORE_PGI', enabled: nextVal, ts }, '*');
        }
      } catch (e) {}
      send({ type: 'SET_PAUSE_BEFORE_PGI', enabled: nextVal, ts });
      setStatus(
        nextVal
          ? '⏸ Pause @ PGI ON (Default Saved): Bot PGI se pehle check ke liye rukega.'
          : '▶ Pause @ PGI OFF (Default Saved): Bot seedha Auto PGI complete karega.'
      );
      syncHud();
    });
    pausePgiBtn.style.padding = '4px 6px';
    pausePgiBtn.style.fontSize = '9.5px';
    pausePgiBtn.title = 'Optional Verify Mode: ON par har order Vehicle No Out ke baad PGI se theek pehle rukega taaki aap check kar sakein (App refresh ke baad bhi saved rahega)';
    contentWrap.appendChild(pausePgiBtn);

    const saveObdBtn = makeBtn('💾 OBD Save (No PGI): OFF', '#475569', '#fff', () => {
      const nextVal = !Boolean(currentState.saveObdOnly);
      const ts = Date.now();
      currentState.saveObdOnly = nextVal;
      currentState.saveObdOnlyTs = ts;
      try {
        if (IS_TOP && !IS_SAP_PAGE) {
          localStorage.setItem('gd_vl01n_save_obd_only_mirror', JSON.stringify({ enabled: nextVal, ts }));
          window.postMessage({ source: 'GD_BOT_SAVE_OBD_ONLY', enabled: nextVal, ts }, '*');
        }
      } catch (e) {}
      send({ type: 'SET_SAVE_OBD_ONLY', enabled: nextVal, ts });
      setStatus(
        nextVal
          ? '💾 OBD Save Only: ON (No PGI) — Demand + Vehicle Out ke baad SAP Save daba kar OBD number save karega.'
          : '🚚 OBD Save Only: OFF — Default Post Goods Issue (PGI) mode active.'
      );
      syncHud();
    });
    saveObdBtn.style.padding = '4px 6px';
    saveObdBtn.style.fontSize = '9.5px';
    saveObdBtn.title = 'ON par Post Goods Issue ki jagah SAP VL01N bottom Save button se OBD save hoga (bina PGI ke)';
    contentWrap.appendChild(saveObdBtn);

    const batchModeBtn = makeBtn('Batch Split: + Picking (Saved)', '#4338ca', '#fff', () => {
      const nextMode = currentState.batchSplitMode === 'button_only' ? 'with_picking_plus' : 'button_only';
      const ts = Date.now();
      currentState.batchSplitMode = nextMode;
      currentState.batchSplitModeTs = ts;
      try {
        if (IS_TOP && !IS_SAP_PAGE) {
          localStorage.setItem('gd_vl01n_batch_split_mode_v66_mirror', JSON.stringify({ mode: nextMode, ts }));
          window.postMessage({ source: 'GD_BOT_BATCH_SPLIT_MODE', mode: nextMode, ts }, '*');
        }
      } catch (e) {}
      send({ type: 'SET_BATCH_SPLIT_MODE', mode: nextMode, ts });
      setStatus(
        nextMode === 'with_picking_plus'
          ? 'Batch Mode: + Picking Flow (Default Saved) — Batch Split -> Back (< / F3) -> Picking (+) -> 9000.. Picked Qty -> Clear Upper Qty -> Close (+).'
          : 'Batch Mode: Simple · No + (Saved) — Line select -> Batch Split button only (Picking + skip).'
      );
      syncHud();
    });
    batchModeBtn.style.padding = '4px 6px';
    batchModeBtn.style.fontSize = '9.5px';
    batchModeBtn.title = 'Batch Split Mode (Default Saved): Simple = Line select -> Batch Split button only (kabhi + expand ya All items nahi). + Picking = sirf Picking tab me (+) khol kar qty set karega.';
    contentWrap.appendChild(batchModeBtn);

    const nextTruckBtn = makeBtn('🚛 Truck End: Pause (Safe)', '#475569', '#fff', () => {
      const nextVal = !Boolean(currentState.autoContinueTruck);
      currentState.autoContinueTruck = nextVal;
      send({ type: 'SET_AUTO_NEXT_TRUCK', enabled: nextVal });
      setStatus(nextVal
        ? '🚛 Auto Next Truck ON (Saved): Ek gaadi khatam hote hi agli gaadi auto chalegi!'
        : '🛑 Truck End: Pause (Safe · Default): Ek truck poora hone par verify karne ko rukega.');
      syncHud();
    });
    nextTruckBtn.style.padding = '4px 6px';
    nextTruckBtn.style.fontSize = '9.5px';
    nextTruckBtn.title = 'Multi-truck queue: Pause after each truck (Safe) ya bina ruke agli gaadi chalu karein';
    contentWrap.appendChild(nextTruckBtn);

    const speedRow = el('div', 'display:flex;align-items:center;gap:4px;');
    speedRow.appendChild(el('span', 'font-size:9px;font-weight:800;color:#475569;white-space:nowrap;', 'Sync:'));
    const speedBtns = {};
    [
      { id: 'sync', label: '🔄 SAP Realtime' },
      { id: 'slow', label: '🐢 Extra Wait' },
      { id: 'turbo', label: '⚡ Fast' },
    ].forEach((sp) => {
      const spb = makeBtn(sp.label, '#f8fafc', '#334155', () => {
        currentState.speedProfile = sp.id;
        send({ type: 'SET_SPEED_PROFILE', profile: sp.id });
        setStatus(sp.id === 'sync'
          ? 'Sync Mode: 🔄 SAP Realtime (Step-by-step SAP ke saath sync chalega)'
          : ('Sync Mode: ' + sp.label + ' (Saved + SAP Sync active)'));
        syncHud();
      });
      spb.style.flex = '1';
      spb.style.padding = '3px 4px';
      spb.style.fontSize = '9px';
      speedBtns[sp.id] = spb;
      speedRow.appendChild(spb);
    });
    contentWrap.appendChild(speedRow);

    const alertsBtn = makeBtn('🔔 Alerts: ON (Saved)', '#0f766e', '#fff', () => {
      const nextVal = !(currentState.soundAlerts !== false);
      currentState.soundAlerts = nextVal;
      send({ type: 'SET_SOUND_ALERTS', enabled: nextVal });
      if (nextVal) playBotAlertSound('pause');
      setStatus(nextVal ? '🔔 Sound + Desktop Notifications ON (Saved).' : '🔕 Sound + Desktop Notifications OFF.');
      syncHud();
    });
    alertsBtn.style.padding = '3px 6px';
    alertsBtn.style.fontSize = '9.5px';
    alertsBtn.title = 'Pause @ PGI, Truck/Queue Complete, ya Error par Sound Chime & Desktop Notification alert';
    contentWrap.appendChild(alertsBtn);

    const balWrap = el('div', 'display:none;flex-direction:column;gap:4px;border:1.5px solid #f59e0b;background:#fffbeb;border-radius:6px;padding:5px 6px;');
    const balHdr = el('div', 'display:flex;align-items:center;justify-content:space-between;gap:4px;flex-wrap:wrap;');
    const balTitle = el('span', 'font-size:9.5px;font-weight:800;color:#92400e;', 'Force-OBD Balance (0)');
    const balBtnGrp = el('div', 'display:flex;align-items:center;gap:3px;');
    const balRunAllBtn = makeBtn('⚡ Run All', '#047857', '#fff', () => {
      void startBalanceSweepRun('');
    });
    balRunAllBtn.style.padding = '2px 6px';
    balRunAllBtn.style.fontSize = '9px';
    balRunAllBtn.title = 'Ek click me sabhi gadiyon & orders ki baaki Force-OBD quantity punch karein (Done lines skipped!)';
    const balLoadBtn = makeBtn('Load Next', '#b45309', '#fff', async () => {
      const entries = getBalanceEntriesFromLedger();
      if (entries.length === 0) return;
      const curTi = currentState.cursor.truckIdx || 0;
      const curOi = currentState.cursor.orderIdx || 0;
      let slot = findNextBalanceSlot(curTi, curOi, false, '') || findNextBalanceSlot(0, 0, true, '');
      if (!slot) {
        const pulled = await tryAutoPullQueue(true);
        if (pulled) slot = findNextBalanceSlot(0, 0, true, '');
      }
      currentState.ignoreDoneSku = true;
      send({ type: 'SET_IGNORE_DONE_SKU', enabled: true });
      lineSelections = {};
      activeSoLinesKey = '';
      if (slot) {
        currentState.cursor = { truckIdx: slot.ti, orderIdx: slot.oi };
        lastCursorLocalTs = Date.now();
        send({ type: 'SET_CURSOR', cursor: currentState.cursor });
        const tr = currentState.queue.trucks[slot.ti];
        setStatus('Balance loaded (' + (tr ? tr.demandId : '') + ')! Sirf remaining qty ka OBD banega (Done locked).');
      } else {
        setStatus('App queue me matching balance SO nahi mila — App modal me "Send & Run Balance OBDs" use karein.');
      }
      syncHud();
    });
    balLoadBtn.style.padding = '2px 5px';
    balLoadBtn.style.fontSize = '9px';
    const balResetBtn = makeBtn('Reset', '#fef3c7', '#92400e', () => {
      currentState.skuLedger = {};
      manualReObdDemands = {};
      lineSelections = {};
      lineSelectionSigs = {};
      activeSoLinesKey = '';
      punchedJobsThisRun = {};
      committedJobKeys = {};
      capturedObdsSeen = {};
      if (ui) ui.lastBalUiSig = '';
      send({ type: 'CLEAR_SKU_LEDGER' });
      setStatus('Done/Balance SKU memory reset!');
      syncHud();
    });
    balResetBtn.style.padding = '2px 5px';
    balResetBtn.style.fontSize = '9px';
    balBtnGrp.appendChild(balRunAllBtn);
    balBtnGrp.appendChild(balLoadBtn);
    balBtnGrp.appendChild(balResetBtn);
    balHdr.appendChild(balTitle);
    balHdr.appendChild(balBtnGrp);
    const balList = el('div', 'max-height:112px;overflow-y:auto;display:flex;flex-direction:column;gap:4px;', '');
    balWrap.appendChild(balHdr);
    balWrap.appendChild(balList);
    contentWrap.appendChild(balWrap);

    const skippedWrap = el('div', 'display:none;flex-direction:column;gap:2px;border:1px solid #fca5a5;background:#fef2f2;border-radius:5px;padding:4px 6px;');
    const skippedHdr = el('div', 'display:flex;align-items:center;justify-content:space-between;gap:4px;');
    const skippedTitle = el('span', 'font-size:9.5px;font-weight:800;color:#991b1b;', 'Skipped (0)');
    const skippedBtns = el('div', 'display:flex;align-items:center;gap:3px;');
    const skippedCopyBtn = makeBtn('Copy', '#fff', '#991b1b', async () => {
      const arr = Array.isArray(currentState.skippedLog) ? currentState.skippedLog : [];
      if (arr.length === 0) return;
      const txt = arr.map((x) => [x.demandId || '', x.vehicleNo || '', x.salesOrder || '', x.drCode || '', x.partyName || '', x.reason || ''].join('\\t')).join('\\n');
      try {
        await navigator.clipboard.writeText(txt);
        setStatus('Copied ' + arr.length + ' skipped order(s)!');
      } catch (e) {
        setStatus('Clipboard blocked — use Shift CSV button below.');
      }
    });
    skippedCopyBtn.style.padding = '1px 5px';
    skippedCopyBtn.style.fontSize = '9px';
    const skippedRetryAllBtn = makeBtn('Retry All', '#991b1b', '#fff', async () => {
      const arr = Array.isArray(currentState.skippedLog) ? currentState.skippedLog : [];
      const q = currentState.queue;
      if (arr.length === 0 || !q || !Array.isArray(q.trucks)) return;
      let earliestSlot = null;
      const retryKeys = [];
      for (let ti = 0; ti < q.trucks.length; ti++) {
        const tr = q.trucks[ti];
        const ords = tr.orders || [];
        for (let oi = 0; oi < ords.length; oi++) {
          const trDid = String(tr.demandId || '').trim().toUpperCase();
          const hit = arr.some((x) => isSkipEntryForJob(x, trDid, ords[oi].salesOrder, ords[oi].drCode, ords[oi].jobId));
          if (hit) {
            const k = makeOrderScopeKey(trDid, ords[oi].salesOrder, ords[oi].jobId || '');
            if (retryKeys.indexOf(k) === -1) retryKeys.push(k);
            if (!earliestSlot) earliestSlot = { ti, oi };
          }
        }
      }
      if (!earliestSlot || retryKeys.length === 0) {
        setStatus('Skipped orders abhi active queue me nahi mile — App se Send Q karein.');
        return;
      }
      lastVerifiedPlan = null;
      lastLineReport = [];
      lastStopWasStock = false;
      activeSoLinesKey = '';
      currentState.cursor = earliestSlot;
      lastCursorLocalTs = Date.now();
      await send({ type: 'SET_CURSOR', cursor: earliestSlot });
      setStatus('Retrying ONLY ' + retryKeys.length + ' skipped order(s) (Esc to Stop)...');
      syncHud();
      await startAutoRun({ onlyOrderKeys: retryKeys });
    });
    skippedRetryAllBtn.style.padding = '1px 5px';
    skippedRetryAllBtn.style.fontSize = '9px';
    const skippedClearBtn = makeBtn('Clear', '#fee2e2', '#991b1b', () => {
      currentState.skippedLog = [];
      send({ type: 'CLEAR_SKIPPED_LOG' });
      syncHud();
    });
    skippedClearBtn.style.padding = '1px 5px';
    skippedClearBtn.style.fontSize = '9px';
    skippedBtns.appendChild(skippedRetryAllBtn);
    skippedBtns.appendChild(skippedCopyBtn);
    skippedBtns.appendChild(skippedClearBtn);
    skippedHdr.appendChild(skippedTitle);
    skippedHdr.appendChild(skippedBtns);
    const skippedList = el('div', 'max-height:52px;overflow-y:auto;font-family:Consolas,monospace;font-size:9px;color:#7f1d1d;white-space:pre-wrap;', '');
    skippedWrap.appendChild(skippedHdr);
    skippedWrap.appendChild(skippedList);
    contentWrap.appendChild(skippedWrap);

    const calToggleBtn = makeBtn('Calibration & Pick Tools ▲', '#f1f5f9', '#334155', () => {
      const nextShow = !(currentState.hudStyle && currentState.hudStyle.showCal !== false);
      currentState.hudStyle = Object.assign({}, currentState.hudStyle || {}, { showCal: nextShow });
      send({ type: 'SET_HUD_STYLE', style: currentState.hudStyle });
      applyHudStyle(currentState.hudStyle);
    });
    calToggleBtn.style.padding = '3px 6px';
    calToggleBtn.style.fontSize = '9px';
    contentWrap.appendChild(calToggleBtn);

    const calBar = el('div', 'display:flex;flex-wrap:wrap;gap:3px;border-top:1px solid #e2e8f0;padding-top:5px;');
    calBar.appendChild(el('span', 'width:100%;font-size:9.5px;font-weight:700;color:#64748b;', '1-Time Field Pick (Alt+Shift+B Toggle · Alt+S Sync · Esc Stop):'));
    calBar.appendChild(makeBtn('Pick SO', '#fff', '#334155', () => dispatchAction('START_PICK', { fieldKey: 'soField', label: 'Order:* Input' })));
    calBar.appendChild(makeBtn('Pick Del', '#fff', '#991b1b', () => dispatchAction('START_PICK', { fieldKey: 'deleteBtn', label: 'Delete Item (-) Icon' })));
    calBar.appendChild(makeBtn('Pick Batch', '#fff', '#334155', () => dispatchAction('START_PICK', { fieldKey: 'batchBtn', label: 'Batch Split Button' })));
    calBar.appendChild(makeBtn('Pick Pick', '#fff', '#334155', () => dispatchAction('START_PICK', { fieldKey: 'pickingTab', label: 'Picking Tab' })));
    calBar.appendChild(makeBtn('Pick Hdr', '#fff', '#334155', () => dispatchAction('START_PICK', { fieldKey: 'headerBtn', label: 'Header Hat Icon' })));
    calBar.appendChild(makeBtn('Pick Cust', '#fff', '#334155', () => dispatchAction('START_PICK', { fieldKey: 'customTab', label: 'Custom Tab' })));
    calBar.appendChild(makeBtn('Pick Veh', '#fff', '#334155', () => dispatchAction('START_PICK', { fieldKey: 'vehicleField', label: 'Vehicle No Out Field' })));
    calBar.appendChild(makeBtn('Pick Mob', '#fff', '#0369a1', () => dispatchAction('START_PICK', { fieldKey: 'driverContactField', label: 'Driver Contact No Out Field' })));
    calBar.appendChild(makeBtn('Pick PGI', '#fff', '#334155', () => dispatchAction('START_PICK', { fieldKey: 'pgiBtn', label: 'Post Goods Issue Button' })));
    calBar.appendChild(makeBtn('Pick Save', '#fff', '#065f46', () => dispatchAction('START_PICK', { fieldKey: 'saveBtn', label: 'SAP Bottom Save Button' })));
    const importCalInp = document.createElement('input');
    importCalInp.type = 'file';
    importCalInp.accept = '.json,application/json';
    importCalInp.style.display = 'none';
    importCalInp.addEventListener('change', () => {
      const f = importCalInp.files && importCalInp.files[0];
      importCalInp.value = '';
      if (!f) return;
      const rd = new FileReader();
      rd.onload = () => {
        try {
          const parsed = JSON.parse(String(rd.result || '{}'));
          if (!parsed || parsed.app !== 'GD-VL01N-BOT' || !parsed.calibration) {
            setStatus('Invalid VL01N Bot backup file.');
            return;
          }
          send({ type: 'IMPORT_BACKUP', backup: parsed }).then(() => {
            setStatus('Calibration & Settings restored successfully!');
          });
        } catch (err) {
          setStatus('Backup JSON read error.');
        }
      };
      rd.readAsText(f);
    });
    calBar.appendChild(importCalInp);
    calBar.appendChild(makeBtn('Export Pick', '#f1f5f9', '#0f172a', () => {
      const payload = {
        app: 'GD-VL01N-BOT',
        version: '8.17.0',
        exportedAt: new Date().toISOString(),
        calibration: currentState.calibration || {},
        stockPolicy: currentState.stockPolicy || 'take_atp',
        skipOnError: currentState.skipOnError !== false,
        ignoreDoneSku: currentState.ignoreDoneSku !== false,
        pauseBeforePgi: Boolean(currentState.pauseBeforePgi),
        saveObdOnly: Boolean(currentState.saveObdOnly),
        pauseOnShort: Boolean(currentState.pauseOnShort),
        batchSplitMode: currentState.batchSplitMode || 'with_picking_plus',
        soundAlerts: currentState.soundAlerts !== false,
        autoContinueTruck: Boolean(currentState.autoContinueTruck),
        speedProfile: (currentState.speedProfile === 'turbo' || currentState.speedProfile === 'slow') ? currentState.speedProfile : 'sync',
        hudSize: currentState.hudSize || null,
        hudStyle: currentState.hudStyle || null,
        dc10SeparateSkus: getDc10SepPatternsClient(),
      };
      const blob = new Blob([JSON.stringify(payload, null, 2)], { type: 'application/json' });
      const u = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = u;
      a.download = 'VL01N_Bot_Settings_Backup_' + new Date().toISOString().slice(0, 10) + '.json';
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      setTimeout(() => URL.revokeObjectURL(u), 1500);
      setStatus('Exported Calibration & Settings backup JSON!');
    }));
    calBar.appendChild(makeBtn('Import Pick', '#f1f5f9', '#0f172a', () => importCalInp.click()));
    contentWrap.appendChild(calBar);

    const forceBtn = makeBtn('⚡ Force OBD Available Stock (Skip Missing)', '#b45309', '#fff', () => {
      lastStopWasStock = false;
      currentState.stockPolicy = 'take_atp';
      strictMatchMode = false;
      const job = getActiveJob();
      if (job) resetLineSelectionsForJob(job);
      send({ type: 'SET_STOCK_POLICY', stockPolicy: 'take_atp' });
      void startAutoRun();
    });
    forceBtn.style.display = 'none';
    forceBtn.style.padding = '6px';
    forceBtn.style.fontSize = '10.5px';
    contentWrap.appendChild(forceBtn);

    const obdRow = el('div', 'display:none;flex-wrap:wrap;gap:4px;');
    const copyObdBtn = makeBtn('Copy Captured OBD(s)', '#047857', '#fff', async () => {
      const txt = (currentState.log || []).map((e) => [e.demandId || '', e.vehicleNo || '', e.salesOrder || '', e.obdNo || ''].join('\\t')).join('\\n');
      try {
        await navigator.clipboard.writeText(txt);
        setStatus('Copied ' + (currentState.log || []).length + ' OBD(s)! Also synced to App.');
      } catch (e) {
        setStatus('Clipboard blocked — copy from extension icon popup.');
      }
    });
    copyObdBtn.style.flex = '1';
    obdRow.appendChild(copyObdBtn);
    obdRow.appendChild(makeBtn('Sync → App', '#1d4ed8', '#fff', () => {
      send({ type: 'PUSH_OBDS_NOW' });
      setStatus('Sent ' + (currentState.log || []).length + ' OBD(s) to open GaadiDispatch tab!');
    }));
    obdRow.appendChild(makeBtn('Shift CSV', '#0f172a', '#fff', () => {
      const escCsv = (v) => '"' + String(v === undefined || v === null ? '' : v).replace(/"/g, '""') + '"';
      const logs = Array.isArray(currentState.log) ? currentState.log : [];
      const skips = Array.isArray(currentState.skippedLog) ? currentState.skippedLog : [];
      const lines = [
        ['Section', 'Demand ID', 'Vehicle No', 'Sales Order', 'OBD / Party', 'Reason / Timestamp'].map(escCsv).join(','),
        ['SUMMARY', 'Total Punched OBDs: ' + logs.length, 'Total Skipped: ' + skips.length, '', '', new Date().toLocaleString()].map(escCsv).join(','),
      ];
      logs.forEach((e) => {
        lines.push(['PUNCHED_OBD', e.demandId || '', e.vehicleNo || '', e.salesOrder || '', e.obdNo || '', e.at || ''].map(escCsv).join(','));
      });
      skips.forEach((x) => {
        lines.push(['SKIPPED_SO', x.demandId || '', x.vehicleNo || '', x.salesOrder || '', (x.drCode ? x.drCode + ' ' : '') + (x.partyName || ''), x.reason || ''].map(escCsv).join(','));
      });
      const blob = new Blob([lines.join('\\n')], { type: 'text/csv;charset=utf-8;' });
      const u = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = u;
      a.download = 'VL01N_Shift_Report_' + new Date().toISOString().slice(0, 10) + '.csv';
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      setTimeout(() => URL.revokeObjectURL(u), 1500);
      setStatus('Exported Shift CSV (' + logs.length + ' OBD, ' + skips.length + ' Skipped)!');
    }));
    obdRow.appendChild(makeBtn('Clear', '#fee2e2', '#991b1b', () => {
      lastCapturedObd = '';
      send({ type: 'CLEAR_LOG' });
      setStatus('OBD log cleared.');
    }));
    contentWrap.appendChild(obdRow);

    body.appendChild(contentWrap);

    // ---- TAB 2: DEDICATED PENDING ORDERS TABLE (Selection-wise Run & Bot-Only Complete) ----
    const pendingTabPane = el('div', 'display:none;flex-direction:column;gap:5px;');
    const pendTopBar = el('div', 'display:flex;align-items:center;justify-content:space-between;gap:4px;');
    const pendSummaryLbl = el('span', 'font-size:10px;font-weight:800;color:#1e3a8a;', 'Pending Orders (0)');
    const pendSyncAppBtn = makeBtn('↻ Sync App', '#0284c7', '#fff', async () => {
      setStatus('GaadiDispatch App se latest Pending Orders pull ho rahe hain...');
      await tryAutoPullQueue(true);
    });
    pendSyncAppBtn.style.padding = '2px 6px';
    pendSyncAppBtn.style.fontSize = '9px';
    pendSyncAppBtn.title = 'App se fresh Pending Orders Sync karein (Alt+S)';
    pendTopBar.appendChild(pendSummaryLbl);
    pendTopBar.appendChild(pendSyncAppBtn);
    pendingTabPane.appendChild(pendTopBar);

    const pendFilterRow = el('div', 'display:grid;grid-template-columns:repeat(4,1fr);gap:3px;');
    const pendFilterBtns = {};
    [
      { id: 'all', label: 'All' },
      { id: 'open', label: 'Open' },
      { id: 'skipped', label: 'Skipped' },
      { id: 'balance', label: 'Balance' },
    ].forEach((ft) => {
      const fb = makeBtn(ft.label, '#f8fafc', '#334155', () => {
        pendingTableFilter = ft.id;
        if (ui) ui.lastPendingUiSig = '';
        syncHud();
      });
      fb.style.padding = '2px 3px';
      fb.style.fontSize = '9px';
      pendFilterBtns[ft.id] = fb;
      pendFilterRow.appendChild(fb);
    });
    pendingTabPane.appendChild(pendFilterRow);

    const pendActionRow = el('div', 'display:grid;grid-template-columns:1.25fr 1.1fr 1fr;gap:3px;');
    const pendRunSelBtn = makeBtn('▶ Run Selected (0)', '#047857', '#fff', async () => {
      const allRows = collectPendingOrderRows(activeDateFilter);
      const chosen = allRows.filter((r) => selectedPendingKeys[r.rowKey]);
      if (chosen.length === 0) {
        setStatus('Pending table se kam se kam 1 gadi/SO checkbox select karein.');
        return;
      }
      const orderKeys = [];
      chosen.forEach((r) => {
        if (orderKeys.indexOf(r.orderScopeKey) === -1) orderKeys.push(r.orderScopeKey);
      });
      const first = chosen[0];
      hudActiveTab = 'run';
      await advanceCursorSynced({ truckIdx: first.ti, orderIdx: first.oi });
      setStatus('Running ONLY ' + chosen.length + ' selected pending order(s) (Esc to Stop)...');
      void startAutoRun({ onlyOrderKeys: orderKeys });
    });
    pendRunSelBtn.style.padding = '4px 4px';
    pendRunSelBtn.style.fontSize = '9px';
    const pendRunAllBtn = makeBtn('▶ Run All Pend', '#1d4ed8', '#fff', async () => {
      const allRows = collectPendingOrderRows(activeDateFilter);
      const visRows = allRows.filter((r) => {
        if (pendingTableFilter === 'open') return r.statusType === 'OPEN';
        if (pendingTableFilter === 'skipped') return r.statusType === 'SKIPPED';
        if (pendingTableFilter === 'balance') return r.statusType === 'BALANCE';
        return true;
      });
      const targetRows = visRows.length > 0 ? visRows : allRows;
      if (targetRows.length === 0) {
        setStatus('Koi pending order nahi bacha!');
        return;
      }
      const orderKeys = [];
      targetRows.forEach((r) => {
        if (orderKeys.indexOf(r.orderScopeKey) === -1) orderKeys.push(r.orderScopeKey);
      });
      const first = targetRows[0];
      hudActiveTab = 'run';
      await advanceCursorSynced({ truckIdx: first.ti, orderIdx: first.oi });
      setStatus('Running ALL ' + targetRows.length + ' pending order(s)...');
      void startAutoRun({ onlyOrderKeys: orderKeys });
    });
    pendRunAllBtn.style.padding = '4px 4px';
    pendRunAllBtn.style.fontSize = '9px';
    const pendDoneSelBtn = makeBtn('✓ Bot-Done (0)', '#0f172a', '#fff', () => {
      const allRows = collectPendingOrderRows(activeDateFilter);
      const chosen = allRows.filter((r) => selectedPendingKeys[r.rowKey]);
      if (chosen.length === 0) {
        setStatus('Bot-Done mark karne ke liye checkbox select karein.');
        return;
      }
      const items = chosen.map((r) => ({ demandId: r.demandId, salesOrder: r.salesOrder, jobId: r.jobId }));
      send({ type: 'MARK_ORDERS_DONE_BOT_ONLY', items }, (res) => {
        if (res && res.ok) {
          if (res.ledger) currentState.skuLedger = res.ledger;
          if (Array.isArray(res.skippedLog)) currentState.skippedLog = res.skippedLog;
        }
        chosen.forEach((r) => { delete selectedPendingKeys[r.rowKey]; });
        lastVerifiedPlan = null;
        lineSelections = {};
        lineSelectionSigs = {};
        activeSoLinesKey = '';
        if (ui) {
          ui.lastPendingUiSig = '';
          ui.lastDemandSelSig = '';
          ui.lastBalUiSig = '';
        }
        setStatus('✓ Bot-Only Done: ' + chosen.length + ' selected order(s) complete mark kiye (App data untouched).');
        syncHud();
      });
    });
    pendDoneSelBtn.style.padding = '4px 4px';
    pendDoneSelBtn.style.fontSize = '9px';
    pendDoneSelBtn.title = 'Sirf BOT ke pending se hataye (manual SAP/OBD ho chuka ho — GaadiDispatch App/Firestore data untouched rahega)';
    pendActionRow.appendChild(pendRunSelBtn);
    pendActionRow.appendChild(pendRunAllBtn);
    pendActionRow.appendChild(pendDoneSelBtn);
    pendingTabPane.appendChild(pendActionRow);

    const pendSelectBar = el('div', 'display:flex;align-items:center;justify-content:space-between;gap:6px;padding:3px 6px;background:#f1f5f9;border:1px solid #cbd5e1;border-radius:5px;');
    const pendMasterLabel = el('label', 'display:flex;align-items:center;gap:5px;font-size:9.5px;font-weight:800;color:#0f172a;cursor:pointer;');
    const pendMasterChk = document.createElement('input');
    pendMasterChk.type = 'checkbox';
    pendMasterChk.style.cssText = 'margin:0;cursor:pointer;';
    pendMasterChk.addEventListener('change', () => {
      const allRows = collectPendingOrderRows(activeDateFilter);
      const visRows = allRows.filter((r) => {
        if (pendingTableFilter === 'open') return r.statusType === 'OPEN';
        if (pendingTableFilter === 'skipped') return r.statusType === 'SKIPPED';
        if (pendingTableFilter === 'balance') return r.statusType === 'BALANCE';
        return true;
      });
      visRows.forEach((r) => {
        if (pendMasterChk.checked) selectedPendingKeys[r.rowKey] = true;
        else delete selectedPendingKeys[r.rowKey];
      });
      if (ui) ui.lastPendingUiSig = '';
      syncHud();
    });
    pendMasterLabel.appendChild(pendMasterChk);
    pendMasterLabel.appendChild(el('span', '', 'Select All Visible'));
    const pendClearSelBtn = makeBtn('Uncheck All', '#fff', '#475569', () => {
      selectedPendingKeys = {};
      if (ui) ui.lastPendingUiSig = '';
      syncHud();
    });
    pendClearSelBtn.style.padding = '1px 6px';
    pendClearSelBtn.style.fontSize = '8.5px';
    pendSelectBar.appendChild(pendMasterLabel);
    pendSelectBar.appendChild(pendClearSelBtn);
    pendingTabPane.appendChild(pendSelectBar);

    const pendingTableList = el('div', 'max-height:310px;overflow-y:auto;display:flex;flex-direction:column;gap:4px;border:1px solid #cbd5e1;border-radius:6px;background:#f8fafc;padding:4px;');
    pendingTabPane.appendChild(pendingTableList);
    body.appendChild(pendingTabPane);

    // ---- TAB 3: SMART QUANTITY VARIANCE / SHORT-OBD TABLE ----
    const shortTabPane = el('div', 'display:none;flex-direction:column;gap:5px;');
    const shortKpiBar = el('div', 'display:flex;align-items:center;justify-content:space-between;gap:4px;padding:4px 6px;border-radius:5px;border:1px solid #fca5a5;background:#fef2f2;color:#991b1b;font-size:9.5px;font-weight:800;');
    const shortKpiLbl = el('span', '', 'Short/ATP Lines: 0 · Short Bags: 0');
    shortKpiBar.appendChild(shortKpiLbl);
    shortTabPane.appendChild(shortKpiBar);

    const shortBtnRow = el('div', 'display:grid;grid-template-columns:1.2fr 1fr 0.8fr;gap:4px;');
    const shortCopyBtn = makeBtn('Copy Report', '#0f172a', '#fff', async () => {
      const list = Array.isArray(currentState.varianceLog) ? currentState.varianceLog : [];
      if (list.length === 0) {
        setStatus('Koi Short/ATP variance record nahi hai.');
        return;
      }
      const hdrLine = ['Demand ID', 'Vehicle', 'SO', 'OBD', 'Material', 'Item', 'Demand Qty', 'OBD Qty', 'Short Qty', 'Reason', 'Note'].join('\\t');
      const lines = list.map((x) => [x.demandId || '', x.vehicleNo || '', x.salesOrder || '', x.obdNo || '', x.materialCode || '', x.itemNo || '', x.demandQty || 0, x.punchedQty || 0, x.shortQty || 0, x.reason || '', x.note || ''].join('\\t'));
      try {
        await navigator.clipboard.writeText([hdrLine].concat(lines).join('\\n'));
        setStatus('Copied ' + list.length + ' Short-OBD variance row(s)!');
      } catch (e) {
        setStatus('Clipboard blocked.');
      }
    });
    shortCopyBtn.style.padding = '3px 4px';
    shortCopyBtn.style.fontSize = '9px';
    const shortAckAllBtn = makeBtn('✓ Ack All', '#047857', '#fff', () => {
      lastVarianceAlert = null;
      currentState.varianceLog = (Array.isArray(currentState.varianceLog) ? currentState.varianceLog : []).map((x) => x ? Object.assign({}, x, { ack: true }) : x);
      send({ type: 'ACK_VARIANCE_ENTRY', key: '' });
      if (ui) ui.lastShortUiSig = '';
      setStatus('All Short-OBD alerts acknowledged.');
      syncHud();
    });
    shortAckAllBtn.style.padding = '3px 4px';
    shortAckAllBtn.style.fontSize = '9px';
    const shortClearBtn = makeBtn('Clear', '#fee2e2', '#991b1b', () => {
      lastVarianceAlert = null;
      currentState.varianceLog = [];
      send({ type: 'CLEAR_VARIANCE_LOG' });
      if (ui) ui.lastShortUiSig = '';
      setStatus('Short-OBD variance table cleared.');
      syncHud();
    });
    shortClearBtn.style.padding = '3px 4px';
    shortClearBtn.style.fontSize = '9px';
    shortBtnRow.appendChild(shortCopyBtn);
    shortBtnRow.appendChild(shortAckAllBtn);
    shortBtnRow.appendChild(shortClearBtn);
    shortTabPane.appendChild(shortBtnRow);

    const shortTableList = el('div', 'max-height:320px;overflow-y:auto;display:flex;flex-direction:column;gap:4px;border:1px solid #cbd5e1;border-radius:6px;background:#f8fafc;padding:4px;');
    shortTabPane.appendChild(shortTableList);
    body.appendChild(shortTabPane);

    const statusBar = el('div', 'font-size:10px;font-weight:600;font-family:Consolas,Segoe UI,monospace;color:#0f172a;background:#fffbeb;border:1px solid #f59e0b;border-radius:4px;padding:4px 6px;', lastStatusMsg);
    body.appendChild(statusBar);

    const hotkeyFooter = el('div', 'font-size:9px;font-weight:600;color:#64748b;text-align:center;font-family:Consolas,Segoe UI,monospace;', 'Hotkeys: Alt+P Run/Pause · Alt+N Next/Skip · Alt+M Mini · Esc Stop');
    body.appendChild(hotkeyFooter);

    hudEl.appendChild(body);

    // Drag-to-resize handles (left edge + bottom-left & bottom-right corners)
    const leftGrip = el('div', 'position:absolute;top:30px;bottom:14px;left:0;width:5px;cursor:ew-resize;z-index:5;');
    leftGrip.title = 'Drag left/right to resize panel width';
    const swGrip = el('div', 'position:absolute;bottom:0;left:0;width:13px;height:13px;cursor:nesw-resize;z-index:6;background:linear-gradient(45deg,#64748b 0%,#64748b 30%,transparent 31%,transparent 48%,#94a3b8 49%,#94a3b8 65%,transparent 66%);border-bottom-left-radius:4px;opacity:0.75;');
    swGrip.title = 'Drag corner to resize panel width & height';
    const seGrip = el('div', 'position:absolute;bottom:0;right:0;width:13px;height:13px;cursor:nwse-resize;z-index:6;background:linear-gradient(315deg,#64748b 0%,#64748b 30%,transparent 31%,transparent 48%,#94a3b8 49%,#94a3b8 65%,transparent 66%);border-bottom-right-radius:4px;opacity:0.75;');
    seGrip.title = 'Drag corner to resize panel width & height';
    enableResize(leftGrip, hudEl, 'w');
    enableResize(swGrip, hudEl, 'sw');
    enableResize(seGrip, hudEl, 'se');
    hudEl.appendChild(leftGrip);
    hudEl.appendChild(swGrip);
    hudEl.appendChild(seGrip);

    document.body.appendChild(hudEl);

    ui = { hdr, hdrStopBtn, quickBar, qRunBtn, qStopSoBtn, qSyncBtn, qStockBtn, tabBar, tabRunBtn, tabPendBtn, tabShortBtn, varAlertBanner, varAlertMsg, designBtn, collapseBtn, miniBar, miniText, miniPlayBtn, designBox, themeBtns, densityBtns, opacityBtns, dockBtns, body, emptyMsg, contentWrap, pendingTabPane, pendSummaryLbl, pendFilterBtns, pendRunSelBtn, pendRunAllBtn, pendDoneSelBtn, pendMasterChk, pendingTableList, shortTabPane, shortKpiLbl, shortTableList, dateFilterWrap, dateSelect, demandSelWrap, demandSelect, multiDemandToggleBtn, multiDemandRunQuickBtn, multiDemandBox, multiDemandList, reObdDemandBtn, actionBannerWrap, reObdBanner, reObdMsg, newOrderBanner, newOrderMsg, sizeBtns, card, vehText, dcBadge, dupBadge, splitBadge, soTitle, partyTitle, soMeta, pipePills, progWrap, progText, progFill, tallyRow, tallyBadge, tallyOrdersLbl, splitChipsWrap, dc10Box, dc10Btns, dc10PresetBtn, dc10QtyRow, dc10Hint, dc10ApplyBtn, autoBtn, stopAfterBtn, policyBtns, step4Btn, lineBox, reportBox, skipErrToggleBtn, ignoreDoneToggleBtn, pauseShortBtn, pausePgiBtn, saveObdBtn, batchModeBtn, nextTruckBtn, speedBtns, alertsBtn, calToggleBtn, calBar, balWrap, balTitle, balRunAllBtn, balList, skippedWrap, skippedTitle, skippedList, statusBar, hotkeyFooter, forceBtn, obdRow, copyObdBtn, lastReportKey: '', lastDc10QtySig: '', lastDemandSelSig: '', lastDateSelSig: '', lastSplitChipsSig: '', lastBalUiSig: '', lastMultiDemandSig: '', lastPendingUiSig: '', lastShortUiSig: '', getActiveDateFilter: () => activeDateFilter };
    applyHudSize(currentState.hudSize);
    applyHudStyle(currentState.hudStyle);
  }

  function applyDc10DraftFromHud() {
    const job = getActiveJob();
    if (!job || !currentState.queue) return;
    const jk = getJobKey(job);
    const draft = dc10Draft[jk] || { count: 1, assign: {}, qtySplits: [] };
    const count = Math.max(1, Math.min(4, Number(draft.count) || 1));
    const orderObj = job.order;
    const nextOrders = currentState.queue.trucks[job.ti].orders.slice();

    if (count === 1 || !orderObj.lines || orderObj.lines.length === 0) {
      nextOrders[job.oi] = Object.assign({}, orderObj, {
        splitIndex: 1,
        splitTotal: 1,
        splitConfirmed: true,
      });
    } else if (orderObj.lines.length === 1) {
      // Single-SKU DC 10 qty split (e.g. 200 bags -> OBD 1: 100, OBD 2: 100)
      const baseLine = orderObj.lines[0];
      const parts = (Array.isArray(draft.qtySplits) ? draft.qtySplits : [])
        .map((q) => Math.round(Number(q || 0) * 1000) / 1000)
        .filter((q) => q > 0);
      if (parts.length < 2) {
        setStatus('Kam se kam 2 OBD qty (> 0) bharein.');
        return;
      }
      const splitJobs = parts.map((q, idx) => {
        const lineClone = Object.assign({}, baseLine, {
          qty: q,
          isPartial: true,
        });
        const nums = normItmNum(baseLine.itemNo);
        return Object.assign({}, orderObj, {
          jobId: (orderObj.jobId || orderObj.salesOrder) + '__OBD' + (idx + 1) + 'OF' + parts.length,
          minItemNo: nums || 0,
          totalQty: q,
          partialLineCount: 1,
          isPartialOrder: true,
          splitIndex: idx + 1,
          splitTotal: parts.length,
          splitConfirmed: true,
          lines: [lineClone],
        });
      });
      nextOrders.splice(job.oi, 1, ...splitJobs);
    } else {
      const buckets = [];
      for (let b = 0; b < count; b++) buckets.push([]);
      orderObj.lines.forEach((ln, idx) => {
        const mk = normMat(ln.materialCode);
        const ak = getSplitAssignKey(ln, idx);
        const assigned = Number(draft.assign[ak] || draft.assign[mk]);
        const bIdx = (assigned >= 1 && assigned <= count) ? (assigned - 1) : (count - 1);
        buckets[bIdx].push(ln);
      });
      const nonEmpty = buckets.filter((b) => b.length > 0);
      const splitJobs = nonEmpty.map((bLines, idx) => {
        const totalQty = Math.round(bLines.reduce((s, l) => s + Number(l.qty || 0), 0) * 100) / 100;
        const partialLineCount = bLines.filter((l) => l.isPartial).length;
        const nums = bLines.map((l) => normItmNum(l.itemNo)).filter((n) => n > 0);
        const minItemNo = nums.length > 0 ? Math.min.apply(null, nums) : 0;
        const missingLine = orderObj.sapTotalLinesOnOrder > 0 && bLines.length < orderObj.sapTotalLinesOnOrder;
        return Object.assign({}, orderObj, {
          jobId: (orderObj.jobId || orderObj.salesOrder) + '__OBD' + (idx + 1) + 'OF' + nonEmpty.length,
          minItemNo,
          totalQty,
          partialLineCount,
          isPartialOrder: partialLineCount > 0 || missingLine || nonEmpty.length > 1,
          splitIndex: idx + 1,
          splitTotal: nonEmpty.length,
          splitConfirmed: true,
          lines: bLines,
        });
      });
      nextOrders.splice(job.oi, 1, ...splitJobs);
    }

    const nextQueue = Object.assign({}, currentState.queue, {
      trucks: currentState.queue.trucks.map((t, idx) => idx === job.ti ? Object.assign({}, t, { orders: nextOrders }) : t),
    });
    currentState.queue = nextQueue;
    delete dc10Draft[jk];
    lineSelections = {};
    activeSoLinesKey = '';
    setStatus('DC 10 OBD plan confirmed! Ab RUN AUTO dabayein.');
    send({ type: 'UPDATE_QUEUE_KEEP_CURSOR', payload: nextQueue, cursor: currentState.cursor });
    syncHud();
  }

  function rebuildLineChecklist(job) {
    if (!ui || !ui.lineBox || !job) return;
    const jobKey = getJobKey(job);
    const selMap = ensureLineSelectionsForJob(job);
    const keys = Object.keys(selMap);
    const pendingDc10 = isDc10PendingConfirm(job);
    const draft = dc10Draft[jobKey] || null;
    const showSplitDrops = Boolean(draft && Number(draft.count || 1) >= 2 && keys.length >= 2);
    const draftCount = showSplitDrops ? Number(draft.count || 1) : 1;
    const sig = jobKey + '::dc' + (showSplitDrops ? draftCount : 0) + '::' + keys.map((k) => k + ':' + (selMap[k].itm || '') + ':' + selMap[k].source + ':' + (selMap[k].ledgerState || '') + ':' + ((selMap[k].obds || []).join(','))).join('|');
    if (activeSoLinesKey === sig) return;
    activeSoLinesKey = sig;

    while (ui.lineBox.firstChild) ui.lineBox.removeChild(ui.lineBox.firstChild);

    keys.forEach((mk, idx) => {
      const item = selMap[mk];
      const isDoneItem = item.ledgerState === 'DONE';
      const row = el('div', 'display:flex;align-items:center;gap:4px;padding:2px 4px;border-radius:4px;background:' + (isDoneItem ? '#ecfdf5' : (item.checked ? '#fff' : '#f1f5f9')) + ';border:1px solid ' + (isDoneItem ? '#6ee7b7' : (item.checked ? '#cbd5e1' : '#e2e8f0')) + ';');
      const cb = document.createElement('input');
      cb.type = 'checkbox';
      cb.checked = Boolean(item.checked);
      cb.style.cursor = 'pointer';
      cb.addEventListener('change', () => {
        item.checked = Boolean(cb.checked);
        row.style.background = item.checked ? '#fff' : '#f1f5f9';
        qtyInp.disabled = !item.checked;
      });

      const lblText = (item.itm ? item.itm + ' · ' : '') + item.mat;
      const lbl = el('span', 'flex:1;font-family:Consolas,monospace;font-size:10px;font-weight:700;color:' + (isDoneItem ? '#065f46;text-decoration:line-through' : '#0f172a') + ';white-space:nowrap;overflow:hidden;text-overflow:ellipsis;', lblText);
      const obdTip = (Array.isArray(item.obds) && item.obds.length > 0) ? (' · OBD: ' + item.obds.join(', ')) : '';
      lbl.title = lblText + ' (Open: ' + item.openQty + (item.alreadyPunched > 0 ? ' · Punched: ' + item.alreadyPunched + '/' + item.fullDemandQty : '') + obdTip + ')';

      const qtyInp = document.createElement('input');
      qtyInp.type = 'number';
      qtyInp.min = '0';
      qtyInp.step = 'any';
      qtyInp.value = String(isDoneItem ? (item.alreadyPunched || item.fullDemandQty || 0) : item.qty);
      qtyInp.disabled = !item.checked;
      qtyInp.style.cssText = 'width:48px;border:1px solid #94a3b8;border-radius:4px;padding:1px 3px;font-size:10px;font-family:Consolas,monospace;font-weight:700;text-align:right;background:#fff;color:#0f172a;';
      qtyInp.addEventListener('input', () => {
        const v = Number(qtyInp.value);
        if (!Number.isNaN(v) && v >= 0) {
          item.qty = v;
          item.manualEdited = true;
        }
      });

      row.appendChild(cb);
      row.appendChild(lbl);
      if (isDoneItem) {
        const doneTag = (Array.isArray(item.obds) && item.obds.length > 0) ? ('✓ DONE') : '✓ DONE';
        const dBadge = el('span', 'font-size:8.5px;font-weight:800;padding:1px 4px;border-radius:3px;background:#10b981;color:#fff;flex-shrink:0;', doneTag);
        if (obdTip) dBadge.title = 'PGI Complete' + obdTip;
        row.appendChild(dBadge);
      } else if (item.ledgerState === 'PARTIAL') {
        row.appendChild(el('span', 'font-size:8.5px;font-weight:800;padding:1px 4px;border-radius:3px;background:#fef3c7;color:#92400e;border:1px solid #f59e0b;flex-shrink:0;', 'BAL ' + item.remainingQty));
      }
      if (showSplitDrops) {
        const ak = mk + '||' + (normItmNum(item.itm) > 0 ? normItmNum(item.itm) : idx);
        const curVal = Number(draft.assign[ak] || draft.assign[mk]);
        if (!curVal || curVal > draftCount) {
          draft.assign[ak] = idx < draftCount - 1 ? (idx + 1) : draftCount;
        }
        dc10Draft[jobKey] = draft;
        const sel = document.createElement('select');
        sel.style.cssText = 'font-size:9.5px;font-weight:700;border:1px solid #d97706;border-radius:4px;background:#fef3c7;color:#92400e;padding:1px 2px;';
        for (let b = 1; b <= draftCount; b++) {
          const opt = document.createElement('option');
          opt.value = String(b);
          opt.textContent = 'OBD ' + b;
          if (Number(draft.assign[ak] || draft.assign[mk]) === b) opt.selected = true;
          sel.appendChild(opt);
        }
        sel.addEventListener('change', () => {
          draft.assign[ak] = Number(sel.value) || 1;
          dc10Draft[jobKey] = draft;
          syncHud();
        });
        row.appendChild(sel);
      }
      row.appendChild(qtyInp);
      ui.lineBox.appendChild(row);
    });
  }

  function markDemandDoneBotOnly(demandIdArg, vehicleNoArg, truckObjArg) {
    const wantD = String(demandIdArg || '').trim().toUpperCase();
    if (!wantD) return;
    const nowTs = Date.now();
    const nextLedger = Object.assign({}, currentState.skuLedger || {});
    Object.keys(nextLedger).forEach((k) => {
      const e = nextLedger[k];
      if (!e) return;
      if (String(e.demandId || '').trim().toUpperCase() !== wantD) return;
      const dQty = Math.max(Number(e.demandQty) || 0, Number(e.punchedQty) || 0, Number(e.remainingQty) || 0);
      const obds = Array.isArray(e.obds) && e.obds.length > 0 ? e.obds.slice() : ['MANUAL'];
      nextLedger[k] = Object.assign({}, e, {
        demandQty: Math.round(dQty * 1000) / 1000,
        punchedQty: Math.round(dQty * 1000) / 1000,
        remainingQty: 0,
        obds,
        lastStatus: 'DONE',
        manualBotDone: true,
        updatedAt: nowTs,
      });
    });
    const qTruck = truckObjArg || ((currentState.queue && Array.isArray(currentState.queue.trucks))
      ? currentState.queue.trucks.find((t) => t && String(t.demandId || '').trim().toUpperCase() === wantD)
      : null);
    if (qTruck && Array.isArray(qTruck.orders)) {
      qTruck.orders.forEach((ord) => {
        if (!ord || !Array.isArray(ord.lines)) return;
        const splitTag = getSplitObdTagClient(ord);
        ord.lines.forEach((ln) => {
          if (!ln) return;
          const mat = String(ln.materialCode || ln.materialNorm || '').trim().toUpperCase();
          if (!mat) return;
          const key = makeSkuLedgerKeyClient(qTruck.demandId || wantD, ord.salesOrder, mat, ln.itemNo, splitTag, ord.drCode);
          const prev = nextLedger[key];
          const dQty = Math.max(prev ? (Number(prev.demandQty) || 0) : 0, Math.round((Number(ln.qty || ln.origDemandQty || 0)) * 1000) / 1000);
          const obds = prev && Array.isArray(prev.obds) && prev.obds.length > 0 ? prev.obds.slice() : ['MANUAL'];
          nextLedger[key] = Object.assign({}, prev || {}, {
            key,
            demandId: String(qTruck.demandId || wantD).trim(),
            vehicleNo: String(qTruck.vehicleNo || vehicleNoArg || '').trim(),
            salesOrder: String(ord.salesOrder || '').trim(),
            drCode: String(ord.drCode || '').trim(),
            partyName: String(ord.partyName || '').trim(),
            itemNo: String(ln.itemNo || '').trim(),
            materialCode: mat,
            materialNorm: stripMatSuffix(mat),
            splitObdTag: splitTag,
            isSplitSlice: Boolean(splitTag),
            demandQty: dQty,
            punchedQty: dQty,
            remainingQty: 0,
            obds,
            lastStatus: 'DONE',
            manualBotDone: true,
            updatedAt: nowTs,
          });
        });
      });
    }
    delete manualReObdDemands[wantD];
    currentState.skuLedger = nextLedger;
    if (currentState.reObdDemands) delete currentState.reObdDemands[wantD];
    if (currentState.newOrderAlerts) delete currentState.newOrderAlerts[wantD];
    lastVerifiedPlan = null;
    lineSelections = {};
    lineSelectionSigs = {};
    activeSoLinesKey = '';
    if (ui) {
      ui.lastDemandSelSig = '';
      ui.lastBalUiSig = '';
    }
    send({
      type: 'MARK_DEMAND_DONE_BOT_ONLY',
      demandId: wantD,
      truck: qTruck || null,
    });
    setStatus('✓ Done: ' + (vehicleNoArg || wantD) + ' complete mark (App & Mobile me sync ho raha hai).');
    syncHud();
  }

  function syncPendingTabUi(curDateFilter) {
    if (!ui || !ui.pendingTableList) return;
    const allRows = collectPendingOrderRows(curDateFilter);
    let openCnt = 0;
    let skipCnt = 0;
    let balCnt = 0;
    const validRowMap = {};
    allRows.forEach((r) => {
      validRowMap[r.rowKey] = true;
      if (r.statusType === 'SKIPPED') skipCnt += 1;
      else if (r.statusType === 'BALANCE') balCnt += 1;
      else openCnt += 1;
    });
    Object.keys(selectedPendingKeys).forEach((k) => {
      if (!validRowMap[k]) delete selectedPendingKeys[k];
    });
    const visRows = allRows.filter((r) => {
      if (pendingTableFilter === 'open') return r.statusType === 'OPEN';
      if (pendingTableFilter === 'skipped') return r.statusType === 'SKIPPED';
      if (pendingTableFilter === 'balance') return r.statusType === 'BALANCE';
      return true;
    });
    const selCount = allRows.filter((r) => selectedPendingKeys[r.rowKey]).length;
    if (ui.pendSummaryLbl) {
      ui.pendSummaryLbl.textContent = 'Pending Orders: ' + allRows.length + ' (' + openCnt + ' Open · ' + skipCnt + ' Skip · ' + balCnt + ' Bal)';
    }
    if (ui.pendFilterBtns) {
      const countsMap = { all: allRows.length, open: openCnt, skipped: skipCnt, balance: balCnt };
      const labelMap = { all: 'All', open: 'Open', skipped: 'Skipped', balance: 'Balance' };
      Object.keys(ui.pendFilterBtns).forEach((fid) => {
        const fb = ui.pendFilterBtns[fid];
        const act = fid === pendingTableFilter;
        fb.textContent = labelMap[fid] + ' (' + countsMap[fid] + ')';
        fb.style.background = act ? '#1e40af' : '#f8fafc';
        fb.style.color = act ? '#fff' : '#334155';
        fb.style.borderColor = act ? '#1e3a8a' : '#cbd5e1';
      });
    }
    if (ui.pendRunSelBtn) {
      ui.pendRunSelBtn.textContent = '▶ Run Selected (' + selCount + ')';
      ui.pendRunSelBtn.style.opacity = selCount > 0 ? '1' : '0.65';
    }
    if (ui.pendRunAllBtn) {
      ui.pendRunAllBtn.textContent = '▶ Run All (' + (visRows.length || allRows.length) + ')';
    }
    if (ui.pendDoneSelBtn) {
      ui.pendDoneSelBtn.textContent = '✓ Bot-Done (' + selCount + ')';
      ui.pendDoneSelBtn.style.opacity = selCount > 0 ? '1' : '0.65';
    }
    if (ui.pendMasterChk) {
      ui.pendMasterChk.checked = visRows.length > 0 && visRows.every((r) => Boolean(selectedPendingKeys[r.rowKey]));
    }
    if (hudActiveTab !== 'pending') return;
    const pSig = pendingTableFilter + '::' + Object.keys(selectedPendingKeys).sort().join(',') + '::' + visRows.map((r) => r.rowKey + ':' + r.statusLabel + ':' + r.remBags).join('|');
    if (ui.lastPendingUiSig === pSig) return;
    ui.lastPendingUiSig = pSig;
    while (ui.pendingTableList.firstChild) ui.pendingTableList.removeChild(ui.pendingTableList.firstChild);
    if (visRows.length === 0) {
      ui.pendingTableList.appendChild(el('div', 'padding:12px 6px;text-align:center;color:#64748b;font-size:10px;font-weight:700;', allRows.length === 0 ? 'Sabhi orders COMPLETE hain! Naya demand auto-sync ho raha hai.' : 'Is filter me koi order nahi hai.'));
      return;
    }
    visRows.forEach((r) => {
      const checked = Boolean(selectedPendingKeys[r.rowKey]);
      const cardBg = checked ? '#eff6ff' : (r.statusType === 'SKIPPED' ? '#fef2f2' : (r.statusType === 'BALANCE' ? '#fffbeb' : '#fff'));
      const cardBdr = checked ? '#3b82f6' : (r.statusType === 'SKIPPED' ? '#fca5a5' : (r.statusType === 'BALANCE' ? '#fcd34d' : '#cbd5e1'));
      const row = el('div', 'display:flex;align-items:flex-start;gap:5px;padding:4px 5px;border-radius:5px;background:' + cardBg + ';border:1px solid ' + cardBdr + ';');
      const chk = document.createElement('input');
      chk.type = 'checkbox';
      chk.checked = checked;
      chk.style.cssText = 'margin-top:3px;cursor:pointer;flex-shrink:0;';
      chk.addEventListener('change', () => {
        if (chk.checked) selectedPendingKeys[r.rowKey] = true;
        else delete selectedPendingKeys[r.rowKey];
        if (ui) ui.lastPendingUiSig = '';
        syncHud();
      });
      const info = el('div', 'flex:1;min-width:0;display:flex;flex-direction:column;gap:1px;');
      const topLine = el('div', 'display:flex;align-items:center;justify-content:space-between;gap:4px;');
      topLine.appendChild(el('span', 'font-size:9.5px;font-weight:800;color:#0f172a;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;', r.vehicleNo + ' · ' + r.demandId));
      const badgeBg = r.statusType === 'SKIPPED' ? '#dc2626' : (r.statusType === 'BALANCE' ? '#d97706' : '#0284c7');
      topLine.appendChild(el('span', 'font-size:8px;font-weight:800;padding:1px 4px;border-radius:3px;background:' + badgeBg + ';color:#fff;flex-shrink:0;', r.statusLabel));
      const midLine = el('div', 'font-family:Consolas,monospace;font-size:9px;font-weight:700;color:#1e3a8a;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;', 'SO ' + r.salesOrder + ' · ' + r.lineCount + 'L · ' + r.remBags + '/' + r.demandBags + 'b' + (r.drCode ? (' · ' + r.drCode) : ''));
      const subLine = el('div', 'font-size:8.5px;color:#475569;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;', (r.partyName ? (r.partyName.slice(0, 22) + ' · ') : '') + r.reason);
      subLine.title = (r.partyName || '') + ' | ' + r.reason;
      info.appendChild(topLine);
      info.appendChild(midLine);
      info.appendChild(subLine);

      const actCol = el('div', 'display:flex;flex-direction:column;gap:2px;flex-shrink:0;');
      const loadBtn = makeBtn('▶', '#e0f2fe', '#0369a1', async () => {
        hudActiveTab = 'run';
        await advanceCursorSynced({ truckIdx: r.ti, orderIdx: r.oi });
        setStatus('Loaded SO ' + r.salesOrder + ' (' + r.vehicleNo + ')!');
      });
      loadBtn.title = 'Run tab me yeh SO load karein';
      loadBtn.style.padding = '1px 6px';
      loadBtn.style.fontSize = '9px';
      const doneOneBtn = makeBtn('✓', '#dcfce7', '#166534', () => {
        send({ type: 'MARK_ORDERS_DONE_BOT_ONLY', items: [{ demandId: r.demandId, salesOrder: r.salesOrder, jobId: r.jobId }] }, (res) => {
          if (res && res.ok) {
            if (res.ledger) currentState.skuLedger = res.ledger;
            if (Array.isArray(res.skippedLog)) currentState.skippedLog = res.skippedLog;
          }
          delete selectedPendingKeys[r.rowKey];
          lastVerifiedPlan = null;
          lineSelections = {};
          lineSelectionSigs = {};
          activeSoLinesKey = '';
          if (ui) {
            ui.lastPendingUiSig = '';
            ui.lastDemandSelSig = '';
            ui.lastBalUiSig = '';
          }
          setStatus('✓ Bot-Only Done: SO ' + r.salesOrder + ' (' + r.vehicleNo + ') pending se hataya.');
          syncHud();
        });
      });
      doneOneBtn.title = 'Sirf BOT me is SO ko Done mark karein (App data untouched)';
      doneOneBtn.style.padding = '1px 6px';
      doneOneBtn.style.fontSize = '9px';
      actCol.appendChild(loadBtn);
      actCol.appendChild(doneOneBtn);

      row.appendChild(chk);
      row.appendChild(info);
      row.appendChild(actCol);
      ui.pendingTableList.appendChild(row);
    });
  }

  function syncShortTabUi() {
    if (!ui || !ui.shortTableList) return;
    const list = Array.isArray(currentState.varianceLog) ? currentState.varianceLog : [];
    const totalShortBags = Math.round(list.reduce((s, x) => s + Number((x && x.shortQty) || 0), 0) * 100) / 100;
    const unacked = list.filter((x) => x && !x.ack).length;
    if (ui.shortKpiLbl) {
      ui.shortKpiLbl.textContent = 'Short/ATP Lines: ' + list.length + ' · Short: -' + totalShortBags + ' bags' + (unacked > 0 ? (' · ' + unacked + ' New') : '');
    }
    if (hudActiveTab !== 'short') return;
    const sSig = list.map((x) => (x && x.key) + ':' + (x && x.ack ? '1' : '0') + ':' + (x && x.shortQty)).join('|');
    if (ui.lastShortUiSig === sSig) return;
    ui.lastShortUiSig = sSig;
    while (ui.shortTableList.firstChild) ui.shortTableList.removeChild(ui.shortTableList.firstChild);
    if (list.length === 0) {
      ui.shortTableList.appendChild(el('div', 'padding:12px 6px;text-align:center;color:#065f46;font-size:10px;font-weight:700;', '✓ Koi Short/ATP Qty variance nahi mili — sabhi OBDs full quantity me bane hain!'));
      return;
    }
    list.forEach((x) => {
      if (!x) return;
      const bg = x.ack ? '#fff' : '#fef2f2';
      const bdr = x.ack ? '#cbd5e1' : '#f87171';
      const row = el('div', 'display:flex;flex-direction:column;gap:2px;padding:4px 6px;border-radius:5px;background:' + bg + ';border:1px solid ' + bdr + ';');
      const rTop = el('div', 'display:flex;align-items:center;justify-content:space-between;gap:4px;');
      rTop.appendChild(el('span', 'font-size:9.5px;font-weight:800;color:#0f172a;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;', (x.vehicleNo || x.demandId || 'TRUCK') + ' · SO ' + (x.salesOrder || '-') + (x.obdNo ? (' · OBD ' + x.obdNo) : '')));
      const rsnBg = x.reason === 'SAP_ATP_PARTIAL' ? '#d97706' : '#dc2626';
      rTop.appendChild(el('span', 'font-size:8px;font-weight:800;padding:1px 4px;border-radius:3px;background:' + rsnBg + ';color:#fff;flex-shrink:0;', String(x.reason || 'SHORT')));
      const rMid = el('div', 'font-family:Consolas,monospace;font-size:9.5px;font-weight:800;color:#991b1b;', (x.materialCode || '-') + (x.itemNo ? (' #' + x.itemNo) : '') + ': OBD ' + x.punchedQty + ' / Demand ' + x.demandQty + ' (-' + x.shortQty + 'b)');
      const rBot = el('div', 'display:flex;align-items:center;justify-content:space-between;gap:4px;');
      const tStr = x.at ? new Date(x.at).toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' }) : '';
      const noteEl = el('span', 'font-size:8.5px;color:#475569;flex:1;min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;', (tStr ? tStr + ' · ' : '') + (x.note || ''));
      noteEl.title = x.note || '';
      const btns = el('div', 'display:flex;align-items:center;gap:3px;flex-shrink:0;');
      if (x.salesOrder) {
        const goBtn = makeBtn('▶', '#e0f2fe', '#0369a1', async () => {
          const ok = await jumpToDemandSignalOrder(x.demandId || '', x.salesOrder || '');
          if (ok) hudActiveTab = 'run';
          else setStatus('SO ' + x.salesOrder + ' active queue me nahi mila.');
          syncHud();
        });
        goBtn.title = 'Queue me is SO par jump karein';
        goBtn.style.padding = '1px 5px';
        goBtn.style.fontSize = '8.5px';
        btns.appendChild(goBtn);
      }
      if (!x.ack) {
        const ackBtn = makeBtn('✓', '#dcfce7', '#166534', () => {
          x.ack = true;
          send({ type: 'ACK_VARIANCE_ENTRY', key: x.key });
          if (ui) ui.lastShortUiSig = '';
          syncHud();
        });
        ackBtn.title = 'Acknowledge alert';
        ackBtn.style.padding = '1px 5px';
        ackBtn.style.fontSize = '8.5px';
        btns.appendChild(ackBtn);
      }
      rBot.appendChild(noteEl);
      rBot.appendChild(btns);
      row.appendChild(rTop);
      row.appendChild(rMid);
      row.appendChild(rBot);
      ui.shortTableList.appendChild(row);
    });
  }

  function syncHud() {
    if (!IS_TOP) return;
    const allowVisible = Boolean(currentState.hudOpen) && (IS_SAP_PAGE || Boolean(currentState.hudForce));
    if (!allowVisible) {
      if (hudEl) hudEl.style.display = 'none';
      return;
    }
    mountHudOnce();
    hudEl.style.display = 'flex';
    applyHudSize(currentState.hudSize);
    applyHudStyle(currentState.hudStyle);

    const job = getActiveJob();
    const isActRunHdr = Boolean(currentState.autoRun && currentState.autoRun.running);
    const curDateFilter = (ui.getActiveDateFilter && ui.getActiveDateFilter()) || 'ALL';
    const allPendingRowsNow = collectPendingOrderRows(curDateFilter);
    const varListNow = Array.isArray(currentState.varianceLog) ? currentState.varianceLog : [];
    const unackedVarCnt = varListNow.filter((x) => x && !x.ack).length;

    if (ui.tabRunBtn && ui.tabPendBtn && ui.tabShortBtn) {
      const thNow = (currentState.hudStyle && currentState.hudStyle.theme) || 'light';
      const isDarkHdr = thNow === 'dark' || thNow === 'high';
      const idleTxt = isDarkHdr ? '#cbd5e1' : '#475569';
      ui.tabRunBtn.style.background = hudActiveTab === 'run' ? (isDarkHdr ? '#1e293b' : '#f0fdfa') : 'transparent';
      ui.tabRunBtn.style.color = hudActiveTab === 'run' ? (isDarkHdr ? '#5eead4' : '#0f766e') : idleTxt;
      ui.tabRunBtn.style.borderBottomColor = hudActiveTab === 'run' ? '#0f766e' : 'transparent';
      ui.tabPendBtn.textContent = 'Pending (' + allPendingRowsNow.length + ')';
      ui.tabPendBtn.style.background = hudActiveTab === 'pending' ? (isDarkHdr ? '#1e293b' : '#eff6ff') : 'transparent';
      ui.tabPendBtn.style.color = hudActiveTab === 'pending' ? (isDarkHdr ? '#93c5fd' : '#1d4ed8') : (allPendingRowsNow.length > 0 ? (isDarkHdr ? '#93c5fd' : '#1e40af') : idleTxt);
      ui.tabPendBtn.style.borderBottomColor = hudActiveTab === 'pending' ? '#1d4ed8' : 'transparent';
      ui.tabShortBtn.textContent = 'Short (' + varListNow.length + ')';
      ui.tabShortBtn.style.background = hudActiveTab === 'short' ? (isDarkHdr ? '#450a0a' : '#fef2f2') : 'transparent';
      ui.tabShortBtn.style.color = hudActiveTab === 'short' ? (isDarkHdr ? '#fca5a5' : '#b91c1c') : (unackedVarCnt > 0 ? '#dc2626' : idleTxt);
      ui.tabShortBtn.style.borderBottomColor = (hudActiveTab === 'short' || unackedVarCnt > 0) ? '#dc2626' : 'transparent';
    }

    if (ui.varAlertBanner && ui.varAlertMsg) {
      if (lastVarianceAlert) {
        ui.varAlertBanner.style.display = 'flex';
        ui.varAlertMsg.textContent = '⚠ Kam Qty OBD (' + (lastVarianceAlert.obdNo || lastVarianceAlert.salesOrder) + '): ' + lastVarianceAlert.summary;
      } else if (unackedVarCnt > 0) {
        const latestV = varListNow.find((x) => x && !x.ack);
        ui.varAlertBanner.style.display = 'flex';
        ui.varAlertMsg.textContent = '⚠ ' + unackedVarCnt + ' Short/ATP alert(s) — ' + (latestV ? (latestV.vehicleNo + ' ' + latestV.materialCode + ' (' + latestV.punchedQty + '/' + latestV.demandQty + ')') : '');
      } else {
        ui.varAlertBanner.style.display = 'none';
      }
    }

    if (ui.statusBar) ui.statusBar.textContent = lastStatusMsg;
    if (ui.miniText && ui.miniPlayBtn) {
      ui.miniText.textContent = job
        ? ('SO ' + (job.order.salesOrder || '-') + ' · ' + (job.truck.vehicleNo || '-') + (isActRunHdr ? ' (Running)' : ''))
        : 'Queue Empty';
      ui.miniPlayBtn.textContent = isActRunHdr ? '■ Stop' : '▶ Run';
      ui.miniPlayBtn.style.background = isActRunHdr ? '#dc2626' : '#0f766e';
    }

    if (ui.pendingTabPane) ui.pendingTabPane.style.display = hudActiveTab === 'pending' ? 'flex' : 'none';
    if (ui.shortTabPane) ui.shortTabPane.style.display = hudActiveTab === 'short' ? 'flex' : 'none';
    syncPendingTabUi(curDateFilter);
    syncShortTabUi();

    if (hudActiveTab !== 'run') {
      ui.emptyMsg.style.display = 'none';
      ui.contentWrap.style.display = 'none';
      return;
    }

    if (!job) {
      ui.emptyMsg.style.display = 'block';
      ui.contentWrap.style.display = 'none';
      return;
    }
    ui.emptyMsg.style.display = 'none';
    ui.contentWrap.style.display = 'flex';

    const trucks = (currentState.queue && Array.isArray(currentState.queue.trucks)) ? currentState.queue.trucks : [];
    if (ui.dateFilterWrap && ui.dateSelect && trucks.length > 0) {
      const dateCounts = {};
      trucks.forEach((tr) => {
        const d = String(tr.dateIso || '').trim();
        if (d) dateCounts[d] = (dateCounts[d] || 0) + 1;
      });
      const uniqDates = Object.keys(dateCounts).sort().reverse();
      if (uniqDates.length >= 1) {
        ui.dateFilterWrap.style.display = 'flex';
        const dSig = uniqDates.map((d) => d + ':' + dateCounts[d]).join('|') + '::' + curDateFilter;
        if (ui.lastDateSelSig !== dSig) {
          ui.lastDateSelSig = dSig;
          while (ui.dateSelect.firstChild) ui.dateSelect.removeChild(ui.dateSelect.firstChild);
          const allOpt = document.createElement('option');
          allOpt.value = 'ALL';
          allOpt.textContent = 'All Dates (' + trucks.length + ' truck)';
          if (curDateFilter === 'ALL') allOpt.selected = true;
          ui.dateSelect.appendChild(allOpt);
          uniqDates.forEach((d) => {
            const opt = document.createElement('option');
            opt.value = d;
            opt.textContent = d + ' (' + dateCounts[d] + ' truck)';
            if (curDateFilter === d) opt.selected = true;
            ui.dateSelect.appendChild(opt);
          });
        }
      } else {
        ui.dateFilterWrap.style.display = 'none';
      }
    } else if (ui.dateFilterWrap) {
      ui.dateFilterWrap.style.display = 'none';
    }
    const skippedArrForDrop = Array.isArray(currentState.skippedLog) ? currentState.skippedLog : [];
    if (trucks.length > 0) {
      ui.demandSelWrap.style.display = 'flex';
      const ledgerSig = Object.keys(currentState.skuLedger || {}).map((k) => {
        const e = currentState.skuLedger[k];
        return k + ':' + (e ? (e.lastStatus + e.remainingQty) : '');
      }).join(',');
      const skipSig = skippedArrForDrop.map((s) => (s && s.salesOrder ? (s.salesOrder + ':' + (s.drCode || '') + ':' + (s.jobId || '')) : '')).join(',');
      const selSig = trucks.map((tr, i) => i + ':' + tr.demandId + ':' + (tr.dateIso || '') + ':' + (tr.orders || []).length).join('|') + '::' + ledgerSig + '::' + skipSig + '::' + curDateFilter + '::' + (currentState.cursor.truckIdx || 0);
      if (ui.lastDemandSelSig !== selSig) {
        ui.lastDemandSelSig = selSig;
        while (ui.demandSelect.firstChild) ui.demandSelect.removeChild(ui.demandSelect.firstChild);
        trucks.forEach((tr, ti) => {
          if (curDateFilter !== 'ALL' && String(tr.dateIso || '') !== curDateFilter && ti !== (currentState.cursor.truckIdx || 0)) return;
          const opt = document.createElement('option');
          opt.value = String(ti);
          const trOrders = tr.orders || [];
          const doneOrders = trOrders.filter((o, oi) => isJobFullyDoneInLedger({ ti, oi, truck: tr, order: o })).length;
          let balBags = 0;
          let skipCnt = 0;
          trOrders.forEach((o) => {
            if (skippedArrForDrop.some((sk) => isSkipEntryForJob(sk, tr.demandId, o.salesOrder, o.drCode, o.jobId))) {
              skipCnt += 1;
            }
            (o.lines || []).forEach((ln) => {
              const e = findLedgerEntryForLine({ truck: tr, order: o }, ln);
              if (e && !e.isSplitSlice && Number(e.remainingQty || 0) > 0.001) {
                balBags = Math.round((balBags + Number(e.remainingQty || 0)) * 100) / 100;
              }
            });
          });
          const totalOrders = trOrders.length;
          let suffix = '';
          if (balBags > 0) {
            suffix = ' [BAL ' + balBags + ']';
          } else if (skipCnt > 0) {
            suffix = ' [SKIP ' + skipCnt + ']';
          } else if (doneOrders > 0) {
            suffix = doneOrders >= totalOrders ? ' [DONE]' : ' [' + doneOrders + '/' + totalOrders + ' done]';
          } else {
            suffix = ' [PENDING]';
          }
          const dateTag = tr.dateIso ? ('[' + tr.dateIso.slice(5) + '] ') : '';
          const fullLabel = dateTag + tr.demandId + ' · ' + (tr.vehicleNo || 'TRUCK') + suffix;
          opt.textContent = fullLabel;
          opt.title = fullLabel;
          if (ti === (currentState.cursor.truckIdx || 0)) opt.selected = true;
          ui.demandSelect.appendChild(opt);
        });
      }
      ui.demandSelect.value = String(currentState.cursor.truckIdx || 0);
      const selOpt = ui.demandSelect.options[ui.demandSelect.selectedIndex];
      ui.demandSelect.title = selOpt ? selOpt.textContent : '';
    } else {
      ui.demandSelWrap.style.display = 'none';
    }
    if (ui.multiDemandBox && ui.multiDemandList && ui.multiDemandToggleBtn && ui.multiDemandRunQuickBtn) {
      const validDids = {};
      trucks.forEach((tr) => {
        const d = String((tr && tr.demandId) || '').trim().toUpperCase();
        if (d) validDids[d] = true;
      });
      Object.keys(selectedDemandIds).forEach((d) => {
        if (!validDids[d]) delete selectedDemandIds[d];
      });
      const pickedCnt = Object.keys(selectedDemandIds).filter((d) => selectedDemandIds[d]).length;
      ui.multiDemandToggleBtn.textContent = (multiDemandOpen ? '▾ ' : '☑ ') + 'Multi-Demand Run' + (pickedCnt > 0 ? ' (' + pickedCnt + ')' : '');
      ui.multiDemandRunQuickBtn.style.display = pickedCnt > 0 ? 'inline-block' : 'none';
      ui.multiDemandRunQuickBtn.textContent = '▶ Run Selected (' + pickedCnt + ')';
      ui.multiDemandBox.style.display = (multiDemandOpen && trucks.length > 0) ? 'flex' : 'none';
      if (multiDemandOpen && trucks.length > 0) {
        const mdSig = curDateFilter + '::' + Object.keys(selectedDemandIds).sort().join(',') + '::' + trucks.map((tr, i) => i + ':' + tr.demandId + ':' + (tr.orders || []).length).join('|') + '::' + Object.keys(currentState.skuLedger || {}).length;
        if (ui.lastMultiDemandSig !== mdSig) {
          ui.lastMultiDemandSig = mdSig;
          while (ui.multiDemandList.firstChild) ui.multiDemandList.removeChild(ui.multiDemandList.firstChild);
          trucks.forEach((tr, ti) => {
            if (curDateFilter !== 'ALL' && String(tr.dateIso || '') !== curDateFilter) return;
            const did = String(tr.demandId || '').trim().toUpperCase();
            if (!did) return;
            const trOrders = Array.isArray(tr.orders) ? tr.orders : [];
            const doneCnt = trOrders.filter((o, oi) => isJobFullyDoneInLedger({ ti, oi, truck: tr, order: o })).length;
            const statusLbl = doneCnt >= trOrders.length && trOrders.length > 0 ? 'DONE' : (doneCnt > 0 ? (doneCnt + '/' + trOrders.length) : 'PEND');
            const row = el('label', 'display:flex;align-items:center;gap:5px;padding:2px 4px;border-radius:4px;background:#fff;border:1px solid #bfdbfe;cursor:pointer;font-size:9.5px;color:#0f172a;');
            const chk = document.createElement('input');
            chk.type = 'checkbox';
            chk.checked = Boolean(selectedDemandIds[did]);
            chk.style.cssText = 'margin:0;cursor:pointer;';
            chk.addEventListener('change', () => {
              if (chk.checked) selectedDemandIds[did] = true;
              else delete selectedDemandIds[did];
              if (ui) ui.lastMultiDemandSig = '';
              syncHud();
            });
            const txt = el('span', 'flex:1;min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;font-weight:700;', (tr.vehicleNo || 'TRUCK') + ' · ' + did);
            const tag = el('span', 'font-size:8.5px;font-weight:800;padding:1px 4px;border-radius:3px;flex-shrink:0;' + (statusLbl === 'DONE' ? 'background:#dcfce7;color:#166534;' : 'background:#fef3c7;color:#92400e;'), statusLbl);
            row.appendChild(chk);
            row.appendChild(txt);
            row.appendChild(tag);
            ui.multiDemandList.appendChild(row);
          });
        }
      }
    }

    ui.vehText.textContent = job.truck.vehicleNo + ' · ' + (job.truck.colorCode || '—');
    const existingObd = getJobExistingObd(job);
    if (ui.dupBadge) {
      if (existingObd) {
        ui.dupBadge.style.display = 'inline-block';
        ui.dupBadge.textContent = 'OBD ' + existingObd;
        ui.dupBadge.title = 'Already punched OBD ' + existingObd;
      } else {
        ui.dupBadge.style.display = 'none';
      }
    }
    const dc = String(job.order.distChl || '');
    if (dc) {
      ui.dcBadge.style.display = 'inline-block';
      ui.dcBadge.textContent = 'DC ' + dc;
      ui.dcBadge.style.background = dc === '10' ? '#dbeafe' : (dc === '03' ? '#d1fae5' : '#e2e8f0');
      ui.dcBadge.style.color = dc === '10' ? '#1e40af' : (dc === '03' ? '#065f46' : '#334155');
      ui.dcBadge.style.borderColor = dc === '10' ? '#93c5fd' : (dc === '03' ? '#6ee7b7' : '#cbd5e1');
    } else {
      ui.dcBadge.style.display = 'none';
    }
    if (job.order.splitTotal && job.order.splitTotal > 1) {
      ui.splitBadge.style.display = 'inline-block';
      ui.splitBadge.textContent = 'OBD ' + (job.order.splitIndex || 1) + '/' + job.order.splitTotal;
    } else {
      ui.splitBadge.style.display = 'none';
    }
    ui.soTitle.textContent = 'SO ' + job.order.salesOrder + '  (' + (job.oi + 1) + '/' + job.truck.orders.length + ')';
    ui.partyTitle.textContent = (job.order.drCode ? job.order.drCode + ' · ' : '') + (job.order.partyName || '');
    const minItm = getMinDemandItemNo(job);
    ui.soMeta.textContent = (job.order.isPartialOrder
      ? 'PARTIAL · ' + job.order.lines.length + ' of ' + (job.order.sapTotalLinesOnOrder || job.order.lines.length) + ' lines · ' + job.order.totalQty + ' bags'
      : 'FULL · ' + job.order.lines.length + ' lines · ' + job.order.totalQty + ' bags') + (minItm > 10 ? ' · From #' + minItm : '');
    ui.soMeta.style.color = job.order.isPartialOrder ? '#b45309' : '#047857';

    if (ui.pipePills) {
      const ph = (currentState.autoRun && currentState.autoRun.running) ? String(currentState.autoRun.phase || '') : '';
      const scrNow = (Date.now() - latestScreen.ts < 2500) ? latestScreen.screen : '';
      let activeIdx = 0;
      if (ph === 'INIT' || ph === 'WAIT_OVW') activeIdx = 1;
      else if (ph === 'AT_OVW' || ph === 'WAIT_VERIFY') activeIdx = 2;
      else if (ph === 'WAIT_STEP3_READY' || ph === 'WAIT_HDR' || ph === 'AT_HDR' || ph === 'WAIT_PAUSE_PGI') activeIdx = 3;
      else if (ph === 'WAIT_PGI_ACK' || ph === 'WAIT_BACK') activeIdx = 4;
      else if (scrNow === 'INITIAL') activeIdx = 1;
      else if (scrNow === 'OVERVIEW' || scrNow === 'HEADER_TAB') activeIdx = 2;
      else if (scrNow === 'HEADER') activeIdx = 3;
      ['s1', 's2', 's3', 's4'].forEach((sid, idx) => {
        const pill = ui.pipePills[sid];
        if (!pill) return;
        const stepN = idx + 1;
        const doneStep = activeIdx > stepN;
        const curStep = activeIdx === stepN;
        pill.style.background = doneStep ? '#0f766e' : (curStep ? (stepN === 4 ? '#b45309' : '#1d4ed8') : '#f1f5f9');
        pill.style.color = (doneStep || curStep) ? '#ffffff' : '#475569';
        pill.style.borderColor = doneStep ? '#0d9488' : (curStep ? (stepN === 4 ? '#d97706' : '#1e40af') : '#cbd5e1');
      });
    }

    if (ui.progWrap) {
      const trOrders = (job.truck && Array.isArray(job.truck.orders)) ? job.truck.orders : [];
      const trTotal = trOrders.length;
      const trDone = trOrders.filter((o, oi) => isJobFullyDoneInLedger({ ti: job.ti, oi, truck: job.truck, order: o })).length;
      const isActRunning = Boolean(currentState.autoRun && currentState.autoRun.running);
      if (isActRunning && runProgress.totalToRun > 0) {
        ui.progWrap.style.display = 'flex';
        const doneN = Math.min(runProgress.completedCount || 0, runProgress.totalToRun);
        const pct = Math.max(4, Math.min(100, Math.round((doneN / runProgress.totalToRun) * 100)));
        const remN = Math.max(0, runProgress.totalToRun - doneN);
        const avgMs = doneN > 0 && runProgress.totalElapsedMs > 0 ? (runProgress.totalElapsedMs / doneN) : 0;
        const etaStr = (avgMs > 0 && remN > 0) ? (' · ETA ' + formatEtaClock(avgMs * remN)) : '';
        ui.progText.textContent = 'Run Progress: ' + doneN + '/' + runProgress.totalToRun + ' SO' + etaStr;
        ui.progFill.style.width = pct + '%';
      } else if (trTotal > 0) {
        ui.progWrap.style.display = 'flex';
        const pct = Math.max(0, Math.min(100, Math.round((trDone / trTotal) * 100)));
        ui.progText.textContent = 'Truck Progress: ' + trDone + '/' + trTotal + ' SO Done';
        ui.progFill.style.width = pct + '%';
      } else {
        ui.progWrap.style.display = 'none';
      }
    }

    if (ui.tallyRow && ui.tallyBadge && ui.tallyOrdersLbl) {
      const trTally = computeTruckTallyClient(job.truck);
      if (trTally.status === 'EMPTY') {
        ui.tallyRow.style.display = 'none';
      } else {
        ui.tallyRow.style.display = 'flex';
        if (trTally.status === 'MATCH') {
          ui.tallyBadge.textContent = '✓ Tally OK · ' + trTally.punchedQty + '/' + trTally.demandQty + ' CS';
          ui.tallyBadge.style.background = '#d1fae5';
          ui.tallyBadge.style.color = '#065f46';
          ui.tallyBadge.style.borderColor = '#10b981';
        } else if (trTally.status === 'SHORT') {
          ui.tallyBadge.textContent = '⚠ Short: -' + trTally.shortQty + ' CS (' + trTally.punchedQty + '/' + trTally.demandQty + ')';
          ui.tallyBadge.style.background = '#fef3c7';
          ui.tallyBadge.style.color = '#92400e';
          ui.tallyBadge.style.borderColor = '#f59e0b';
        } else {
          ui.tallyBadge.textContent = 'Tally: 0/' + trTally.demandQty + ' CS';
          ui.tallyBadge.style.background = '#e2e8f0';
          ui.tallyBadge.style.color = '#334155';
          ui.tallyBadge.style.borderColor = '#cbd5e1';
        }
        ui.tallyOrdersLbl.textContent = trTally.doneOrders + '/' + trTally.totalOrders + ' SO Done';
      }
    }

    // Split OBD Progress Chips (e.g. 3 OBDs for 1 SO -> shows ✓ DONE per OBD right after PGI!)
    if (ui.splitChipsWrap) {
      const isCurSplit = Boolean(job.order.splitTotal && job.order.splitTotal > 1);
      if (isCurSplit && job.truck && Array.isArray(job.truck.orders)) {
        const curSoNorm = normSoKeyClient(job.order.salesOrder);
        const siblings = [];
        job.truck.orders.forEach((o, oi) => {
          if (o && normSoKeyClient(o.salesOrder) === curSoNorm && Number(o.splitTotal || 1) > 1) {
            const sj = { ti: job.ti, oi, truck: job.truck, order: o };
            const sDone = isJobFullyDoneInLedger(sj);
            let sObd = '';
            const lns = Array.isArray(o.lines) ? o.lines : [];
            for (let li = 0; li < lns.length; li++) {
              const le = findLedgerEntryForLine(sj, lns[li]);
              if (le && Array.isArray(le.obds) && le.obds.length > 0) { sObd = le.obds[le.obds.length - 1]; break; }
            }
            siblings.push({ oi, o, sDone, sObd, active: oi === job.oi });
          }
        });
        if (siblings.length > 1) {
          ui.splitChipsWrap.style.display = 'flex';
          const chipSig = siblings.map((s) => s.oi + ':' + (s.sDone ? '1' : '0') + ':' + s.sObd + ':' + (s.active ? 'A' : 'I')).join('|');
          if (ui.lastSplitChipsSig !== chipSig) {
            ui.lastSplitChipsSig = chipSig;
            while (ui.splitChipsWrap.firstChild) ui.splitChipsWrap.removeChild(ui.splitChipsWrap.firstChild);
            siblings.forEach((sib) => {
              const nLines = Array.isArray(sib.o.lines) ? sib.o.lines.length : 0;
              const shortLbl = nLines === 1
                ? String((sib.o.lines[0] && sib.o.lines[0].materialCode) || '').replace(/^FG/, '')
                : (nLines + ' SKUs');
              const chipText = (sib.sDone ? '✓ ' : (sib.active ? '▶ ' : '○ ')) + 'OBD ' + (sib.o.splitIndex || 1) + '/' + (sib.o.splitTotal || siblings.length) + ' · ' + shortLbl + (sib.sDone ? ' DONE' : '');
              const bg = sib.sDone ? (sib.active ? '#059669' : '#d1fae5') : (sib.active ? '#1d4ed8' : '#e2e8f0');
              const fg = sib.sDone ? (sib.active ? '#fff' : '#065f46') : (sib.active ? '#fff' : '#334155');
              const chip = makeBtn(chipText, bg, fg, () => {
                lastVerifiedPlan = null;
                lastLineReport = [];
                activeSoLinesKey = '';
                currentState.cursor = { truckIdx: job.ti, orderIdx: sib.oi };
                send({ type: 'SET_CURSOR', cursor: currentState.cursor });
                syncHud();
              });
              chip.style.padding = '2px 5px';
              chip.style.fontSize = '8.5px';
              chip.style.borderRadius = '4px';
              chip.title = (sib.sDone ? 'PGI DONE' : 'Pending') + (sib.sObd ? (' · OBD ' + sib.sObd) : '') + ' — Click to switch';
              ui.splitChipsWrap.appendChild(chip);
            });
          }
        } else {
          ui.splitChipsWrap.style.display = 'none';
          ui.lastSplitChipsSig = '';
        }
      } else {
        ui.splitChipsWrap.style.display = 'none';
        ui.lastSplitChipsSig = '';
      }
    }

    const showMultiSplitPlanner = Boolean(job.order.lines && (isDc10Order(job.order) || job.order.lines.length >= 3) && (!job.order.splitTotal || job.order.splitTotal <= 1));
    const pendingDc10 = isDc10PendingConfirm(job);
    ui.dc10Box.style.display = (showMultiSplitPlanner || pendingDc10) ? 'flex' : 'none';
    if (showMultiSplitPlanner || pendingDc10) {
      const jk = getJobKey(job);
      const draft = dc10Draft[jk] || { count: 1, assign: {}, qtySplits: [] };
      const cnt = Number(draft.count || 1);
      const isSingleLine = Boolean(job.order.lines && job.order.lines.length === 1);
      const linesNow = Array.isArray(job.order.lines) ? job.order.lines : [];
      ui.dc10Btns.forEach((b, i) => {
        const active = (i + 1) === cnt;
        b.style.background = active ? '#b45309' : '#fff';
        b.style.color = active ? '#fff' : '#92400e';
        b.style.borderColor = active ? '#92400e' : '#f59e0b';
      });
      const autoPlan = computeAutoDc10SplitPlan(job.order);
      if (ui.dc10PresetBtn) {
        if (autoPlan) {
          ui.dc10PresetBtn.style.display = 'block';
          ui.dc10PresetBtn.style.background = '#4338ca';
          ui.dc10PresetBtn.style.color = '#fff';
          ui.dc10PresetBtn.textContent = '⚡ Apply DC 10 Rule: ' + autoPlan.summary + ' (' + autoPlan.splitTotal + ' OBDs)';
        } else if (linesNow.length >= 3) {
          ui.dc10PresetBtn.style.display = 'block';
          ui.dc10PresetBtn.style.background = '#fef3c7';
          ui.dc10PresetBtn.style.color = '#92400e';
          ui.dc10PresetBtn.textContent = 'Manual Preset: 2 Solo + ' + (linesNow.length - 2) + ' Combined (3 OBDs)';
        } else {
          ui.dc10PresetBtn.style.display = 'none';
        }
      }
      if (isSingleLine && cnt >= 2) {
        ui.dc10QtyRow.style.display = 'flex';
        const sigQ = jk + ':' + cnt;
        if (ui.lastDc10QtySig !== sigQ) {
          ui.lastDc10QtySig = sigQ;
          while (ui.dc10QtyRow.firstChild) ui.dc10QtyRow.removeChild(ui.dc10QtyRow.firstChild);
          for (let qIdx = 0; qIdx < cnt; qIdx++) {
            const wrapQ = el('div', 'display:flex;align-items:center;gap:2px;font-size:9.5px;font-weight:700;color:#92400e;');
            wrapQ.appendChild(el('span', '', 'OBD' + (qIdx + 1) + ':'));
            const qInp = document.createElement('input');
            qInp.type = 'number';
            qInp.min = '0';
            qInp.step = 'any';
            qInp.value = String((draft.qtySplits && draft.qtySplits[qIdx]) != null ? draft.qtySplits[qIdx] : '');
            qInp.style.cssText = 'width:46px;border:1px solid #d97706;border-radius:4px;padding:1px 3px;font-size:10px;font-family:Consolas,monospace;font-weight:700;text-align:right;background:#fff;color:#0f172a;';
            qInp.addEventListener('input', () => {
              const arr = Array.isArray(draft.qtySplits) ? draft.qtySplits.slice() : [];
              arr[qIdx] = Number(qInp.value) || 0;
              draft.qtySplits = arr;
              dc10Draft[jk] = draft;
            });
            wrapQ.appendChild(qInp);
            ui.dc10QtyRow.appendChild(wrapQ);
          }
        }
      } else {
        ui.dc10QtyRow.style.display = 'none';
        ui.lastDc10QtySig = '';
      }
      ui.dc10ApplyBtn.style.display = cnt >= 2 ? 'block' : 'none';
      if (cnt >= 2) {
        if (isSingleLine) {
          ui.dc10Hint.textContent = 'Har OBD ke bags bharein (e.g. 100 + 100), phir Confirm dabayein.';
        } else {
          const counts = [];
          for (let b = 0; b < cnt; b++) counts.push(0);
          linesNow.forEach((ln, idx) => {
            const ak = getSplitAssignKey(ln, idx);
            const mk = normMat(ln.materialCode);
            const bv = Number(draft.assign[ak] || draft.assign[mk]);
            const bi = (bv >= 1 && bv <= cnt) ? (bv - 1) : (cnt - 1);
            counts[bi] += 1;
          });
          const planStr = counts.map((c, idx) => 'OBD' + (idx + 1) + '(' + c + ')').join(' + ');
          ui.dc10Hint.textContent = 'Plan: ' + planStr + ' — Neeche change kar sakte hain, phir Confirm dabayein.';
        }
      } else if (autoPlan) {
        ui.dc10Hint.textContent = 'Nestle DC 10 Rule ready: ' + autoPlan.summary + ' — RUN AUTO par automatically alag-alag banega!';
      } else {
        ui.dc10Hint.textContent = 'Nestle DC 10 Rule SKUs: ' + getDc10SepPatternsClient().join(', ') + ' (solo OBD, baaki sab 1 combined OBD).';
      }
    }

    const activePol = currentState.stockPolicy || 'take_atp';
    strictMatchMode = (activePol === 'strict');
    Object.keys(ui.policyBtns).forEach((pid) => {
      const pb = ui.policyBtns[pid];
      const active = pid === activePol;
      pb.style.background = active ? (pid === 'strict' ? '#0f172a' : (pid === 'skip_short' ? '#b45309' : '#0f766e')) : '#f8fafc';
      pb.style.color = active ? '#fff' : '#334155';
      pb.style.borderColor = active ? '#0f172a' : 'rgba(15,23,42,0.18)';
    });

    const running = Boolean(currentState.autoRun && currentState.autoRun.running);
    const pausePgiOn = Boolean(currentState.pauseBeforePgi);
    const saveObdOn = Boolean(currentState.saveObdOnly);
    ui.autoBtn.textContent = running
      ? '■ STOP Auto-Run (Esc)'
      : (pendingDc10
        ? 'Confirm Multi-OBD Split Pehle'
        : (saveObdOn
          ? (pausePgiOn ? '▶ RUN AUTO (Verify → Pause @ Save)' : '▶ RUN AUTO (Match → Split/Pick → Save OBD)')
          : (pausePgiOn ? '▶ RUN AUTO (Verify → Pause @ PGI)' : '▶ RUN AUTO (Match → Split/Pick → PGI)')));
    ui.autoBtn.style.background = running ? '#dc2626' : (pendingDc10 ? '#94a3b8' : (saveObdOn ? '#0369a1' : '#0f766e'));
    if (ui.step4Btn) {
      ui.step4Btn.textContent = saveObdOn ? '4. Save OBD (No PGI)' : '4. Post Goods Issue';
      ui.step4Btn.style.background = saveObdOn ? '#0369a1' : '#b45309';
    }
    if (ui.qRunBtn) {
      ui.qRunBtn.textContent = running ? '■ STOP' : '▶ Run';
      ui.qRunBtn.style.background = running ? '#dc2626' : (pendingDc10 ? '#94a3b8' : '#0f766e');
    }
    if (ui.qStopSoBtn) {
      ui.qStopSoBtn.textContent = stopAfterCurrentSo ? '⏹ Armed' : '⏹ @SO';
      ui.qStopSoBtn.style.background = stopAfterCurrentSo ? '#d97706' : (running ? '#334155' : '#64748b');
    }
    if (ui.hdrStopBtn) {
      ui.hdrStopBtn.style.background = running ? '#dc2626' : '#475569';
      ui.hdrStopBtn.style.borderColor = running ? '#fecaca' : '#64748b';
      ui.hdrStopBtn.style.opacity = running ? '1' : '0.8';
    }
    if (ui.stopAfterBtn) {
      ui.stopAfterBtn.style.display = running ? 'block' : 'none';
      ui.stopAfterBtn.textContent = stopAfterCurrentSo
        ? '⏹ Stopping After Current SO (Click to Cancel)'
        : '⏹ Stop After Current SO';
      ui.stopAfterBtn.style.background = stopAfterCurrentSo ? '#d97706' : '#475569';
    }

    rebuildLineChecklist(job);

    const rKey = lastLineReport.map((r) => r.mat + r.qty + r.state).join('|');
    if (ui.lastReportKey !== rKey) {
      ui.lastReportKey = rKey;
      if (lastLineReport.length > 0) {
        ui.reportBox.style.display = 'block';
        ui.reportBox.textContent = lastLineReport.map((r) => r.mat + ' | Qty ' + r.qty + ' | ' + r.state).join('\\n');
      } else {
        ui.reportBox.style.display = 'none';
        ui.reportBox.textContent = '';
      }
    }

    ui.statusBar.textContent = lastStatusMsg;
    ui.forceBtn.style.display = (!running && lastStopWasStock) ? 'block' : 'none';

    const skipOn = currentState.skipOnError !== false;
    ui.skipErrToggleBtn.textContent = skipOn ? 'Auto-Skip Err: ON' : 'Auto-Skip Err: OFF';
    ui.skipErrToggleBtn.style.background = skipOn ? '#047857' : '#475569';
    ui.skipErrToggleBtn.style.color = '#fff';
    ui.skipErrToggleBtn.style.borderColor = skipOn ? '#065f46' : '#334155';

    const ignoreDoneOn = currentState.ignoreDoneSku !== false;
    ui.ignoreDoneToggleBtn.textContent = ignoreDoneOn ? 'Ignore Done: ON' : 'Ignore Done: OFF';
    ui.ignoreDoneToggleBtn.style.background = ignoreDoneOn ? '#1d4ed8' : '#475569';
    ui.ignoreDoneToggleBtn.style.color = '#fff';
    ui.ignoreDoneToggleBtn.style.borderColor = ignoreDoneOn ? '#1e40af' : '#334155';

    if (ui.pauseShortBtn) {
      const pauseShortOn = Boolean(currentState.pauseOnShort);
      ui.pauseShortBtn.textContent = pauseShortOn ? '⚠ Pause on Short/ATP: ON (Verify First)' : '⚠ Pause on Short/ATP: OFF (Auto ATP)';
      ui.pauseShortBtn.style.background = pauseShortOn ? '#dc2626' : '#475569';
      ui.pauseShortBtn.style.color = '#fff';
      ui.pauseShortBtn.style.borderColor = pauseShortOn ? '#991b1b' : '#334155';
    }

    ui.pausePgiBtn.textContent = pausePgiOn
      ? (saveObdOn ? '⏸ Pause @ Save: ON (Verify First · Saved)' : '⏸ Pause @ PGI: ON (Verify First · Saved)')
      : (saveObdOn ? '⏸ Pause @ Save: OFF (Auto Save · Saved)' : '⏸ Pause @ PGI: OFF (Full Auto · Saved)');
    ui.pausePgiBtn.style.background = pausePgiOn ? '#b45309' : '#475569';
    ui.pausePgiBtn.style.color = '#fff';
    ui.pausePgiBtn.style.borderColor = pausePgiOn ? '#92400e' : '#334155';

    if (ui.saveObdBtn) {
      ui.saveObdBtn.textContent = saveObdOn
        ? '💾 OBD Save (No PGI): ON (Saved)'
        : '💾 OBD Save (No PGI): OFF (Auto PGI)';
      ui.saveObdBtn.style.background = saveObdOn ? '#0369a1' : '#475569';
      ui.saveObdBtn.style.color = '#fff';
      ui.saveObdBtn.style.borderColor = saveObdOn ? '#075985' : '#334155';
    }

    const bsPlusOn = currentState.batchSplitMode === 'with_picking_plus';
    ui.batchModeBtn.textContent = bsPlusOn
      ? 'Batch Split: + Picking Expand (Saved)'
      : 'Batch Split: Simple · No + (Saved)';
    ui.batchModeBtn.style.background = bsPlusOn ? '#4338ca' : '#0f766e';
    ui.batchModeBtn.style.color = '#fff';
    ui.batchModeBtn.style.borderColor = bsPlusOn ? '#3730a3' : '#115e59';

    if (ui.nextTruckBtn) {
      const autoNextOn = Boolean(currentState.autoContinueTruck);
      ui.nextTruckBtn.textContent = autoNextOn
        ? '🚛 Truck End: Auto Next Truck (Non-Stop)'
        : '🛑 Truck End: Pause After Truck (Safe)';
      ui.nextTruckBtn.style.background = autoNextOn ? '#7c3aed' : '#475569';
      ui.nextTruckBtn.style.color = '#fff';
    }

    if (ui.speedBtns) {
      const spCur = (currentState.speedProfile === 'turbo' || currentState.speedProfile === 'slow') ? currentState.speedProfile : 'sync';
      Object.keys(ui.speedBtns).forEach((k) => {
        const sb = ui.speedBtns[k];
        const act = k === spCur;
        sb.style.background = act ? (k === 'sync' ? '#0f766e' : (k === 'slow' ? '#b45309' : '#0f172a')) : '#f8fafc';
        sb.style.color = act ? '#fff' : '#334155';
        sb.style.borderColor = act ? '#0f172a' : 'rgba(15,23,42,0.18)';
      });
    }

    if (ui.alertsBtn) {
      const alertsOn = currentState.soundAlerts !== false;
      ui.alertsBtn.textContent = alertsOn ? '🔔 Sound + Desktop Alerts: ON (Saved)' : '🔕 Sound + Desktop Alerts: OFF';
      ui.alertsBtn.style.background = alertsOn ? '#0f766e' : '#475569';
      ui.alertsBtn.style.color = '#fff';
    }

    const activeDid = String((job.truck && job.truck.demandId) || '').trim().toUpperCase();
    const reObdMapNow = currentState.reObdDemands || {};
    const newOrderMapNow = currentState.newOrderAlerts || {};
    const activeReSig = reObdMapNow[activeDid] || null;
    const anyReKey = activeReSig ? activeDid : (Object.keys(reObdMapNow)[0] || '');
    const showReSig = activeReSig || (anyReKey ? reObdMapNow[anyReKey] : null);
    const activeNewSig = newOrderMapNow[activeDid] || null;
    const anyNewKey = activeNewSig ? activeDid : (Object.keys(newOrderMapNow)[0] || '');
    const showNewSig = activeNewSig || (anyNewKey ? newOrderMapNow[anyNewKey] : null);

    if (ui.reObdDemandBtn) {
      const isReActiveBtn = Boolean(activeReSig || manualReObdDemands[activeDid]);
      ui.reObdDemandBtn.textContent = isReActiveBtn ? '⚡ Re-OBD Ready' : 'Re-OBD';
      ui.reObdDemandBtn.style.background = isReActiveBtn ? '#f59e0b' : '#fef3c7';
      ui.reObdDemandBtn.style.color = isReActiveBtn ? '#ffffff' : '#92400e';
      ui.reObdDemandBtn.style.borderColor = isReActiveBtn ? '#b45309' : '#f59e0b';
      ui.reObdDemandBtn.title = isReActiveBtn
        ? 'Re-OBD ACTIVE! Cancel/Update hua — Done-Line lock reset ke liye click karein'
        : 'Sirf is Demand ka Done/Balance memory reset karein (cancelled/reversed OBD re-punch ke liye)';
    }

    if (ui.actionBannerWrap) {
      const showAnyBanner = Boolean(showReSig || showNewSig);
      ui.actionBannerWrap.style.display = showAnyBanner ? 'flex' : 'none';
      if (ui.reObdBanner && ui.reObdMsg) {
        if (showReSig) {
          ui.reObdBanner.style.display = 'flex';
          ui.reObdMsg.textContent = '🔄 Re-OBD Ready · ' + (showReSig.vehicleNo || showReSig.demandId || anyReKey) + (showReSig.reason ? (' — ' + showReSig.reason) : ' (OBD Cancelled / Demand Updated)');
        } else {
          ui.reObdBanner.style.display = 'none';
        }
      }
      if (ui.newOrderBanner && ui.newOrderMsg) {
        if (showNewSig) {
          ui.newOrderBanner.style.display = 'flex';
          ui.newOrderMsg.textContent = '✨ Naya Party / Order · ' + (showNewSig.vehicleNo || showNewSig.demandId || anyNewKey) + (showNewSig.salesOrder ? (' · SO ' + showNewSig.salesOrder) : '') + (showNewSig.reason ? (' (' + showNewSig.reason + ')') : '');
        } else {
          ui.newOrderBanner.style.display = 'none';
        }
      }
    }

    const balGroups = getBalanceGroupsFromLedger();
    if (balGroups.length > 0) {
      let totalBalOrders = 0;
      let totalBalBags = 0;
      balGroups.forEach((tg) => {
        totalBalOrders += tg.orders.length;
        totalBalBags = Math.round((totalBalBags + tg.totalRemainingBags) * 100) / 100;
      });
      ui.balWrap.style.display = 'flex';
      ui.balTitle.textContent = 'Force-OBD Balance: ' + balGroups.length + ' Trk · ' + totalBalOrders + ' SO (' + totalBalBags + ' bags)';
      const balSig = balGroups.map((tg) => tg.demandId + ':' + tg.totalRemainingBags + '[' + tg.orders.map((og) => og.salesOrder + ':' + og.lines.map((l) => l.materialCode + '=' + l.remainingQty).join(',')).join(';') + ']').join('|');
      if (ui.lastBalUiSig !== balSig) {
        ui.lastBalUiSig = balSig;
        while (ui.balList.firstChild) ui.balList.removeChild(ui.balList.firstChild);
        balGroups.forEach((tg) => {
          const trCard = el('div', 'background:#fff;border:1px solid #fcd34d;border-radius:4px;padding:3px 5px;display:flex;flex-direction:column;gap:2px;', '');
          const trTop = el('div', 'display:flex;align-items:center;justify-content:space-between;gap:4px;', '');
          const trTitle = el('span', 'font-size:9px;font-weight:800;color:#92400e;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;flex:1;min-width:0;', (tg.vehicleNo || tg.demandId) + ' (' + tg.demandId + ') · ' + tg.totalRemainingBags + ' bags');
          const trActions = el('div', 'display:flex;align-items:center;gap:3px;flex-shrink:0;', '');
          const doneTrBtn = makeBtn('✓ Done', '#dcfce7', '#166534', () => {
            markDemandDoneBotOnly(tg.demandId, tg.vehicleNo || '', null);
          });
          doneTrBtn.title = 'Sirf BOT me complete mark karein (manual billing ho chuka ho — App data untouched)';
          doneTrBtn.style.padding = '1px 5px';
          doneTrBtn.style.fontSize = '8.5px';
          doneTrBtn.style.flexShrink = '0';
          const runTrBtn = makeBtn('Run Trk', '#b45309', '#fff', () => {
            void startBalanceSweepRun(tg.demandId);
          });
          runTrBtn.style.padding = '1px 5px';
          runTrBtn.style.fontSize = '8.5px';
          runTrBtn.style.flexShrink = '0';
          trActions.appendChild(doneTrBtn);
          trActions.appendChild(runTrBtn);
          trTop.appendChild(trTitle);
          trTop.appendChild(trActions);
          trCard.appendChild(trTop);

          tg.orders.forEach((og) => {
            const ordRow = el('div', 'border-top:1px dashed #fde68a;padding-top:2px;display:flex;flex-direction:column;gap:1px;', '');
            const ordTop = el('div', 'display:flex;align-items:center;justify-content:space-between;gap:4px;', '');
            const ordLbl = el('span', 'font-family:Consolas,monospace;font-size:8.5px;font-weight:700;color:#0f172a;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;', 'SO ' + (og.salesOrder || '-') + (og.partyName ? (' · ' + og.partyName.slice(0, 18)) : '') + ' (' + og.remainingBags + 'b)');
            const loadOrdBtn = makeBtn('Load', '#e0f2fe', '#0369a1', async () => {
              currentState.ignoreDoneSku = true;
              send({ type: 'SET_IGNORE_DONE_SKU', enabled: true });
              const ok = await jumpToDemandSignalOrder(tg.demandId, og.salesOrder);
              if (ok) {
                setStatus('Loaded Balance SO ' + og.salesOrder + ' (' + (tg.vehicleNo || tg.demandId) + ') — sirf baki qty banega!');
              }
            });
            loadOrdBtn.style.padding = '1px 4px';
            loadOrdBtn.style.fontSize = '8px';
            loadOrdBtn.style.flexShrink = '0';
            ordTop.appendChild(ordLbl);
            ordTop.appendChild(loadOrdBtn);
            ordRow.appendChild(ordTop);
            const skuLineTxt = og.lines.map((ln) => String(ln.materialCode || '') + ':' + ln.remainingQty + '/' + ln.demandQty).join('  |  ');
            ordRow.appendChild(el('div', 'font-family:Consolas,monospace;font-size:8px;color:#78350f;word-break:break-word;', skuLineTxt));
            trCard.appendChild(ordRow);
          });
          ui.balList.appendChild(trCard);
        });
      }
    } else {
      ui.balWrap.style.display = 'none';
      ui.lastBalUiSig = '';
      while (ui.balList.firstChild) ui.balList.removeChild(ui.balList.firstChild);
    }

    const skippedArr = Array.isArray(currentState.skippedLog) ? currentState.skippedLog : [];
    const skipUiKey = skippedArr.map((x) => (x.demandId || '') + ':' + (x.salesOrder || '') + ':' + (x.drCode || '') + ':' + (x.jobId || '') + ':' + (x.reason || '')).join('|');
    if (skippedArr.length > 0) {
      ui.skippedWrap.style.display = 'flex';
      ui.skippedTitle.textContent = 'Skipped Orders (' + skippedArr.length + ')';
      if (ui.lastSkipUiKey !== skipUiKey) {
        ui.lastSkipUiKey = skipUiKey;
        while (ui.skippedList.firstChild) ui.skippedList.removeChild(ui.skippedList.firstChild);
        skippedArr.forEach((x) => {
          const row = el('div', 'display:flex;align-items:center;justify-content:space-between;gap:4px;padding:2px 0;border-bottom:1px dashed #fecaca;', '');
          const txt = el('span', 'flex:1;min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;', (x.salesOrder || '-') + (x.drCode ? ' [' + x.drCode + ']' : '') + ': ' + (x.reason || ''));
          txt.title = (x.demandId ? x.demandId + ' · ' : '') + (x.salesOrder || '-') + (x.drCode ? ' [' + x.drCode + ']' : '') + ': ' + (x.reason || '');
          const retryBtn = makeBtn('Retry', '#fee2e2', '#991b1b', () => {
            const q = currentState.queue;
            if (!q || !Array.isArray(q.trucks)) return;
            const wantSo = normSoKeyClient(x.salesOrder);
            const wantDid = String(x.demandId || '').trim().toUpperCase();
            const wantDr = String(x.drCode || '').trim().toUpperCase();
            const wantJobId = String(x.jobId || '').trim().toUpperCase();
            let found = null;
            for (let ti = 0; ti < q.trucks.length && !found; ti++) {
              const tr = q.trucks[ti];
              if (wantDid && String(tr.demandId || '').trim().toUpperCase() !== wantDid) continue;
              const ords = tr.orders || [];
              for (let oi = 0; oi < ords.length; oi++) {
                if (isSkipEntryForJob(x, tr.demandId, ords[oi].salesOrder, ords[oi].drCode, ords[oi].jobId)) {
                  found = { ti, oi };
                  break;
                }
              }
            }
            if (!found && wantSo && !wantDr && !wantJobId) {
              for (let ti = 0; ti < q.trucks.length && !found; ti++) {
                const ords = q.trucks[ti].orders || [];
                for (let oi = 0; oi < ords.length; oi++) {
                  if (normSoKeyClient(ords[oi].salesOrder) === wantSo) {
                    found = { ti, oi };
                    break;
                  }
                }
              }
            }
            if (!found) {
              setStatus('SO ' + (x.salesOrder || '') + ' abhi queue me nahi mila — App se Sync ya Send & Copy Q karein.');
              return;
            }
            lastVerifiedPlan = null;
            lastLineReport = [];
            lastStopWasStock = false;
            activeSoLinesKey = '';
            currentState.cursor = found;
            send({ type: 'SET_CURSOR', cursor: found });
            setStatus('Loaded Skipped SO ' + x.salesOrder + ' — RUN AUTO dabayein.');
            syncHud();
          });
          retryBtn.style.padding = '1px 5px';
          retryBtn.style.fontSize = '8.5px';
          retryBtn.style.flexShrink = '0';
          row.appendChild(txt);
          row.appendChild(retryBtn);
          ui.skippedList.appendChild(row);
        });
      }
    } else {
      ui.skippedWrap.style.display = 'none';
      if (ui.lastSkipUiKey) {
        ui.lastSkipUiKey = '';
        while (ui.skippedList.firstChild) ui.skippedList.removeChild(ui.skippedList.firstChild);
      }
    }

    const logCount = (currentState.log || []).length;
    const skipCount = skippedArr.length;
    if (logCount > 0 || skipCount > 0) {
      ui.obdRow.style.display = 'flex';
      ui.copyObdBtn.style.display = logCount > 0 ? 'inline-block' : 'none';
      ui.copyObdBtn.textContent = 'Copy ' + logCount + ' OBD(s)';
    } else {
      ui.obdRow.style.display = 'none';
    }
  }

  async function advanceCursorSynced(nextCursor) {
    resetStepBarrier();
    lastVerifiedPlan = null;
    lastLineReport = [];
    lastStopWasStock = false;
    activeSoLinesKey = '';
    lastCapturedObd = '';
    lastVerifiedVehJobKey = '';
    readyForNewObdCapture = false;
    localSaveClickedAt = 0;
    latestScreen.openId = null;
    latestScreen.savedBannerTs = 0;
    latestScreen.savedObd = '';
    latestScreen.savedJobKey = '';
    pgiLock = { jobKey: '', clicked: false, clickedAt: 0, stableInitCount: 0, obdNo: '' };
    lastCursorLocalTs = Date.now();
    currentState.cursor = { truckIdx: Number(nextCursor.truckIdx || 0), orderIdx: Number(nextCursor.orderIdx || 0) };
    syncHud();
    await send({ type: 'SET_CURSOR', cursor: currentState.cursor });
    return currentState.cursor;
  }

  async function stepOrder(delta) {
    const q = currentState.queue;
    if (!q || !q.trucks || q.trucks.length === 0) return null;
    let ti = currentState.cursor.truckIdx || 0;
    let oi = (currentState.cursor.orderIdx || 0) + delta;
    if (oi >= q.trucks[ti].orders.length) {
      if (ti + 1 < q.trucks.length) { ti += 1; oi = 0; }
      else { oi = q.trucks[ti].orders.length - 1; }
    } else if (oi < 0) {
      if (ti > 0) { ti -= 1; oi = q.trucks[ti].orders.length - 1; }
      else { oi = 0; }
    }
    return await advanceCursorSynced({ truckIdx: ti, orderIdx: oi });
  }

  function enableDrag(handle, box) {
    let dragging = false, sx = 0, sy = 0, bx = 0, by = 0, moved = false;
    handle.addEventListener('mousedown', (e) => {
      if (e.target.tagName === 'BUTTON') return;
      dragging = true;
      moved = false;
      const r = box.getBoundingClientRect();
      sx = e.clientX; sy = e.clientY; bx = r.left; by = r.top;
      box.style.right = 'auto';
      box.style.left = bx + 'px';
      box.style.top = by + 'px';
      e.preventDefault();
    });
    window.addEventListener('mousemove', (e) => {
      if (!dragging) return;
      moved = true;
      box.style.left = Math.max(4, Math.min(window.innerWidth - 80, bx + (e.clientX - sx))) + 'px';
      box.style.top = Math.max(4, Math.min(window.innerHeight - 40, by + (e.clientY - sy))) + 'px';
    });
    window.addEventListener('mouseup', () => {
      if (!dragging) return;
      dragging = false;
      if (moved) {
        const posLeft = Math.round(parseFloat(box.style.left) || 0);
        const posTop = Math.round(parseFloat(box.style.top) || 0);
        currentState.hudStyle = Object.assign({}, currentState.hudStyle || {}, { posLeft, posTop });
        send({ type: 'SET_HUD_STYLE', style: currentState.hudStyle });
      }
    });
  }

  let lastAutoPullTs = 0;
  let autoPullInFlight = false;
  async function tryAutoPullQueue(force) {
    if (!IS_TOP || autoPullInFlight) return false;
    const now = Date.now();
    if (!force && now - lastAutoPullTs < 3000) return false;
    lastAutoPullTs = now;
    autoPullInFlight = true;
    try {
      const res = await send({ type: 'PULL_QUEUE_FROM_APP', force: Boolean(force) });
      if (res && res.ok && res.queue) {
        if (res.changed === false && !force) {
          return false;
        }
        currentState.queue = res.queue;
        if (force) {
          const focusDid = res.queue.focusDemandId ? String(res.queue.focusDemandId).trim().toUpperCase() : '';
          let fTi = 0;
          if (focusDid && Array.isArray(res.queue.trucks)) {
            const idx = res.queue.trucks.findIndex((tr) => String((tr && tr.demandId) || '').trim().toUpperCase() === focusDid);
            if (idx >= 0) fTi = idx;
          }
          currentState.cursor = { truckIdx: fTi, orderIdx: 0 };
        }
        setStatus('Live Synced: ' + (res.queue.trucks ? res.queue.trucks.length : 0) + ' demand(s) from GaadiDispatch.');
        syncHud();
        return true;
      }
      if (force) {
        const hasLiveQueue = Boolean(currentState.queue && Array.isArray(currentState.queue.trucks) && currentState.queue.trucks.length > 0);
        if (!hasLiveQueue) {
          try {
            const raw = await navigator.clipboard.readText();
            const data = JSON.parse(raw);
            if (data && data.app === 'GaadiDispatch-Fiori-VL01N' && Array.isArray(data.trucks) && data.trucks.length > 0) {
              await send({ type: 'SET_QUEUE', payload: data, autoOpenSap: false, replaceAll: true });
              setStatus('Clipboard se backup queue load hui (' + data.trucks.length + ' demand).');
              await refreshState();
              return true;
            }
          } catch (e) {}
        }
        setStatus(hasLiveQueue ? 'App tab open nahi mila — current queue safe hai.' : 'GaadiDispatch App tab open karein (auto-sync active).');
      }
      return false;
    } finally {
      autoPullInFlight = false;
    }
  }

  async function refreshState() {
    const st = await send({ type: 'GET_STATE' });
    if (st) {
      if (IS_TOP && IS_SAP_PAGE) {
        const localAr = currentState.autoRun;
        const remoteAr = st.autoRun;
        const keepLocalAr = localAr && (Date.now() < manualStopGuardUntil || !remoteAr || Number(localAr.ts || 0) > Number(remoteAr.ts || 0));
        const isLocalAuto = Boolean(((localAr && localAr.running) || (remoteAr && remoteAr.running)) && Date.now() >= manualStopGuardUntil);
        const keepLocalCursor = lastCursorLocalTs > 0 && (isLocalAuto || (Date.now() - lastCursorLocalTs < 6000));
        const savedAr = keepLocalAr ? localAr : remoteAr;
        const savedCursor = keepLocalCursor ? currentState.cursor : st.cursor;
        currentState = st;
        if (savedAr) currentState.autoRun = savedAr;
        if (Date.now() < manualStopGuardUntil && currentState.autoRun) {
          currentState.autoRun = Object.assign({}, currentState.autoRun, { running: false, phase: 'IDLE' });
        }
        if (savedCursor) currentState.cursor = savedCursor;
      } else {
        currentState = st;
      }
    }
    if (IS_TOP) {
      if (!IS_SAP_PAGE) {
        try {
          const rawP = localStorage.getItem('gd_vl01n_pause_before_pgi_mirror');
          if (rawP) {
            const parsedP = (rawP === '1' || rawP === 'true')
              ? { enabled: true, ts: 1 }
              : (rawP === '0' || rawP === 'false')
                ? { enabled: false, ts: 1 }
                : JSON.parse(rawP);
            if (parsedP && typeof parsedP === 'object') {
              const appTs = Number(parsedP.ts || 0);
              const extTs = Number(currentState.pauseBeforePgiTs || 0);
              if (appTs > extTs) {
                const want = Boolean(parsedP.enabled);
                if (want !== Boolean(currentState.pauseBeforePgi)) {
                  currentState.pauseBeforePgi = want;
                  currentState.pauseBeforePgiTs = appTs;
                  send({ type: 'SET_PAUSE_BEFORE_PGI', enabled: want, ts: appTs });
                }
              } else if (extTs > 0) {
                const extEnabled = Boolean(currentState.pauseBeforePgi);
                localStorage.setItem('gd_vl01n_pause_before_pgi_mirror', JSON.stringify({ enabled: extEnabled, ts: extTs }));
                window.postMessage({ source: 'GD_BOT_PAUSE_BEFORE_PGI', enabled: extEnabled, ts: extTs }, '*');
              }
            }
          } else if (Number(currentState.pauseBeforePgiTs || 0) > 0) {
            const extEnabled = Boolean(currentState.pauseBeforePgi);
            localStorage.setItem('gd_vl01n_pause_before_pgi_mirror', JSON.stringify({ enabled: extEnabled, ts: Number(currentState.pauseBeforePgiTs || 0) }));
            window.postMessage({ source: 'GD_BOT_PAUSE_BEFORE_PGI', enabled: extEnabled, ts: Number(currentState.pauseBeforePgiTs || 0) }, '*');
          }

          const rawS = localStorage.getItem('gd_vl01n_save_obd_only_mirror');
          if (rawS) {
            const parsedS = (rawS === '1' || rawS === 'true')
              ? { enabled: true, ts: 1 }
              : (rawS === '0' || rawS === 'false')
                ? { enabled: false, ts: 1 }
                : JSON.parse(rawS);
            if (parsedS && typeof parsedS === 'object') {
              const appTs = Number(parsedS.ts || 0);
              const extTs = Number(currentState.saveObdOnlyTs || 0);
              if (appTs > extTs) {
                const want = Boolean(parsedS.enabled);
                if (want !== Boolean(currentState.saveObdOnly)) {
                  currentState.saveObdOnly = want;
                  currentState.saveObdOnlyTs = appTs;
                  send({ type: 'SET_SAVE_OBD_ONLY', enabled: want, ts: appTs });
                }
              } else if (extTs > 0) {
                const extEnabled = Boolean(currentState.saveObdOnly);
                localStorage.setItem('gd_vl01n_save_obd_only_mirror', JSON.stringify({ enabled: extEnabled, ts: extTs }));
                window.postMessage({ source: 'GD_BOT_SAVE_OBD_ONLY', enabled: extEnabled, ts: extTs }, '*');
              }
            }
          } else if (Number(currentState.saveObdOnlyTs || 0) > 0) {
            const extEnabled = Boolean(currentState.saveObdOnly);
            localStorage.setItem('gd_vl01n_save_obd_only_mirror', JSON.stringify({ enabled: extEnabled, ts: Number(currentState.saveObdOnlyTs || 0) }));
            window.postMessage({ source: 'GD_BOT_SAVE_OBD_ONLY', enabled: extEnabled, ts: Number(currentState.saveObdOnlyTs || 0) }, '*');
          }

          const rawB = localStorage.getItem('gd_vl01n_batch_split_mode_v66_mirror');
          if (rawB) {
            const parsedB = (rawB === 'with_picking_plus' || rawB === 'button_only')
              ? { mode: rawB, ts: 1 }
              : JSON.parse(rawB);
            if (parsedB && typeof parsedB === 'object') {
              const appTs = Number(parsedB.ts || 0);
              const extTs = Number(currentState.batchSplitModeTs || 0);
              if (appTs > extTs) {
                const want = parsedB.mode === 'button_only' ? 'button_only' : 'with_picking_plus';
                if (want !== currentState.batchSplitMode) {
                  currentState.batchSplitMode = want;
                  currentState.batchSplitModeTs = appTs;
                  send({ type: 'SET_BATCH_SPLIT_MODE', mode: want, ts: appTs });
                }
              } else if (extTs > 0) {
                const extMode = currentState.batchSplitMode === 'button_only' ? 'button_only' : 'with_picking_plus';
                localStorage.setItem('gd_vl01n_batch_split_mode_v66_mirror', JSON.stringify({ mode: extMode, ts: extTs }));
                window.postMessage({ source: 'GD_BOT_BATCH_SPLIT_MODE', mode: extMode, ts: extTs }, '*');
              }
            }
          } else if (Number(currentState.batchSplitModeTs || 0) > 0) {
            const extMode = currentState.batchSplitMode === 'button_only' ? 'button_only' : 'with_picking_plus';
            localStorage.setItem('gd_vl01n_batch_split_mode_v66_mirror', JSON.stringify({ mode: extMode, ts: Number(currentState.batchSplitModeTs || 0) }));
            window.postMessage({ source: 'GD_BOT_BATCH_SPLIT_MODE', mode: extMode, ts: Number(currentState.batchSplitModeTs || 0) }, '*');
          }
          try {
            if (currentState.reObdDemands && typeof currentState.reObdDemands === 'object') {
              localStorage.setItem('gd_vl01n_reobd_demands_mirror', JSON.stringify(currentState.reObdDemands));
              window.postMessage({ source: 'GD_BOT_REOBD_DEMANDS', reObdDemands: currentState.reObdDemands }, '*');
            }
            if (currentState.newOrderAlerts && typeof currentState.newOrderAlerts === 'object') {
              localStorage.setItem('gd_vl01n_new_order_alerts_mirror', JSON.stringify(currentState.newOrderAlerts));
              window.postMessage({ source: 'GD_BOT_NEW_ORDER_ALERTS', newOrderAlerts: currentState.newOrderAlerts }, '*');
            }
          } catch (e2) {}
        } catch (e) {}
      }
      syncHud();
      if (IS_SAP_PAGE && !getActiveJob()) {
        void tryAutoPullQueue(false);
      }
      if (currentState.autoRun && currentState.autoRun.running) {
        ensureAutoTimer();
      }
    }
  }

  chrome.runtime.onMessage.addListener((msg, sender, sendResponse) => {
    if (!msg) return false;
    if (msg.type === 'FRAME_ACTION') {
      void handleFrameAction(msg.action, msg);
      return false;
    }
    if (msg.type === 'FRAME_REPORT' && IS_TOP) {
      handleFrameReport(msg);
      return false;
    }
    if (msg.type === 'READ_APP_LOCAL_QUEUE') {
      if (!IS_TOP) return false;
      const readQueue = () => {
        try {
          const raw = localStorage.getItem('gd_vl01n_latest_queue');
          if (!raw) return null;
          const parsed = JSON.parse(raw);
          if (parsed && parsed.queue && parsed.queue.app === 'GaadiDispatch-Fiori-VL01N' && Array.isArray(parsed.queue.trucks) && parsed.queue.trucks.length > 0) {
            return { ok: true, ts: Number(parsed.ts || 0), queue: parsed.queue };
          }
        } catch (e) {}
        return null;
      };
      const immediate = readQueue();
      if (immediate && !msg.force) {
        sendResponse(immediate);
        return false;
      }
      // Ask GaadiDispatch React app to refresh live queue when cache is empty or user explicitly clicked Sync
      try { window.postMessage({ source: 'GD_BOT_REQUEST_QUEUE' }, '*'); } catch (e) {}
      setTimeout(() => {
        const fresh = readQueue() || immediate;
        sendResponse(fresh || { ok: false });
      }, 450);
      return true;
    }
    if (msg.type === 'STATE_UPDATED') {
      if (msg.reason === 'queue' || msg.reason === 'clear_queue') {
        lineSelections = {};
        lineSelectionSigs = {};
        dc10Draft = {};
        activeSoLinesKey = '';
        lastLineReport = [];
        lastCapturedObd = '';
        punchedJobsThisRun = {};
        committedJobKeys = {};
        capturedObdsSeen = {};
        readyForNewObdCapture = false;
        if (msg.reason === 'clear_queue') {
          selectedPendingKeys = {};
          lastVarianceAlert = null;
        }
        if (ui) {
          ui.lastPendingUiSig = '';
          ui.lastShortUiSig = '';
        }
      } else if (msg.reason === 'queue_live' || msg.reason === 'dc10_rules' || msg.reason === 'sku_ledger' || msg.reason === 'demand_signal' || msg.reason === 'variance_log' || msg.reason === 'skipped_log' || msg.reason === 'pause_short_cfg') {
        activeSoLinesKey = '';
        if (ui) {
          ui.lastPendingUiSig = '';
          ui.lastShortUiSig = '';
        }
      }
      refreshState();
    }
    if (msg.type === 'HUD_SIZE_UPDATED' && msg.hudSize) {
      currentState.hudSize = msg.hudSize;
      if (IS_TOP) applyHudSize(msg.hudSize);
    }
    if (msg.type === 'HUD_STYLE_UPDATED' && msg.hudStyle) {
      currentState.hudStyle = msg.hudStyle;
      if (IS_TOP) applyHudStyle(msg.hudStyle);
    }
    if (msg.type === 'HUD_VISIBILITY') {
      if (msg.closeAll || !msg.open) {
        currentState.hudOpen = false;
        currentState.hudForce = false;
      } else {
        currentState.hudOpen = true;
        if (typeof msg.force === 'boolean') currentState.hudForce = msg.force;
      }
      if (IS_TOP) syncHud();
    }
    if (msg.type === 'FORCE_STOP' && IS_TOP) {
      stopAutoRun(msg.reason || 'Stopped by shortcut (Alt+Shift+S).');
    }
    if (msg.type === 'FORCE_START' && IS_TOP && IS_SAP_PAGE) {
      if (!(currentState.autoRun && currentState.autoRun.running)) void startAutoRun();
    }
    if (msg.type === 'FORCE_STEP_ACTION' && IS_TOP && IS_SAP_PAGE) {
      const sa = String(msg.stepAction || '');
      if (sa === 'SKIP_CURRENT') {
        void skipCurrentOrderAndContinue('Skipped from In-App HUD.', false);
      } else if (sa === 'RUN_FILL_VEH_AND_PGI') {
        dispatchAction('RUN_FILL_VEH_AND_PGI', { saveObdOnly: Boolean(currentState.saveObdOnly) });
      } else if (sa === 'RUN_STEP_1' || sa === 'RUN_STEP_2' || sa === 'RUN_STEP_3') {
        dispatchAction(sa);
      }
    }
    if (msg.type === 'OPEN_APP_VIEW_MSG' && CAN_BRIDGE_APP) {
      try {
        window.postMessage({ source: 'GD_BOT_OPEN_VIEW', view: msg.view || 'fg_pipeline' }, '*');
      } catch (e) {}
      sendResponse({ ok: true, isApp: true });
      return true;
    }
    if (msg.type === 'PUSH_LIVE_STATUS_TO_APP' && CAN_BRIDGE_APP && msg.status) {
      publishVl01nLiveStatusToAppPage(msg.status);
    }
    if (msg.type === 'PUSH_OBDS_TO_APP' && CAN_BRIDGE_APP) {
      try {
        const entries = Array.isArray(msg.entries) ? msg.entries : [];
        if (entries.length > 0) {
          window.postMessage({ source: 'GD_BOT_CAPTURED_OBDS', entries, force: Boolean(msg.force) }, '*');
        }
      } catch (e) {}
    }
    if (msg.type === 'PUSH_SKU_LEDGER_TO_APP' && CAN_BRIDGE_APP) {
      try {
        const ledger = (msg.ledger && typeof msg.ledger === 'object') ? msg.ledger : {};
        const replace = Boolean(msg.replace);
        localStorage.setItem('gd_vl01n_sku_ledger_mirror', JSON.stringify(ledger));
        window.postMessage({ source: 'GD_BOT_SKU_LEDGER', ledger, replace }, '*');
      } catch (e) {}
    }
    if (msg.type === 'PUSH_REOBD_DEMANDS_TO_APP' && CAN_BRIDGE_APP) {
      try {
        const rawMap = msg.map || msg.reObdDemands;
        const reObdDemands = (rawMap && typeof rawMap === 'object') ? rawMap : {};
        localStorage.setItem('gd_vl01n_reobd_demands_mirror', JSON.stringify(reObdDemands));
        window.postMessage({ source: 'GD_BOT_REOBD_DEMANDS', reObdDemands }, '*');
      } catch (e) {}
    }
    if (msg.type === 'PUSH_NEW_ORDER_ALERTS_TO_APP' && CAN_BRIDGE_APP) {
      try {
        const rawMap = msg.map || msg.newOrderAlerts;
        const newOrderAlerts = (rawMap && typeof rawMap === 'object') ? rawMap : {};
        localStorage.setItem('gd_vl01n_new_order_alerts_mirror', JSON.stringify(newOrderAlerts));
        window.postMessage({ source: 'GD_BOT_NEW_ORDER_ALERTS', newOrderAlerts }, '*');
      } catch (e) {}
    }
    if (msg.type === 'PUSH_PAUSE_BEFORE_PGI_TO_APP' && CAN_BRIDGE_APP) {
      try {
        const enabled = Boolean(msg.enabled);
        const ts = Number(msg.ts || Date.now());
        localStorage.setItem('gd_vl01n_pause_before_pgi_mirror', JSON.stringify({ enabled, ts }));
        window.postMessage({ source: 'GD_BOT_PAUSE_BEFORE_PGI', enabled, ts }, '*');
      } catch (e) {}
    }
    if (msg.type === 'PUSH_SAVE_OBD_ONLY_TO_APP' && CAN_BRIDGE_APP) {
      try {
        const enabled = Boolean(msg.enabled);
        const ts = Number(msg.ts || Date.now());
        localStorage.setItem('gd_vl01n_save_obd_only_mirror', JSON.stringify({ enabled, ts }));
        window.postMessage({ source: 'GD_BOT_SAVE_OBD_ONLY', enabled, ts }, '*');
      } catch (e) {}
    }
    if (msg.type === 'PUSH_BATCH_MODE_TO_APP' && CAN_BRIDGE_APP) {
      try {
        const mode = msg.mode === 'with_picking_plus' ? 'with_picking_plus' : 'button_only';
        const ts = Number(msg.ts || Date.now());
        localStorage.setItem('gd_vl01n_batch_split_mode_v66_mirror', JSON.stringify({ mode, ts }));
        window.postMessage({ source: 'GD_BOT_BATCH_SPLIT_MODE', mode, ts }, '*');
      } catch (e) {}
    }
    return false;
  });

  document.addEventListener('visibilitychange', () => {
    if (!document.hidden && IS_TOP) refreshState();
  });

  let lastAutoPushedSig = '';
  function computeQueueSig(q) {
    return (q.trucks || []).map((t) =>
      (t.demandId || '') + '@' + (t.vehicleNo || '') + ':' + (t.reObdActive ? 'R' : '') + (t.hasNewOrders ? 'N' : '') + ':' + (t.orders || []).map((o) => {
        const lineSig = (o.lines || []).map((l) =>
          (l.itemNo || '') + '~' + normMat(l.materialCode) + '=' + Number(l.origDemandQty ?? l.qty ?? 0) + (l.linePunched ? 'P' : '')
        ).join(';');
        return (o.jobId || o.salesOrder) + '#' + (o.drCode || '') + '#' + (o.partyName || '') + '#' + (o.distChl || '') + '#' + (o.splitIndex || 1) + '/' + (o.splitTotal || 1) + '#' + (o.splitConfirmed ? '1' : '0') + '=' + o.totalQty + '[' + lineSig + ']';
      }).join(',')
    ).join('|');
  }
  window.addEventListener('gd-vl01n-queue-updated', (ev) => {
    if (!CAN_BRIDGE_APP) return;
    try {
      const detail = ev && ev.detail;
      if (!detail || !detail.queue || detail.queue.app !== 'GaadiDispatch-Fiori-VL01N' || !Array.isArray(detail.queue.trucks) || detail.queue.trucks.length === 0) return;
      const sig = computeQueueSig(detail.queue);
      if (sig === lastAutoPushedSig) return;
      lastAutoPushedSig = sig;
      send({ type: 'SET_QUEUE', payload: detail.queue, autoOpenSap: true, preserveCursor: true, replaceAll: true });
    } catch (e) {}
  });

  // Auto-sync latest queue from GaadiDispatch localStorage on startup (even if extension was reloaded after Demand create!)
  function trySyncLocalStorageQueueFromApp() {
    try {
      const raw = localStorage.getItem('gd_vl01n_latest_queue');
      if (!raw) return;
      const parsed = JSON.parse(raw);
      if (!parsed || !parsed.queue || parsed.queue.app !== 'GaadiDispatch-Fiori-VL01N' || !Array.isArray(parsed.queue.trucks) || parsed.queue.trucks.length === 0) return;
      const sig = computeQueueSig(parsed.queue);
      if (sig !== lastAutoPushedSig) {
        lastAutoPushedSig = sig;
        send({ type: 'SET_QUEUE', payload: parsed.queue, autoOpenSap: true, preserveCursor: true, replaceAll: true });
      }
    } catch (e) {}
  }

  // Throttled MutationObserver (min 1000ms) ignoring HUD edits -> ZERO blink, ZERO browser freeze!
  const obs = new MutationObserver((muts) => {
    if (!currentState.queue || !currentState.hudOpen) return;
    const now = Date.now();
    if (now - lastObsScan < 1000) return;
    if (hudEl && muts.every((m) => hudEl.contains(m.target))) return;
    lastObsScan = now;
    scanStatusForObd();
  });
  if (document.body) {
    obs.observe(document.body, { childList: true, subtree: true });
  }

  window.addEventListener('gd-vl01n-sku-ledger-clear', () => {
    if (!CAN_BRIDGE_APP) return;
    try {
      send({ type: 'CLEAR_SKU_LEDGER' });
    } catch (e) {}
  });

  window.addEventListener('gd-vl01n-seed-ledger', (ev) => {
    if (!CAN_BRIDGE_APP) return;
    try {
      const detail = (ev && ev.detail) || {};
      const entries = (detail.entries && typeof detail.entries === 'object') ? detail.entries : {};
      const skipDemandIds = Array.isArray(detail.skipDemandIds) ? detail.skipDemandIds : [];
      send({ type: 'SEED_SKU_LEDGER_FROM_APP', entries, skipDemandIds });
    } catch (e) {}
  });

  window.addEventListener('gd-vl01n-pull-obds', () => {
    if (!CAN_BRIDGE_APP) return;
    try {
      send({ type: 'PUSH_OBDS_NOW' });
      syncSkuLedgerMirrorFromExt();
    } catch (e) {}
  });

  window.addEventListener('gd-vl01n-sku-ledger-clear-demand', (ev) => {
    if (!CAN_BRIDGE_APP) return;
    try {
      const detail = (ev && ev.detail) || {};
      if (!detail.demandId) return;
      send({
        type: 'CLEAR_SKU_LEDGER_FOR_DEMAND',
        demandId: String(detail.demandId || ''),
        vehicleNo: String(detail.vehicleNo || ''),
        salesOrder: String(detail.salesOrder || ''),
        materialCode: String(detail.materialCode || ''),
        activateReObd: detail.activateReObd !== false,
        forceOverrideArchive: Boolean(detail.forceOverrideArchive),
        reason: String(detail.reason || ''),
      });
    } catch (e) {}
  });

  window.addEventListener('gd-vl01n-demand-signal', (ev) => {
    if (!CAN_BRIDGE_APP) return;
    try {
      const detail = (ev && ev.detail) || {};
      if (!detail.demandId || !detail.type) return;
      const newSos = Array.isArray(detail.newSalesOrders)
        ? detail.newSalesOrders
        : detail.salesOrder
          ? [String(detail.salesOrder)]
          : undefined;
      send({
        type: 'SET_DEMAND_SIGNAL',
        signal: {
          type: String(detail.type || ''),
          demandId: String(detail.demandId || ''),
          vehicleNo: String(detail.vehicleNo || ''),
          newSalesOrders: newSos,
          reason: String(detail.reason || ''),
          forceOverrideArchive: Boolean(detail.forceOverrideArchive),
          ts: Number(detail.ts || Date.now()),
        },
      });
    } catch (e) {}
  });

  window.addEventListener('gd-vl01n-pause-pgi-set', (ev) => {
    if (!CAN_BRIDGE_APP) return;
    try {
      const detail = (ev && ev.detail) || {};
      const enabled = Boolean(detail.enabled);
      const ts = Number(detail.ts || Date.now());
      currentState.pauseBeforePgi = enabled;
      currentState.pauseBeforePgiTs = ts;
      send({ type: 'SET_PAUSE_BEFORE_PGI', enabled, ts });
    } catch (e) {}
  });

  window.addEventListener('gd-vl01n-save-obd-set', (ev) => {
    if (!CAN_BRIDGE_APP) return;
    try {
      const detail = (ev && ev.detail) || {};
      const enabled = Boolean(detail.enabled);
      const ts = Number(detail.ts || Date.now());
      currentState.saveObdOnly = enabled;
      currentState.saveObdOnlyTs = ts;
      send({ type: 'SET_SAVE_OBD_ONLY', enabled, ts });
    } catch (e) {}
  });

  window.addEventListener('gd-vl01n-batch-mode-set', (ev) => {
    if (!CAN_BRIDGE_APP) return;
    try {
      const detail = (ev && ev.detail) || {};
      const mode = detail.mode === 'with_picking_plus' ? 'with_picking_plus' : 'button_only';
      const ts = Number(detail.ts || Date.now());
      currentState.batchSplitMode = mode;
      currentState.batchSplitModeTs = ts;
      send({ type: 'SET_BATCH_SPLIT_MODE', mode, ts });
    } catch (e) {}
  });

  window.addEventListener('gd-vl01n-sku-ledger-sync', (ev) => {
    if (!CAN_BRIDGE_APP) return;
    try {
      const detail = (ev && ev.detail) || {};
      if (detail.ledger && typeof detail.ledger === 'object') {
        send({ type: 'MERGE_SKU_LEDGER_FROM_APP', ledger: detail.ledger });
      }
    } catch (e) {}
  });

  function syncSkuLedgerMirrorFromExt() {
    if (!CAN_BRIDGE_APP) return;
    try {
      chrome.runtime.sendMessage({ type: 'GET_SKU_LEDGER' }, (res) => {
        if (chrome.runtime.lastError || !res) return;
        const ledger = (res.skuLedger && typeof res.skuLedger === 'object') ? res.skuLedger : ((res.ledger && typeof res.ledger === 'object') ? res.ledger : null);
        if (!ledger) return;
        try {
          localStorage.setItem('gd_vl01n_sku_ledger_mirror', JSON.stringify(ledger));
          window.postMessage({ source: 'GD_BOT_SKU_LEDGER', ledger, replace: false }, '*');
        } catch (e) {}
      });
    } catch (e) {}
  }

  function syncLiveStatusFromExt() {
    if (!CAN_BRIDGE_APP) return;
    try {
      chrome.runtime.sendMessage({ type: 'GET_LIVE_STATUS' }, (res) => {
        if (chrome.runtime.lastError || !res || !res.status) return;
        publishVl01nLiveStatusToAppPage(res.status);
      });
    } catch (e) {}
  }

  refreshState();
  trySyncLocalStorageQueueFromApp();
  syncSkuLedgerMirrorFromExt();
  syncLiveStatusFromExt();
  if (IS_TOP && IS_SAP_PAGE) {
    document.addEventListener('visibilitychange', () => {
      if (document.visibilityState === 'visible' && !(currentState.autoRun && currentState.autoRun.running)) {
        void tryAutoPullQueue(false);
      }
    });
    setInterval(() => {
      if (document.visibilityState !== 'visible') return;
      if (!currentState.hudOpen) return;
      if (currentState.autoRun && currentState.autoRun.running) return;
      void tryAutoPullQueue(false);
    }, 10000);
  }
})();
`;

const EXT_README_TXT = `GAADIDISPATCH — EDGE & CHROME SAP FIORI VL01N BOT v8.17
======================================================

WHAT'S NEW IN v8.17:
- TRUE 2-WAY APP <-> MOBILE <-> BOT SYNC:
  1) "Bot-Done" & OBD completion ab turant GaadiDispatch Web App, Cloud aur Mobile APK me sync hota hai (completed demand mobile me dubara pending nahi dikhega).
  2) Background Auto-Pull (har 10s jab HUD idle ho) + replaceAll queue sync -> har baar "Sync App" dabane ki zaroorat khatam.
  3) Clipboard stale-queue overwrite fix -> purana clipboard queue live queue ko overwrite nahi karega.
- All v8.16-v8.9 8+ line (9-40+ SKU) features 100% preserved.

INSTALL (EK HI BAAR):
1. ZIP extract karein -> edge://extensions (ya chrome://extensions).
2. Developer mode ON -> purana version Remove -> "Load unpacked" -> v8.17 folder select karein.

SHORTCUT KEYS:
  Alt + Shift + B  -> Panel Open / Close (current tab)
  Alt + P          -> Start / Pause Auto-Run (jab HUD open/running ho)
  Alt + S          -> Sync App / Fresh Demand Queue Pull (jab HUD open/running ho)
  Alt + N          -> Next / Skip SO (jab HUD open/running ho)
  Alt + M          -> Compact Bar Collapse / Expand (jab HUD open/running ho)
  Alt + Shift + S / Esc -> Auto-Run Immediate Stop
`;

const EXT_README_V8_15 = `GAADIDISPATCH — EDGE & CHROME SAP FIORI VL01N BOT v8.15
======================================================

WHAT'S NEW IN v8.15:
- FULL 8+ LINE (9-40+ SKU) DEMAND-BASED OBD SUPPORT:
  1) Batch Split & Partial Line Scroll: Agar koi partial/split line row 9, 10, 12+ par ho (8 visible rows ke neeche), bot ab DOM scroll + PageDown se us page par jaakar Batch Split & Picking cleanly complete karta hai.
  2) Picking Tab ATP Sync Scroll: Picking tab par bhi agar ATP-short line row 9+ par ho to bot PageDown/PageUp se us line ka Picked Qty sync aur verify karta hai.
  3) Delete Loop Fix (8+ Lines): Outer DOM scroller hone par bhi extra/non-demand lines ko PageDown se dhoondh kar delete karta hai (up to 8 passes / 8 pages), aur delete ke baad blank page na bache iske liye automatically PageUp karta hai.
  4) Strict Final Check (Single + Multi-OBD): 8+ line orders par early-stop band karke poori table PageDown se verify karta hai taaki exact demand lines hi rahein aur ek bhi extra line na chhute.
  5) All v8.14 / v8.13 / v8.12 / v8.11 / v8.10 / v8.9 features 100% preserved.

INSTALL (EK HI BAAR):
1. ZIP extract karein -> edge://extensions (ya chrome://extensions).
2. Developer mode ON -> purana version Remove -> "Load unpacked" -> v8.15 folder select karein.

SHORTCUT KEYS:
  Alt + Shift + B  -> Panel Open / Close (current tab)
  Alt + P          -> Start / Pause Auto-Run (jab HUD open/running ho)
  Alt + S          -> Sync App / Fresh Demand Queue Pull (jab HUD open/running ho)
  Alt + N          -> Next / Skip SO (jab HUD open/running ho)
  Alt + M          -> Compact Bar Collapse / Expand (jab HUD open/running ho)
  Alt + Shift + S / Esc -> Auto-Run Immediate Stop
`;

const EXT_README_V8_14 = `GAADIDISPATCH — EDGE & CHROME SAP FIORI VL01N BOT v8.14
======================================================

WHAT'S NEW IN v8.14:
- DRIVER CONTACT NO OUT COLUMN GUARD + 9+ LINE INITIAL VIRTUAL-SCROLL FIX:
  1) Driver Contact No Out Guard: Ab Driver Contact No Out strictly apne hi column/field me fill hoga — right-side "Actual Vehicle No Out", "Security", "Supervisor", ya "Remarks" me galti se mobile number fill hona 100% block kiya gaya hai (even if calibrated selector shifted).
  2) 9+ Line / 8-Row Overview Initial Scan Fix: Initial scan ab outer DOM scroller hone par bhi missing demand SKUs (jaise row #90) ko PageDown + smart focus retry se verify karta hai — false "SAFETY STOP" aur hidden demand miss khatam!
  3) Safety Stop Pause Protection: Hidden-demand SAFETY STOP par order ab silently skip nahi hota — safe pause hota hai taaki aap check kar sakein.
  4) All v8.13 / v8.12 / v8.11 / v8.10 / v8.9 features 100% preserved.

INSTALL (EK HI BAAR):
1. ZIP extract karein -> edge://extensions (ya chrome://extensions).
2. Developer mode ON -> purana version Remove -> "Load unpacked" -> v8.14 folder select karein.

SHORTCUT KEYS:
  Alt + Shift + B  -> Panel Open / Close (current tab)
  Alt + P          -> Start / Pause Auto-Run (jab HUD open/running ho)
  Alt + S          -> Sync App / Fresh Demand Queue Pull (jab HUD open/running ho)
  Alt + N          -> Next / Skip SO (jab HUD open/running ho)
  Alt + M          -> Compact Bar Collapse / Expand (jab HUD open/running ho)
  Alt + Shift + S / Esc -> Auto-Run Immediate Stop
`;

const EXT_README_V8_13 = `GAADIDISPATCH — EDGE & CHROME SAP FIORI VL01N BOT v8.13
======================================================

WHAT'S NEW IN v8.13:
- 9+ LINE / DC 10 MULTI-OBD VIRTUAL SCROLL FIX (8-ROW ITEM OVERVIEW):
  1) Final Verification Gate Fix: Jab 8-row Item Overview table me 9+ active lines hon (e.g. 12 line DC 10 -> 1-line solo OBD + 9-line OBD), ab final strict check bhi PageDown/PageUp se sabhi 9+ rows scan aur verify karta hai — OBD 2/2 bina ruke banega!
  2) Delete Pass Virtual Scroll: Extra / non-demand rows row 8 ke neeche hon to delete pass PageDown se unhe dhoondh kar cleanly delete karta hai.
  3) All v8.12 / v8.11 / v8.10 / v8.9 features (Optional Driver Contact Out, Vehicle Out Enter-commit, Over-Delete Guard, DC 03 guards, Alt+S Sync, DC 10, Partial Dispatch) 100% preserved.

INSTALL (EK HI BAAR):
1. ZIP extract karein -> edge://extensions (ya chrome://extensions).
2. Developer mode ON -> purana version Remove -> "Load unpacked" -> v8.13 folder select karein.

SHORTCUT KEYS:
  Alt + Shift + B  -> Panel Open / Close (current tab)
  Alt + P          -> Start / Pause Auto-Run (jab HUD open/running ho)
  Alt + S          -> Sync App / Fresh Demand Queue Pull (jab HUD open/running ho)
  Alt + N          -> Next / Skip SO (jab HUD open/running ho)
  Alt + M          -> Compact Bar Collapse / Expand (jab HUD open/running ho)
  Alt + Shift + S / Esc -> Auto-Run Immediate Stop
`;

const EXT_README_V8_12 = `GAADIDISPATCH — EDGE & CHROME SAP FIORI VL01N BOT v8.12
======================================================

WHAT'S NEW IN v8.12:
- OPTIONAL DRIVER CONTACT NO OUT AUTO-FILL (ZERO BLOCK / ZERO SLOWDOWN!):
  1) Quick Input me optional "Driver Contact Out" + "Skip Contact ↵: ON/OFF" (default ON so existing fast-entry speed 100% same).
  2) Agar demand me Driver Contact Number hai to bot SAP Custom Tab ke "Driver Contact No Out" field ko (Contact No In ko ignore karke) auto-fill karta hai; "Pick Mob" button se 1-time calibration bhi available hai.
  3) Strictly OPTIONAL: Number blank ho ya SAP screen par field na mile to bot bilkul nahi rukta — Vehicle No Out ke single Enter ke saath zero extra delay me dono commit hote hain!
  4) All v8.11 / v8.10 / v8.9 / v8.8 features (Vehicle Out Enter-commit, 10+ SKU virtual scroll & over-delete guard, DC 03 guards, Alt+S Sync, DC 10, Partial Dispatch) 100% preserved.

INSTALL (EK HI BAAR):
1. ZIP extract karein -> edge://extensions (ya chrome://extensions).
2. Developer mode ON -> purana version Remove -> "Load unpacked" -> v8.12 folder select karein.

SHORTCUT KEYS:
  Alt + Shift + B  -> Panel Open / Close (current tab)
  Alt + P          -> Start / Pause Auto-Run (jab HUD open/running ho)
  Alt + S          -> Sync App / Fresh Demand Queue Pull (jab HUD open/running ho)
  Alt + N          -> Next / Skip SO (jab HUD open/running ho)
  Alt + M          -> Compact Bar Collapse / Expand (jab HUD open/running ho)
  Alt + Shift + S / Esc -> Auto-Run Immediate Stop
`;

export type Vl01nBotVersionId = '8.17' | '8.16' | '8.15' | '8.14' | '8.13' | '8.12' | '8.11' | '8.10' | '8.9';

export interface Vl01nBotVersionMeta {
  id: Vl01nBotVersionId;
  semver: string;
  label: string;
  tag: string;
  note: string;
  fileName: string;
}

export const VL01N_BOT_VERSIONS: readonly Vl01nBotVersionMeta[] = [
  {
    id: '8.17',
    semver: '8.17.0',
    label: 'v8.17',
    tag: 'Latest',
    note: '2-way Bot-Done/Cloud/Mobile sync, 10s auto-pull, no stale clipboard hijack (+ all v8.16 features)',
    fileName: 'GaadiDispatch_Fiori_VL01N_Bot_v8_17.zip',
  },
  {
    id: '8.16',
    semver: '8.16.0',
    label: 'v8.16',
    tag: 'Previous',
    note: 'True 8+ line parity: virtual-backfill delete fix, bidirectional + page-btn scroll, 20 passes, 15 hops',
    fileName: 'GaadiDispatch_Fiori_VL01N_Bot_v8_16.zip',
  },
  {
    id: '8.15',
    semver: '8.15.0',
    label: 'v8.15',
    tag: 'Previous',
    note: 'Full 8+ line (9-40+ SKU) demand OBD: Batch Split, Picking ATP, delete & strict check',
    fileName: 'GaadiDispatch_Fiori_VL01N_Bot_v8_15.zip',
  },
  {
    id: '8.14',
    semver: '8.14.0',
    label: 'v8.14',
    tag: 'Previous',
    note: 'Driver Contact No Out column guard + 9+ line initial PageDown scan fix + safety-stop pause',
    fileName: 'GaadiDispatch_Fiori_VL01N_Bot_v8_14.zip',
  },
  {
    id: '8.13',
    semver: '8.13.0',
    label: 'v8.13',
    tag: 'Previous',
    note: 'DC 10 / 9+ line virtual PageDown delete & final verification fix (no stop on OBD 2/2)',
    fileName: 'GaadiDispatch_Fiori_VL01N_Bot_v8_13.zip',
  },
  {
    id: '8.12',
    semver: '8.12.0',
    label: 'v8.12',
    tag: 'Previous',
    note: 'Optional Driver Contact No Out auto-fill + Pick Mob (zero block, zero slowdown)',
    fileName: 'GaadiDispatch_Fiori_VL01N_Bot_v8_12.zip',
  },
  {
    id: '8.11',
    semver: '8.11.0',
    label: 'v8.11',
    tag: 'Previous',
    note: 'Vehicle Out Enter-commit + 10+ SKU virtual-scroll & over-delete guard',
    fileName: 'GaadiDispatch_Fiori_VL01N_Bot_v8_11.zip',
  },
  {
    id: '8.10',
    semver: '8.10.0',
    label: 'v8.10',
    tag: 'Previous',
    note: 'DC 03 no-skip (fatalPopup/delete-fail) + Header Back/Exit block + Done-Lock hint',
    fileName: 'GaadiDispatch_Fiori_VL01N_Bot_v8_10.zip',
  },
  {
    id: '8.9',
    semver: '8.9.0',
    label: 'v8.9',
    tag: 'Rollback',
    note: 'DC 03 scroll-safe delete + header auto-retry + Stop OBD lock + Alt+S Sync',
    fileName: 'GaadiDispatch_Fiori_VL01N_Bot_v8_9.zip',
  },
];

const EXT_README_V8_11 = `GAADIDISPATCH — EDGE & CHROME SAP FIORI VL01N BOT v8.11
======================================================

WHAT'S NEW IN v8.11:
- VEHICLE OUT ENTER-COMMIT + 10+ SKU VIRTUAL-SCROLL & OVER-DELETE SAFETY GUARD (ZERO SLOWDOWN!):
  1) Vehicle No Commit Fix: PGI / Save OBD se pehle Vehicle No Out ko Enter se turant SAP server par commit + verify karta hai — bina Vehicle No ke OBD/PGI impossible!
  2) 10+ SKU Virtual-Scroll Scan (8 visible lines): Agar koi demand SKU pehli 8 rows me na mile aur DOM scrollbar hidden ho, to fast PageDown scan se niche ke items read karke wapas top par aata hai (normal <=8 line orders par 0ms extra delay!).
  3) Over-Delete & Hidden Demand Protection: Step 1 me missed/scrolled demand line ko delete hone se rokta hai, aur agar SAP targeted se zyada lines delete kare (e.g. 1 ki jagah 2) to turant OBD block karke safe stop karta hai.
  4) All v8.10 / v8.9 / v8.8 features (DC 03 guards, Header fallback block, Alt+S Sync, DC 10, Partial Dispatch) 100% preserved.

INSTALL (EK HI BAAR):
1. ZIP extract karein -> edge://extensions (ya chrome://extensions).
2. Developer mode ON -> purana version Remove -> "Load unpacked" -> v8.11 folder select karein.

SHORTCUT KEYS:
  Alt + Shift + B  -> Panel Open / Close (current tab)
  Alt + P          -> Start / Pause Auto-Run (jab HUD open/running ho)
  Alt + S          -> Sync App / Fresh Demand Queue Pull (jab HUD open/running ho)
  Alt + N          -> Next / Skip SO (jab HUD open/running ho)
  Alt + M          -> Compact Bar Collapse / Expand (jab HUD open/running ho)
  Alt + Shift + S / Esc -> Auto-Run Immediate Stop
`;

function replaceExactOnce(src: string, target: string, replacement: string, label: string): string {
  const idx = src.indexOf(target);
  if (idx === -1) {
    throw new Error(`Rollback patch anchor missing: ${label}`);
  }
  return src.slice(0, idx) + replacement + src.slice(idx + target.length);
}

const EXT_README_V8_10 = `GAADIDISPATCH — EDGE & CHROME SAP FIORI VL01N BOT v8.10
======================================================

WHAT'S NEW IN v8.10:
- DC 03 SHARED SO SAVE/CANCEL POPUP & SKIP SAFETY FIX:
  1) DC 03 Shared SO No-Skip Guard (fatalPopup + delete-fail + Step 2): Kisi SAP warning/error popup ya delete-fail par DC 03 party silently skip nahi hoga aur Back/Exit press hokar "Save Document / Cancel" popup nahi khulega — wahin safe pause hoga.
  2) Header Fallback Safety: Header icon fallback me Back / Exit / Cancel / Delete / Save icons strict block kiye gaye hain, taaki Step 3 par galat toolbar icon click na ho.
  3) Skipped Done-Lock Hint: Agar skipped order ledger me pehle se DONE mark hai, to clear message dikhega (Ignore Done OFF karke hi force dubara run hoga — double OBD se safety!).
  4) All v8.9 & v8.8 features (Scroll-safe delete, Auto-Retry, Stop OBD Lock, Alt+S Sync, DC 10, Partial Dispatch) 100% preserved.

INSTALL (EK HI BAAR):
1. ZIP extract karein -> edge://extensions (ya chrome://extensions).
2. Developer mode ON -> purana version Remove -> "Load unpacked" -> v8.10 folder select karein.

SHORTCUT KEYS:
  Alt + Shift + B  -> Panel Open / Close (current tab)
  Alt + P          -> Start / Pause Auto-Run (jab HUD open/running ho)
  Alt + S          -> Sync App / Fresh Demand Queue Pull (jab HUD open/running ho)
  Alt + N          -> Next / Skip SO (jab HUD open/running ho)
  Alt + M          -> Compact Bar Collapse / Expand (jab HUD open/running ho)
  Alt + Shift + S / Esc -> Auto-Run Immediate Stop
`;

const EXT_README_V8_9 = `GAADIDISPATCH — EDGE & CHROME SAP FIORI VL01N BOT v8.9
======================================================

WHAT'S NEW IN v8.9:
- DC 03 SHARED SO AUTO-CONTINUE + MANUAL STOP OBD LOCK + ALT+S SYNC SHORTCUT:
  1) DC 03 Shared SO Fix: Agar matched items scroll me neeche hon to upar dusri party ki lines par false safe-stop nahi lagta, aur full scan me exact item verify karke hi extra lines hatata hai.
  2) Table Header Auto-Retry: SAP table headers slow load hone par rukne/skip hone ke bajaye 2 baar safe auto-retry karta hai.
  3) Manual Stop OBD Lock & Cross-Party Guard: Stop dabane par purane SAP message bar se galat DONE mark nahi hoga, aur same DC 03 SO par ek party ka OBD dusri party ko assign nahi hoga; Shared SO timeout/safe-stop par silently skip nahi balki safe pause hoga.
  4) Alt+S Sync Shortcut: HUD open/running hone par Alt+S dabakar fresh queue pull karein. (Alt+Shift+S pehle ki tarah Emergency Stop hi hai.)
  5) All v8.8 features (Skip-Exit popup, OBD Sync Lock, Partial Dispatch) 100% preserved.

INSTALL (EK HI BAAR):
1. ZIP extract karein -> edge://extensions (ya chrome://extensions).
2. Developer mode ON -> purana version Remove -> "Load unpacked" -> v8.9 folder select karein.

SHORTCUT KEYS:
  Alt + Shift + B  -> Panel Open / Close (current tab)
  Alt + P          -> Start / Pause Auto-Run (jab HUD open/running ho)
  Alt + S          -> Sync App / Fresh Demand Queue Pull (jab HUD open/running ho)
  Alt + N          -> Next / Skip SO (jab HUD open/running ho)
  Alt + M          -> Compact Bar Collapse / Expand (jab HUD open/running ho)
  Alt + Shift + S / Esc -> Auto-Run Immediate Stop
`;

function buildRollbackContentV814(contentV815: string): string {
  let c = contentV815;
  c = replaceExactOnce(c, 'Auto-Punch Engine v8.15', 'Auto-Punch Engine v8.14', 'v814 header');
  c = replaceExactOnce(c, "'GD · VL01N v8.15'", "'GD · VL01N v8.14'", 'v814 hud title');
  c = replaceExactOnce(c, "version: '8.15.0',", "version: '8.14.0',", 'v814 export version');
  c = replaceExactOnce(
    c,
    `    let initMatches = matchSapRowsForPlan(tbl.rows, targetMatNorm, targetItm);
    let initRow = initMatches[0] || null;
    if (!initRow) {
      const bsScroller = findVerticalItemScroller(tbl);
      if (bsScroller) {
        const stepPx = Math.max(80, Math.floor(bsScroller.clientHeight * 0.72));
        const maxTop = Math.max(0, bsScroller.scrollHeight - bsScroller.clientHeight);
        bsScroller.scrollTop = 0;
        try { bsScroller.dispatchEvent(new Event('scroll', { bubbles: true })); } catch (e) {}
        await delay(180);
        for (let h = 0; h < 20; h++) {
          const tSc = detectItemTable();
          if (tSc && tSc.rows && matchSapRowsForPlan(tSc.rows, targetMatNorm, targetItm).length > 0) {
            tbl = tSc;
            initMatches = matchSapRowsForPlan(tbl.rows, targetMatNorm, targetItm);
            initRow = initMatches[0] || null;
            break;
          }
          if (bsScroller.scrollTop >= maxTop - 4) break;
          bsScroller.scrollTop = Math.min(maxTop, bsScroller.scrollTop + stepPx);
          try { bsScroller.dispatchEvent(new Event('scroll', { bubbles: true })); } catch (e) {}
          await delay(220);
        }
      }
      if (!initRow) {
        const pgBs = await scanItemRowsViaPageDown(
          detectItemTable() || tbl,
          tbl.rows,
          (_acc, pgT) => Boolean(pgT && pgT.rows && matchSapRowsForPlan(pgT.rows, targetMatNorm, targetItm).length > 0),
          { returnToTop: false, maxHops: 15 }
        );
        if (pgBs && pgBs.tbl && pgBs.tbl.rows && pgBs.tbl.rows.length > 0) {
          tbl = pgBs.tbl;
          initMatches = matchSapRowsForPlan(tbl.rows, targetMatNorm, targetItm);
          initRow = initMatches[0] || null;
        }
      }
    }
    if (!initRow) return { ok: false, err: 'Line ' + targetMatNorm + ' not found for Batch Split' };
    const resolvedMatNorm = initRow.matNorm || targetMatNorm;`,
    `    const initMatches = matchSapRowsForPlan(tbl.rows, targetMatNorm, targetItm);
    const initRow = initMatches[0] || null;
    if (!initRow) return { ok: false, err: 'Line ' + targetMatNorm + ' not found for Batch Split' };
    const resolvedMatNorm = initRow.matNorm || targetMatNorm;`,
    'v814 batch split scroll'
  );
  c = replaceExactOnce(
    c,
    `        const findPickingPageBtn = (t, dir) => {
          try {
            const seed = (t && (t.headerRow || (t.rows && t.rows[0] && t.rows[0].tr))) || null;
            if (!seed) return null;
            let box = seed.parentElement;
            const reLabel = dir === 'down'
              ? /\\b(page\\s*down|next\\s*page|scroll\\s*down|one\\s*page\\s*down)\\b/i
              : /\\b(page\\s*up|prev(?:ious)?\\s*page|scroll\\s*up|one\\s*page\\s*up)\\b/i;
            for (let up = 0; up < 7 && box && box !== document.body && box !== document.documentElement; up++) {
              if (hudEl && hudEl.contains(box)) break;
              const btns = box.querySelectorAll('button, [role="button"], [title], [aria-label], [class*="Scrl"], [class*="scrl"]');
              for (let j = 0; j < btns.length; j++) {
                const el = btns[j];
                if (!isVisible(el) || isButtonDisabled(el) || isForbiddenNavEl(el)) continue;
                if (hudEl && hudEl.contains(el)) continue;
                const meta = [el.getAttribute('title') || '', el.getAttribute('aria-label') || ''].join(' ').trim();
                if (meta && reLabel.test(meta)) return el;
                const cls = String(el.className || '');
                const idStr = String(el.id || '');
                if (dir === 'down' && /vscrl|urscrl|lsscrl/i.test(cls + ' ' + idStr) && /pagedn|pgdn|next|btn.*down|dwn/i.test(cls + ' ' + idStr) && !/hscrl|left|right|prev|\\bup\\b/i.test(cls + ' ' + idStr)) return el;
                if (dir === 'up' && /vscrl|urscrl|lsscrl/i.test(cls + ' ' + idStr) && /pageup|pgup|prev|btn.*up/i.test(cls + ' ' + idStr) && !/hscrl|left|right|next|down|dwn/i.test(cls + ' ' + idStr)) return el;
              }
              box = box.parentElement;
            }
          } catch (e) {}
          return null;
        };
        const pagePickingTable = async (dir) => {
          const curP = detectPickingTable() || pickTbl;
          if (!curP || !curP.rows || curP.rows.length === 0) return null;
          const prevSig = curP.rows.map((r) => (r.itm || '') + ':' + (r.matNorm || '')).join('|');
          const rPick = dir === 'down' ? (curP.rows[curP.rows.length - 1] || curP.rows[0]) : curP.rows[0];
          const cell = (rPick && (rPick.pickCell || rPick.matCell || rPick.tr)) || document.activeElement || document.body;
          const target = cell && cell.tagName === 'INPUT' ? cell : (cell && cell.querySelector ? (cell.querySelector('input, [tabindex]') || cell) : cell);
          const key = dir === 'down' ? 'PageDown' : 'PageUp';
          const kc = dir === 'down' ? 34 : 33;
          try { if (target && target.focus) target.focus(); } catch (e) {}
          try {
            const ko = { key, code: key, keyCode: kc, which: kc, bubbles: true, cancelable: true };
            target.dispatchEvent(new KeyboardEvent('keydown', ko));
            target.dispatchEvent(new KeyboardEvent('keyup', ko));
          } catch (e) {}
          await delay(320);
          await waitForSapReady(3500, 130, 'Scrolling Picking rows...');
          let nextP = detectPickingTable();
          let nSig = (nextP && nextP.rows) ? nextP.rows.map((r) => (r.itm || '') + ':' + (r.matNorm || '')).join('|') : '';
          if (!nextP || nSig === prevSig) {
            const sbBtn = findPickingPageBtn(nextP || curP, dir);
            if (sbBtn) {
              try { sapClick(sbBtn); } catch (e) {}
              await delay(320);
              await waitForSapReady(3500, 130, 'Scrolling Picking page...');
              nextP = detectPickingTable() || nextP;
            }
          }
          return nextP;
        };
        let tgs = findTargets(pickTbl);
        if (!tgs.pRow && pickTbl.rows.length > 0) {
          const origSig = pickTbl.rows.map((r) => (r.itm || '') + ':' + (r.matNorm || '')).join('|');
          let lastSig = origSig;
          for (let pd = 0; pd < 15 && !tgs.pRow; pd++) {
            const nextP = await pagePickingTable('down');
            if (!nextP || !nextP.rows || nextP.rows.length === 0) break;
            const nSig = nextP.rows.map((r) => (r.itm || '') + ':' + (r.matNorm || '')).join('|');
            pickTbl = nextP;
            tgs = findTargets(pickTbl);
            if (nSig === lastSig) break;
            lastSig = nSig;
          }
          if (!tgs.pRow) {
            lastSig = pickTbl.rows.map((r) => (r.itm || '') + ':' + (r.matNorm || '')).join('|');
            for (let pu = 0; pu < 15 && !tgs.pRow; pu++) {
              const prevP = await pagePickingTable('up');
              if (!prevP || !prevP.rows || prevP.rows.length === 0) break;
              const pSig = prevP.rows.map((r) => (r.itm || '') + ':' + (r.matNorm || '')).join('|');
              pickTbl = prevP;
              tgs = findTargets(pickTbl);
              if (pSig === lastSig) break;
              lastSig = pSig;
            }
          }
        }
        // If a 9000.. batch split child exists, clear any stale Picked Qty on the parent row (fixes Msg 632 VL)!`,
    `        let tgs = findTargets(pickTbl);
        // If a 9000.. batch split child exists, clear any stale Picked Qty on the parent row (fixes Msg 632 VL)!`,
    'v814 picking scroll'
  );
  c = replaceExactOnce(
    c,
    `      if (initialKeys.some((mk) => matchSapRowsForPlan(scannedRows, mk, workPlan[mk].itm).length === 0)) {
        const pgRes = await scanItemRowsViaPageDown(
          tbl,
          scannedRows,
          (rowsSoFar) => initialKeys.every((mk) => matchSapRowsForPlan(rowsSoFar, mk, workPlan[mk].itm).length > 0),
          { returnToTop: true, maxHops: 15 }
        );`,
    `      if (initialKeys.some((mk) => matchSapRowsForPlan(scannedRows, mk, workPlan[mk].itm).length === 0)) {
        const pgRes = await scanItemRowsViaPageDown(tbl, scannedRows, (rowsSoFar) =>
          initialKeys.every((mk) => matchSapRowsForPlan(rowsSoFar, mk, workPlan[mk].itm).length > 0)
        );`,
    'v814 initial pgRes maxHops'
  );
  c = replaceExactOnce(
    c,
    `    const hasOver8Lines = activeKeys.length > 7 || (Array.isArray(scannedRows) && scannedRows.length > 8);
    const maxDelPasses = (vScroller || isMultiObdSplit || hasOver8Lines || (tbl && tbl.rows && tbl.rows.length >= 7)) ? 20 : 4;
    const sharedRowOpts = isSharedSo ? { sharedSo: true, allScannedRows: scannedRows } : { sharedSo: false };
    for (let pass = 0; pass < maxDelPasses; pass++) {
      let curTbl = detectItemTable() || tbl;
      let extraRows = curTbl.rows.filter((r) => isRowExtraForActivePlan(r, curTbl.rows, workPlan, activeKeys, sharedRowOpts));
      if (extraRows.length === 0 && vScroller) {
        const curScroll = findVerticalItemScroller(curTbl);
        if (curScroll) {
          if (curScroll.scrollTop > 0) {
            curScroll.scrollTop = 0;
            try { curScroll.dispatchEvent(new Event('scroll', { bubbles: true })); } catch (e) {}
            await delay(200);
            const tTop = detectItemTable();
            if (tTop && tTop.rows.some((r) => isRowExtraForActivePlan(r, tTop.rows, workPlan, activeKeys, sharedRowOpts))) {
              curTbl = tTop;
              extraRows = tTop.rows.filter((r) => isRowExtraForActivePlan(r, tTop.rows, workPlan, activeKeys, sharedRowOpts));
            }
          }
          const maxTop = Math.max(0, curScroll.scrollHeight - curScroll.clientHeight);
          const stepPx = Math.max(80, Math.floor(curScroll.clientHeight * 0.72));
          for (let h = 0; extraRows.length === 0 && h < 20 && curScroll.scrollTop < maxTop - 4; h++) {
            curScroll.scrollTop = Math.min(maxTop, curScroll.scrollTop + stepPx);
            try { curScroll.dispatchEvent(new Event('scroll', { bubbles: true })); } catch (e) {}
            await delay(220);
            const t2 = detectItemTable();
            if (t2 && t2.rows.some((r) => isRowExtraForActivePlan(r, t2.rows, workPlan, activeKeys, sharedRowOpts))) {
              curTbl = t2;
              extraRows = t2.rows.filter((r) => isRowExtraForActivePlan(r, t2.rows, workPlan, activeKeys, sharedRowOpts));
              break;
            }
          }
        }
      }
      if (extraRows.length === 0 && (isMultiObdSplit || hasOver8Lines || curTbl.rows.length >= 7 || (Array.isArray(scannedRows) && scannedRows.some((r) => isRowExtraForActivePlan(r, scannedRows, workPlan, activeKeys, sharedRowOpts))))) {
        // Virtual 8-row SAP Overview fallback: check ALL pages bidirectionally (down + up) so rows 9+ AND shifted rows 1-8 are deleted cleanly!
        let foundExtraOnPg = false;
        const pgDel = await scanItemRowsViaPageDown(
          curTbl,
          curTbl.rows,
          (_acc, pgT) => {
            if (pgT && pgT.rows && pgT.rows.some((r) => isRowExtraForActivePlan(r, pgT.rows, workPlan, activeKeys, sharedRowOpts))) {
              foundExtraOnPg = true;
              return true;
            }
            return false;
          },
          { returnToTop: false, maxHops: 15 }
        );
        if (foundExtraOnPg && pgDel && pgDel.tbl) {
          curTbl = pgDel.tbl;
          extraRows = curTbl.rows.filter((r) => isRowExtraForActivePlan(r, curTbl.rows, workPlan, activeKeys, sharedRowOpts));
        } else if (pgDel && pgDel.tbl && pgDel.tbl.rows && pgDel.tbl.rows.length > 0) {
          curTbl = pgDel.tbl;
        }
      }
      if (extraRows.length === 0) { tbl = curTbl; break; }`,
    `    const maxDelPasses = vScroller ? 8 : (isMultiObdSplit ? 6 : 4);
    const sharedRowOpts = isSharedSo ? { sharedSo: true, allScannedRows: scannedRows } : { sharedSo: false };
    for (let pass = 0; pass < maxDelPasses; pass++) {
      let curTbl = detectItemTable() || tbl;
      let extraRows = curTbl.rows.filter((r) => isRowExtraForActivePlan(r, curTbl.rows, workPlan, activeKeys, sharedRowOpts));
      if (extraRows.length === 0 && vScroller) {
        const curScroll = findVerticalItemScroller(curTbl);
        if (curScroll) {
          const maxTop = Math.max(0, curScroll.scrollHeight - curScroll.clientHeight);
          const stepPx = Math.max(80, Math.floor(curScroll.clientHeight * 0.72));
          for (let h = 0; h < 20 && curScroll.scrollTop < maxTop - 4; h++) {
            curScroll.scrollTop = Math.min(maxTop, curScroll.scrollTop + stepPx);
            try { curScroll.dispatchEvent(new Event('scroll', { bubbles: true })); } catch (e) {}
            await delay(220);
            const t2 = detectItemTable();
            if (t2 && t2.rows.some((r) => isRowExtraForActivePlan(r, t2.rows, workPlan, activeKeys, sharedRowOpts))) {
              curTbl = t2;
              extraRows = t2.rows.filter((r) => isRowExtraForActivePlan(r, t2.rows, workPlan, activeKeys, sharedRowOpts));
              break;
            }
          }
        }
      } else if (extraRows.length === 0 && (isMultiObdSplit || curTbl.rows.length >= 7 || (Array.isArray(scannedRows) && scannedRows.some((r) => isRowExtraForActivePlan(r, scannedRows, workPlan, activeKeys, sharedRowOpts))))) {
        // Virtual 8-row SAP Overview fallback: check rows past row 8 via PageDown so extra lines are deleted cleanly!
        let foundExtraOnPg = false;
        const pgDel = await scanItemRowsViaPageDown(
          curTbl,
          curTbl.rows,
          (_acc, pgT) => {
            if (pgT && pgT.rows && pgT.rows.some((r) => isRowExtraForActivePlan(r, pgT.rows, workPlan, activeKeys, sharedRowOpts))) {
              foundExtraOnPg = true;
              return true;
            }
            return false;
          },
          { returnToTop: false, maxHops: 5 }
        );
        if (foundExtraOnPg && pgDel && pgDel.tbl) {
          curTbl = pgDel.tbl;
          extraRows = curTbl.rows.filter((r) => isRowExtraForActivePlan(r, curTbl.rows, workPlan, activeKeys, sharedRowOpts));
        } else if (pgDel && pgDel.didPageDown > 0) {
          for (let up = 0; up < pgDel.didPageDown; up++) {
            const topT = document.activeElement || document.body;
            try {
              const puOpts = { key: 'PageUp', code: 'PageUp', keyCode: 33, which: 33, bubbles: true, cancelable: true };
              topT.dispatchEvent(new KeyboardEvent('keydown', puOpts));
              topT.dispatchEvent(new KeyboardEvent('keyup', puOpts));
            } catch (e) {}
            await delay(140);
          }
          await waitForSapReady(2000, 100);
          curTbl = detectItemTable() || curTbl;
        }
      }
      if (extraRows.length === 0) { tbl = curTbl; break; }`,
    'v814 delPass'
  );
  c = replaceExactOnce(
    c,
    `        tbl = waitRes.tbl;
        await waitForSapReady(2500, 100);
        if (!detectItemTable()) {
          const tBack = document.activeElement || document.body;
          try {
            const puOpts = { key: 'PageUp', code: 'PageUp', keyCode: 33, which: 33, bubbles: true, cancelable: true };
            tBack.dispatchEvent(new KeyboardEvent('keydown', puOpts));
            tBack.dispatchEvent(new KeyboardEvent('keyup', puOpts));
          } catch (e) {}
          await delay(220);
          await waitForSapReady(2500, 100);
        }
      } else {`,
    `        tbl = waitRes.tbl;
      } else {`,
    'v814 after delete pageUp'
  );
  c = replaceExactOnce(
    c,
    `    if (
      activeKeys.some((mk) => matchSapRowsForPlan(finalRows, mk, workPlan[mk].itm).length === 0) ||
      isMultiObdSplit || activeKeys.length > 7 || hasOver8Lines ||
      (!finalScroller && finalRows.length >= 7)
    ) {
      // Virtual 8-row SAP Overview fallback: verify ALL 9+ lines (even if last page shows <7 rows!) across full bidirectional scan!
      const pgFinal = await scanItemRowsViaPageDown(
        finalTblRaw,
        finalRows,
        (isMultiObdSplit || activeKeys.length > 7 || hasOver8Lines)
          ? null
          : (rowsSoFar) => activeKeys.every((mk) => matchSapRowsForPlan(rowsSoFar, mk, workPlan[mk].itm).length > 0),
        { returnToTop: true, maxHops: 15 }
      );
      if (pgFinal && pgFinal.rows) finalRows = pgFinal.rows;
    }`,
    `    if (
      activeKeys.some((mk) => matchSapRowsForPlan(finalRows, mk, workPlan[mk].itm).length === 0) ||
      (!finalScroller && ((isMultiObdSplit && activeKeys.length > 7) || (finalRows.length >= 7 && activeKeys.length > 7)))
    ) {
      // Virtual 8-row SAP Overview fallback: verify ALL 9+ lines across PageDown before MULTI-OBD GUARD fires!
      const pgFinal = await scanItemRowsViaPageDown(
        finalTblRaw,
        finalRows,
        isMultiObdSplit
          ? null
          : (rowsSoFar) => activeKeys.every((mk) => matchSapRowsForPlan(rowsSoFar, mk, workPlan[mk].itm).length > 0),
        { returnToTop: true, maxHops: 5 }
      );
      if (pgFinal && pgFinal.rows) finalRows = pgFinal.rows;
    }`,
    'v814 final pgFinal'
  );
  return c;
}

function buildRollbackContentV813(contentV814: string): string {
  let c = contentV814;
  c = replaceExactOnce(c, 'Auto-Punch Engine v8.14', 'Auto-Punch Engine v8.13', 'v813 header');
  c = replaceExactOnce(c, "'GD · VL01N v8.14'", "'GD · VL01N v8.13'", 'v813 hud title');
  c = replaceExactOnce(c, "version: '8.14.0',", "version: '8.13.0',", 'v813 export version');
  c = replaceExactOnce(
    c,
    `  const DRIVER_CONTACT_REJECT_RE = /actual\\s*vehicle|vehicle\\s*no|\\bveh\\b|security|supervisor|remarks|exchange|gate\\s*entry|gr\\/|mge|mrn|unloading\\s*slip|bill\\s*no|challan|driver\\s*name|\\bin\\b|incoming|date|time/i;

  function getNearestLeftLabelText(inp) {
    if (!inp || !isVisible(inp)) return '';
    const iRect = inp.getBoundingClientRect();
    const iMidY = iRect.top + iRect.height / 2;
    const nodes = document.querySelectorAll('label, span, td, th, div, bdi');
    let bestTxt = '';
    let bestDist = Infinity;
    for (let i = 0; i < nodes.length; i++) {
      const n = nodes[i];
      if (!n || (hudEl && hudEl.contains(n)) || n.contains(inp) || n.children.length > 2) continue;
      if (!isVisible(n)) continue;
      const txt = (n.textContent || '').replace(/\\u00a0/g, ' ').replace(/\\s+/g, ' ').trim();
      if (!txt || txt.length > 40 || !/[a-z]{2,}/i.test(txt)) continue;
      const r = n.getBoundingClientRect();
      if (Math.abs((r.top + r.height / 2) - iMidY) > 18) continue;
      const dx = iRect.left - r.right;
      if (dx < -6 || dx > 190) continue;
      if (dx < bestDist) {
        bestDist = dx;
        bestTxt = txt;
      }
    }
    return bestTxt;
  }

  function getInputFullLabelMeta(inp) {
    if (!inp) return '';
    const parts = [
      inp.getAttribute ? (inp.getAttribute('aria-label') || '') : '',
      inp.getAttribute ? (inp.getAttribute('title') || '') : '',
      inp.getAttribute ? (inp.getAttribute('name') || '') : '',
      inp.getAttribute ? (inp.getAttribute('id') || '') : '',
    ];
    try {
      const labelledBy = inp.getAttribute ? (inp.getAttribute('aria-labelledby') || '') : '';
      if (labelledBy) {
        labelledBy.split(/\\s+/).forEach((lid) => {
          const ln = lid ? document.getElementById(lid) : null;
          if (ln && ln.textContent) parts.push(ln.textContent);
        });
      }
      if (inp.id) {
        const forLbl = document.querySelector('label[for="' + CSS.escape(inp.id) + '"]');
        if (forLbl && forLbl.textContent) parts.push(forLbl.textContent);
      }
    } catch (e) {}
    return parts.join(' ').replace(/\\u00a0/g, ' ').replace(/\\s+/g, ' ').trim();
  }

  function isDriverContactCandidateInvalid(inp) {
    if (!inp || !isEditableInput(inp)) return true;
    const meta = getInputFullLabelMeta(inp);
    const leftLbl = getNearestLeftLabelText(inp);
    if (leftLbl && DRIVER_CONTACT_REJECT_RE.test(leftLbl)) return true;
    if (meta && /actual\\s*vehicle|vehicle\\s*no|security|supervisor|remarks|driver\\s*name|bill\\s*no|challan|gate\\s*entry|unloading\\s*slip|mrn|mge|gr\\//i.test(meta)) return true;
    if (leftLbl && /\\bin\\b|incoming/i.test(leftLbl) && !/\\bout\\b/i.test(leftLbl)) return true;
    if (meta && /contact.*\\bin\\b|mob.*\\bin\\b|incoming/i.test(meta) && !/out/i.test(meta)) return true;
    return false;
  }

  function hasInterveningLabelBetween(leftRect, rightRect, midY) {
    const nodes = document.querySelectorAll('label, span, td, th, div, bdi');
    for (let i = 0; i < nodes.length; i++) {
      const n = nodes[i];
      if (!n || (hudEl && hudEl.contains(n)) || n.children.length > 2) continue;
      if (!isVisible(n)) continue;
      const txt = (n.textContent || '').replace(/\\u00a0/g, ' ').replace(/\\s+/g, ' ').trim();
      if (!txt || txt.length < 3 || txt.length > 40 || !/[a-z]{3,}/i.test(txt)) continue;
      const r = n.getBoundingClientRect();
      if (Math.abs((r.top + r.height / 2) - midY) > 16) continue;
      if (r.left >= leftRect.right - 2 && r.right <= rightRect.left + 4) return true;
    }
    return false;
  }

  function findDriverContactOutField() {
    const cal = getCalEl('driverContactField');
    if (cal && !isDriverContactCandidateInvalid(cal)) return cal;

    const inputs = document.querySelectorAll('input');
    for (let i = 0; i < inputs.length; i++) {
      const inp = inputs[i];
      if (!isEditableInput(inp)) continue;
      if (hudEl && hudEl.contains(inp)) continue;
      const meta = getInputFullLabelMeta(inp);
      if (/driver.*contact.*out|contact.*no\\.?\\s*out|driver.*mob.*out/i.test(meta) && !isDriverContactCandidateInvalid(inp)) {
        return inp;
      }
    }

    const labelPatterns = [/^driver\\s*contact\\s*no\\.?\\s*out\\s*:?\\*?$/i, /^contact\\s*no\\.?\\s*out\\s*:?\\*?$/i];
    const labelNodes = document.querySelectorAll('label, span, td, th, div, bdi');
    for (let p = 0; p < labelPatterns.length; p++) {
      const pat = labelPatterns[p];
      for (let i = 0; i < labelNodes.length; i++) {
        const lbl = labelNodes[i];
        if (hudEl && hudEl.contains(lbl)) continue;
        if (lbl.children.length > 3) continue;
        if (!isVisible(lbl)) continue;
        const txt = (lbl.textContent || '').replace(/\\u00a0/g, ' ').replace(/\\s+/g, ' ').trim();
        if (!txt || txt.length > 36) continue;
        if (DRIVER_CONTACT_REJECT_RE.test(txt)) continue;
        if (!pat.test(txt)) continue;

        const forId = lbl.getAttribute('for');
        if (forId) {
          const byFor = document.getElementById(forId);
          if (byFor && !isDriverContactCandidateInvalid(byFor)) return byFor;
        }

        const cell = lbl.closest('td, th') || lbl;
        let sib = cell.nextElementSibling;
        for (let hops = 0; hops < 2 && sib; hops++) {
          const inp = sib.tagName === 'INPUT' ? sib : (sib.querySelector ? sib.querySelector('input') : null);
          if (inp && isEditableInput(inp)) {
            if (!isDriverContactCandidateInvalid(inp)) return inp;
            break;
          }
          const sibTxt = (sib.textContent || '').replace(/\\u00a0/g, ' ').replace(/\\s+/g, ' ').trim();
          if (sibTxt && /[a-z]{3,}/i.test(sibTxt)) break;
          sib = sib.nextElementSibling;
        }

        const lRect = lbl.getBoundingClientRect();
        const lMidY = lRect.top + lRect.height / 2;
        let best = null;
        let bestDist = Infinity;
        for (let k = 0; k < inputs.length; k++) {
          const inp = inputs[k];
          if (!isEditableInput(inp) || (hudEl && hudEl.contains(inp))) continue;
          const iRect = inp.getBoundingClientRect();
          if (Math.abs((iRect.top + iRect.height / 2) - lMidY) > 18) continue;
          const dx = iRect.left - lRect.right;
          if (dx < -4 || dx > 160) continue;
          if (hasInterveningLabelBetween(lRect, iRect, lMidY)) continue;
          if (isDriverContactCandidateInvalid(inp)) continue;
          if (dx < bestDist) { bestDist = dx; best = inp; }
        }
        if (best) return best;
      }
    }
    return null;
  }`,
    `  function findDriverContactOutField() {
    const cal = getCalEl('driverContactField');
    if (cal) return cal;

    const inputs = document.querySelectorAll('input');
    for (let i = 0; i < inputs.length; i++) {
      const inp = inputs[i];
      if (!isEditableInput(inp)) continue;
      if (hudEl && hudEl.contains(inp)) continue;
      const meta = [
        inp.getAttribute('aria-label') || '',
        inp.getAttribute('title') || '',
        inp.getAttribute('name') || '',
        inp.getAttribute('id') || '',
      ].join(' ');
      if (/driver.*contact.*out|contact.*no\\.?\\s*out|driver.*mob.*out/i.test(meta) && !/\\bin\\b|incoming|date|bill|challan|name/i.test(meta)) {
        return inp;
      }
    }
    return findInputRightOfLabel(
      [/driver\\s*contact\\s*no\\.?\\s*out\\s*:?\\*?$/i, /contact\\s*no\\.?\\s*out\\s*:?\\*?$/i],
      [/\\bin\\b/i, /incoming/i, /date/i, /bill/i, /challan/i, /name/i, /gr\\//i, /mge/i, /mrn/i, /slip/i]
    );
  }`,
    'v813 findDriverContactOutField'
  );
  c = replaceExactOnce(
    c,
    `  async function scanItemRowsViaPageDown(baseTbl, seedRows, stopEarlyFn, opts) {
    const startTbl = baseTbl || detectItemTable();
    if (!startTbl || !Array.isArray(startTbl.rows) || startTbl.rows.length === 0) return null;
    const returnToTop = !(opts && opts.returnToTop === false);
    const maxHops = Math.max(1, Math.min(15, Number((opts && opts.maxHops) || 6)));
    const pgAcc = [];
    const pgSeen = new Set();
    (Array.isArray(seedRows) && seedRows.length > 0 ? seedRows : startTbl.rows).forEach((r) => mergeScannedRow(pgAcc, pgSeen, r));
    const rowSig = (t) => (t && Array.isArray(t.rows))
      ? t.rows.map((r) => (r.itm || '') + ':' + (r.matNorm || '')).join('|')
      : '';
    const pickFocusAnchor = (t, useLast) => {
      if (!t || !Array.isArray(t.rows) || t.rows.length === 0) return (t && t.headerRow) || document.activeElement || document.body;
      const idx = useLast ? t.rows.length - 1 : 0;
      const rPick = t.rows[idx] || t.rows[0];
      if (rPick && rPick.qtyCell) {
        const inp = rPick.qtyCell.tagName === 'INPUT' ? rPick.qtyCell : (rPick.qtyCell.querySelector ? rPick.qtyCell.querySelector('input, [tabindex]') : null);
        if (inp) return inp;
      }
      if (rPick && rPick.matCell) {
        const inp2 = rPick.matCell.tagName === 'INPUT' ? rPick.matCell : (rPick.matCell.querySelector ? rPick.matCell.querySelector('input, [tabindex]') : null);
        if (inp2) return inp2;
      }
      return (rPick && (rPick.qtyCell || rPick.matCell || rPick.tr)) || t.headerRow || document.activeElement || document.body;
    };
    const findTablePageBtn = (t, dir) => {
      try {
        const seed = (t && (t.headerRow || (t.rows && t.rows[0] && t.rows[0].tr))) || null;
        if (!seed) return null;
        let box = seed.parentElement;
        const reLabel = dir === 'down'
          ? /\\b(page\\s*down|next\\s*page|scroll\\s*down|one\\s*page\\s*down)\\b/i
          : /\\b(page\\s*up|prev(?:ious)?\\s*page|scroll\\s*up|one\\s*page\\s*up)\\b/i;
        for (let up = 0; up < 7 && box && box !== document.body && box !== document.documentElement; up++) {
          if (hudEl && hudEl.contains(box)) break;
          const btns = box.querySelectorAll('button, [role="button"], [title], [aria-label], [class*="Scrl"], [class*="scrl"]');
          for (let i = 0; i < btns.length; i++) {
            const el = btns[i];
            if (!isVisible(el) || isButtonDisabled(el) || isForbiddenNavEl(el)) continue;
            if (hudEl && hudEl.contains(el)) continue;
            const meta = [
              el.getAttribute('title') || '',
              el.getAttribute('aria-label') || '',
            ].join(' ').trim();
            if (meta && reLabel.test(meta)) return el;
            const cls = String(el.className || '');
            const idStr = String(el.id || '');
            if (dir === 'down' && /vscrl|urscrl|lsscrl/i.test(cls + ' ' + idStr) && /pagedn|pgdn|next|btn.*down|dwn/i.test(cls + ' ' + idStr) && !/hscrl|left|right|prev|\\bup\\b/i.test(cls + ' ' + idStr)) {
              return el;
            }
            if (dir === 'up' && /vscrl|urscrl|lsscrl/i.test(cls + ' ' + idStr) && /pageup|pgup|prev|btn.*up/i.test(cls + ' ' + idStr) && !/hscrl|left|right|next|down|dwn/i.test(cls + ' ' + idStr)) {
              return el;
            }
          }
          box = box.parentElement;
        }
      } catch (e) {}
      return null;
    };
    const fireKey = (el, key, code, keyCode) => {
      try { if (el && el.focus) el.focus(); } catch (e) {}
      try {
        const kOpts = { key, code, keyCode, which: keyCode, bubbles: true, cancelable: true };
        el.dispatchEvent(new KeyboardEvent('keydown', kOpts));
        el.dispatchEvent(new KeyboardEvent('keyup', kOpts));
      } catch (e) {}
    };
    const stepPage = async (fromTbl, dir, useLastAnchor) => {
      const prevSig = rowSig(fromTbl);
      const isDown = dir === 'down';
      const key = isDown ? 'PageDown' : 'PageUp';
      const kc = isDown ? 34 : 33;
      const liveTarget = pickFocusAnchor(fromTbl, useLastAnchor);
      fireKey(liveTarget, key, key, kc);
      await delay(340);
      await waitForSapReady(4000, 140, 'Scrolling virtual SAP rows...');
      let nextTbl = detectItemTable();
      if (!nextTbl || !nextTbl.rows || nextTbl.rows.length === 0) return { tbl: null, moved: false };
      let nextSig = rowSig(nextTbl);
      if (nextSig === prevSig) {
        await delay(280);
        await waitForSapReady(3000, 120, 'Waiting for virtual SAP rows...');
        const waitTbl = detectItemTable();
        if (waitTbl && waitTbl.rows && waitTbl.rows.length > 0) {
          nextTbl = waitTbl;
          nextSig = rowSig(nextTbl);
        }
      }
      // Fallback: if synthetic PageDown/PageUp key was ignored by SAP WebGUI virtual table, click its native vertical page button once
      if (nextSig === prevSig) {
        const sbBtn = findTablePageBtn(nextTbl, dir);
        if (sbBtn) {
          try { sapClick(sbBtn); } catch (e) {}
          await delay(340);
          await waitForSapReady(4000, 140, 'Scrolling SAP table page...');
          const sbTbl = detectItemTable();
          if (sbTbl && sbTbl.rows && sbTbl.rows.length > 0) {
            nextTbl = sbTbl;
            nextSig = rowSig(nextTbl);
          }
        }
      }
      return { tbl: nextTbl, moved: nextSig !== prevSig };
    };

    let curTbl = startTbl;
    let didPageDown = 0;
    let retriedFocus = false;
    let matchedEarly = Boolean(stopEarlyFn && stopEarlyFn(pgAcc, curTbl));

    // Phase 1: Scan DOWN from current position
    for (let hop = 0; hop < maxHops && !matchedEarly; hop++) {
      const stepRes = await stepPage(curTbl, 'down', retriedFocus);
      if (!stepRes.tbl) break;
      curTbl = stepRes.tbl;
      curTbl.rows.forEach((r) => mergeScannedRow(pgAcc, pgSeen, r));
      if (stopEarlyFn && stopEarlyFn(pgAcc, curTbl)) {
        matchedEarly = true;
        break;
      }
      if (!stepRes.moved) {
        if (!retriedFocus && curTbl.rows.length >= 2) {
          retriedFocus = true;
          continue;
        }
        break;
      }
      didPageDown += 1;
      retriedFocus = false;
    }

    // Phase 2: Bidirectional UP sweep!
    // Runs whenever:
    //  - returnToTop is true (full scan / Final Verification returns to row 1 AND merges any missed top rows), OR
    //  - stopEarlyFn was NOT yet satisfied going down (e.g. Batch Split / Delete started on page 2 and target sits on page 1!)
    const needUpSweep = (returnToTop && (didPageDown > 0 || !stopEarlyFn)) || (!matchedEarly && Boolean(stopEarlyFn));
    if (needUpSweep) {
      const maxUpHops = returnToTop ? Math.max(didPageDown + 2, maxHops) : maxHops;
      let upRetried = false;
      for (let up = 0; up < maxUpHops; up++) {
        if (!returnToTop && stopEarlyFn && stopEarlyFn(pgAcc, curTbl)) break;
        const upRes = await stepPage(detectItemTable() || curTbl, 'up', upRetried);
        if (!upRes.tbl) break;
        curTbl = upRes.tbl;
        curTbl.rows.forEach((r) => mergeScannedRow(pgAcc, pgSeen, r));
        if (!returnToTop && stopEarlyFn && stopEarlyFn(pgAcc, curTbl)) break;
        if (!upRes.moved) {
          if (!upRetried && curTbl.rows.length >= 2) {
            upRetried = true;
            continue;
          }
          break;
        }
        upRetried = false;
      }
      if (returnToTop) {
        await waitForSapReady(2500, 110);
        const backTbl = detectItemTable();
        if (backTbl && backTbl.rows && backTbl.rows.length > 0) curTbl = backTbl;
      }
    }
    return { tbl: curTbl, rows: pgAcc, didPageDown };
  }`,
    `  async function scanItemRowsViaPageDown(baseTbl, seedRows, stopEarlyFn, opts) {
    const startTbl = baseTbl || detectItemTable();
    if (!startTbl || !Array.isArray(startTbl.rows) || startTbl.rows.length === 0) return null;
    const returnToTop = !(opts && opts.returnToTop === false);
    const maxHops = Math.max(1, Math.min(8, Number((opts && opts.maxHops) || 5)));
    const pgAcc = [];
    const pgSeen = new Set();
    (Array.isArray(seedRows) && seedRows.length > 0 ? seedRows : startTbl.rows).forEach((r) => mergeScannedRow(pgAcc, pgSeen, r));
    const pickFocusAnchor = (t) => {
      if (!t || !Array.isArray(t.rows) || t.rows.length === 0) return (t && t.headerRow) || document.activeElement || document.body;
      const r0 = t.rows[0];
      if (r0 && r0.qtyCell) {
        const inp = r0.qtyCell.tagName === 'INPUT' ? r0.qtyCell : (r0.qtyCell.querySelector ? r0.qtyCell.querySelector('input, [tabindex]') : null);
        if (inp) return inp;
      }
      if (r0 && r0.matCell) {
        const inp2 = r0.matCell.tagName === 'INPUT' ? r0.matCell : (r0.matCell.querySelector ? r0.matCell.querySelector('input, [tabindex]') : null);
        if (inp2) return inp2;
      }
      return (r0 && (r0.qtyCell || r0.matCell || r0.tr)) || t.headerRow || document.activeElement || document.body;
    };
    let curTbl = startTbl;
    let lastSig = startTbl.rows.map((r) => (r.itm || '') + ':' + (r.matNorm || '')).join('|');
    let didPageDown = 0;
    for (let hop = 0; hop < maxHops; hop++) {
      if (stopEarlyFn && stopEarlyFn(pgAcc, curTbl)) break;
      const liveTarget = pickFocusAnchor(curTbl);
      try { if (liveTarget && liveTarget.focus) liveTarget.focus(); } catch (e) {}
      try {
        const pdOpts = { key: 'PageDown', code: 'PageDown', keyCode: 34, which: 34, bubbles: true, cancelable: true };
        liveTarget.dispatchEvent(new KeyboardEvent('keydown', pdOpts));
        liveTarget.dispatchEvent(new KeyboardEvent('keyup', pdOpts));
      } catch (e) {}
      didPageDown += 1;
      await delay(260);
      await waitForSapReady(3000, 120, 'Scrolling virtual SAP rows...');
      const pgTbl = detectItemTable();
      if (!pgTbl || !pgTbl.rows || pgTbl.rows.length === 0) break;
      curTbl = pgTbl;
      const curSig = pgTbl.rows.map((r) => (r.itm || '') + ':' + (r.matNorm || '')).join('|');
      pgTbl.rows.forEach((r) => mergeScannedRow(pgAcc, pgSeen, r));
      if (curSig === lastSig) break;
      lastSig = curSig;
    }
    if (didPageDown > 0 && returnToTop) {
      for (let up = 0; up < didPageDown; up++) {
        const topTarget = pickFocusAnchor(detectItemTable() || curTbl);
        try { if (topTarget && topTarget.focus) topTarget.focus(); } catch (e) {}
        try {
          const puOpts = { key: 'PageUp', code: 'PageUp', keyCode: 33, which: 33, bubbles: true, cancelable: true };
          topTarget.dispatchEvent(new KeyboardEvent('keydown', puOpts));
          topTarget.dispatchEvent(new KeyboardEvent('keyup', puOpts));
        } catch (e) {}
        await delay(140);
      }
      await waitForSapReady(2500, 100);
      const backTbl = detectItemTable();
      if (backTbl && backTbl.rows && backTbl.rows.length > 0) curTbl = backTbl;
    }
    return { tbl: curTbl, rows: pgAcc, didPageDown };
  }`,
    'v813 scanItemRowsViaPageDown'
  );
  c = replaceExactOnce(
    c,
    `      // Fast virtual-scroll fallback (PageDown) whenever any demand SKU is still missing — even if an outer DOM vScroller existed (SAP WebGUI virtualizes rows past row 8)
      if (initialKeys.some((mk) => matchSapRowsForPlan(scannedRows, mk, workPlan[mk].itm).length === 0)) {`,
    `      // Fast virtual-scroll fallback (PageDown max 5 hops) ONLY if demand SKU still missing & no DOM vScroller found (e.g. SAP 8-row Overview with 10+ SKUs)
      if (!findVerticalItemScroller(tbl) && initialKeys.some((mk) => matchSapRowsForPlan(scannedRows, mk, workPlan[mk].itm).length === 0)) {`,
    'v813 initial pgRes'
  );
  c = replaceExactOnce(
    c,
    `      } else if (extraRows.length === 0 && (isMultiObdSplit || curTbl.rows.length >= 7 || (Array.isArray(scannedRows) && scannedRows.some((r) => isRowExtraForActivePlan(r, scannedRows, workPlan, activeKeys, sharedRowOpts))))) {`,
    `      } else if (extraRows.length === 0 && !vScroller && (isMultiObdSplit || curTbl.rows.length >= 7)) {`,
    'v813 delPass pgDel'
  );
  c = replaceExactOnce(
    c,
    `            sharedSoSafeStop: Boolean(isSharedSo),
            hiddenDemandSafeStop: true,
            msg: '⛔ SAFETY STOP: Demand SKU '`,
    `            sharedSoSafeStop: Boolean(isSharedSo),
            msg: '⛔ SAFETY STOP: Demand SKU '`,
    'v813 hiddenDemandSafeStop prop'
  );
  c = replaceExactOnce(
    c,
    `    }
    if (
      activeKeys.some((mk) => matchSapRowsForPlan(finalRows, mk, workPlan[mk].itm).length === 0) ||
      (!finalScroller && ((isMultiObdSplit && activeKeys.length > 7) || (finalRows.length >= 7 && activeKeys.length > 7)))
    ) {`,
    `    } else if (
      activeKeys.some((mk) => matchSapRowsForPlan(finalRows, mk, workPlan[mk].itm).length === 0) ||
      (isMultiObdSplit && activeKeys.length > 7) ||
      (finalRows.length >= 7 && activeKeys.length > 7)
    ) {`,
    'v813 final pgFinal'
  );
  c = replaceExactOnce(
    c,
    `      const mobEl = findDriverContactOutField();
      if (!mobEl || isDriverContactCandidateInvalid(mobEl)) {
        return { ok: true, skipped: true };
      }`,
    `      const mobEl = findDriverContactOutField();
      if (!mobEl) {
        return { ok: true, skipped: true };
      }`,
    'v813 fillDriverContactOutOptional'
  );
  c = replaceExactOnce(
    c,
    `      const canSkipVerifiedErr = currentState.skipOnError !== false && !isSplitJob && !isSharedJob && !d.sharedSoSafeStop && !d.hiddenDemandSafeStop;
      if (d.wrongOpenOrder) {
        stopAutoRun('⏸ ' + (d.msg || 'Wrong Sales Order open on SAP! Open VL01N Initial screen.'));
      } else if (d.sharedSoSafeStop || isSharedJob) {
        stopAutoRun('⛔ 03 RETAIL SAFE STOP (No Delete / No Skip): ' + (d.msg || 'Shared SO safety stop.'));
      } else if (d.hiddenDemandSafeStop) {
        stopAutoRun(d.msg || '⛔ SAFETY STOP: Hidden demand SKU found after scroll — paused safely!');`,
    `      const canSkipVerifiedErr = currentState.skipOnError !== false && !isSplitJob && !isSharedJob && !d.sharedSoSafeStop;
      if (d.wrongOpenOrder) {
        stopAutoRun('⏸ ' + (d.msg || 'Wrong Sales Order open on SAP! Open VL01N Initial screen.'));
      } else if (d.sharedSoSafeStop || isSharedJob) {
        stopAutoRun('⛔ 03 RETAIL SAFE STOP (No Delete / No Skip): ' + (d.msg || 'Shared SO safety stop.'));`,
    'v813 hiddenDemandSafeStop handler'
  );
  return c;
}

function buildRollbackContentV812(contentV813: string): string {
  let c = contentV813;
  c = replaceExactOnce(c, 'Auto-Punch Engine v8.13', 'Auto-Punch Engine v8.12', 'v812 header');
  c = replaceExactOnce(c, "'GD · VL01N v8.13'", "'GD · VL01N v8.12'", 'v812 hud title');
  c = replaceExactOnce(c, "version: '8.13.0',", "version: '8.12.0',", 'v812 export version');
  c = replaceExactOnce(
    c,
    `  async function scanItemRowsViaPageDown(baseTbl, seedRows, stopEarlyFn, opts) {
    const startTbl = baseTbl || detectItemTable();
    if (!startTbl || !Array.isArray(startTbl.rows) || startTbl.rows.length === 0) return null;
    const returnToTop = !(opts && opts.returnToTop === false);
    const maxHops = Math.max(1, Math.min(8, Number((opts && opts.maxHops) || 5)));
    const pgAcc = [];
    const pgSeen = new Set();
    (Array.isArray(seedRows) && seedRows.length > 0 ? seedRows : startTbl.rows).forEach((r) => mergeScannedRow(pgAcc, pgSeen, r));
    const pickFocusAnchor = (t) => {
      if (!t || !Array.isArray(t.rows) || t.rows.length === 0) return (t && t.headerRow) || document.activeElement || document.body;
      const r0 = t.rows[0];
      if (r0 && r0.qtyCell) {
        const inp = r0.qtyCell.tagName === 'INPUT' ? r0.qtyCell : (r0.qtyCell.querySelector ? r0.qtyCell.querySelector('input, [tabindex]') : null);
        if (inp) return inp;
      }
      if (r0 && r0.matCell) {
        const inp2 = r0.matCell.tagName === 'INPUT' ? r0.matCell : (r0.matCell.querySelector ? r0.matCell.querySelector('input, [tabindex]') : null);
        if (inp2) return inp2;
      }
      return (r0 && (r0.qtyCell || r0.matCell || r0.tr)) || t.headerRow || document.activeElement || document.body;
    };
    let curTbl = startTbl;
    let lastSig = startTbl.rows.map((r) => (r.itm || '') + ':' + (r.matNorm || '')).join('|');
    let didPageDown = 0;
    for (let hop = 0; hop < maxHops; hop++) {
      if (stopEarlyFn && stopEarlyFn(pgAcc, curTbl)) break;
      const liveTarget = pickFocusAnchor(curTbl);
      try { if (liveTarget && liveTarget.focus) liveTarget.focus(); } catch (e) {}
      try {
        const pdOpts = { key: 'PageDown', code: 'PageDown', keyCode: 34, which: 34, bubbles: true, cancelable: true };
        liveTarget.dispatchEvent(new KeyboardEvent('keydown', pdOpts));
        liveTarget.dispatchEvent(new KeyboardEvent('keyup', pdOpts));
      } catch (e) {}
      didPageDown += 1;
      await delay(260);
      await waitForSapReady(3000, 120, 'Scrolling virtual SAP rows...');
      const pgTbl = detectItemTable();
      if (!pgTbl || !pgTbl.rows || pgTbl.rows.length === 0) break;
      curTbl = pgTbl;
      const curSig = pgTbl.rows.map((r) => (r.itm || '') + ':' + (r.matNorm || '')).join('|');
      pgTbl.rows.forEach((r) => mergeScannedRow(pgAcc, pgSeen, r));
      if (curSig === lastSig) break;
      lastSig = curSig;
    }
    if (didPageDown > 0 && returnToTop) {
      for (let up = 0; up < didPageDown; up++) {
        const topTarget = pickFocusAnchor(detectItemTable() || curTbl);
        try { if (topTarget && topTarget.focus) topTarget.focus(); } catch (e) {}
        try {
          const puOpts = { key: 'PageUp', code: 'PageUp', keyCode: 33, which: 33, bubbles: true, cancelable: true };
          topTarget.dispatchEvent(new KeyboardEvent('keydown', puOpts));
          topTarget.dispatchEvent(new KeyboardEvent('keyup', puOpts));
        } catch (e) {}
        await delay(140);
      }
      await waitForSapReady(2500, 100);
      const backTbl = detectItemTable();
      if (backTbl && backTbl.rows && backTbl.rows.length > 0) curTbl = backTbl;
    }
    return { tbl: curTbl, rows: pgAcc, didPageDown };
  }\n\n`,
    '',
    'v812 helper'
  );
  c = replaceExactOnce(
    c,
    `      // Fast virtual-scroll fallback (PageDown max 5 hops) ONLY if demand SKU still missing & no DOM vScroller found (e.g. SAP 8-row Overview with 10+ SKUs)
      if (!findVerticalItemScroller(tbl) && initialKeys.some((mk) => matchSapRowsForPlan(scannedRows, mk, workPlan[mk].itm).length === 0)) {
        const pgRes = await scanItemRowsViaPageDown(tbl, scannedRows, (rowsSoFar) =>
          initialKeys.every((mk) => matchSapRowsForPlan(rowsSoFar, mk, workPlan[mk].itm).length > 0)
        );
        if (pgRes) {
          scannedRows = pgRes.rows;
          if (pgRes.tbl && pgRes.tbl.rows && pgRes.tbl.rows.length > 0) tbl = pgRes.tbl;
        }
      }`,
    `      // Fast virtual-scroll fallback (PageDown max 4 hops) ONLY if demand SKU still missing & no DOM vScroller found (e.g. SAP 8-row Overview with 10+ SKUs)
      if (!findVerticalItemScroller(tbl) && initialKeys.some((mk) => matchSapRowsForPlan(scannedRows, mk, workPlan[mk].itm).length === 0)) {
        const pgAcc = [];
        const pgSeen = new Set();
        scannedRows.forEach((r) => mergeScannedRow(pgAcc, pgSeen, r));
        const focusAnchor = (tbl.rows[0] && (tbl.rows[0].qtyCell || tbl.rows[0].matCell || tbl.rows[0].tr)) || tbl.headerRow;
        let lastSig = scannedRows.map((r) => (r.itm || '') + ':' + (r.matNorm || '')).join('|');
        let didPageDown = 0;
        for (let hop = 0; hop < 4; hop++) {
          if (initialKeys.every((mk) => matchSapRowsForPlan(pgAcc, mk, workPlan[mk].itm).length > 0)) break;
          const liveTarget = (focusAnchor && focusAnchor.isConnected !== false) ? focusAnchor : (document.activeElement || document.body);
          try { if (liveTarget && liveTarget.focus) liveTarget.focus(); } catch (e) {}
          try {
            const pdOpts = { key: 'PageDown', code: 'PageDown', keyCode: 34, which: 34, bubbles: true, cancelable: true };
            liveTarget.dispatchEvent(new KeyboardEvent('keydown', pdOpts));
            liveTarget.dispatchEvent(new KeyboardEvent('keyup', pdOpts));
          } catch (e) {}
          didPageDown += 1;
          await delay(260);
          await waitForSapReady(3000, 120, 'Scrolling virtual SAP rows...');
          const pgTbl = detectItemTable();
          if (!pgTbl || !pgTbl.rows || pgTbl.rows.length === 0) break;
          const curSig = pgTbl.rows.map((r) => (r.itm || '') + ':' + (r.matNorm || '')).join('|');
          pgTbl.rows.forEach((r) => mergeScannedRow(pgAcc, pgSeen, r));
          if (curSig === lastSig) break;
          lastSig = curSig;
        }
        if (didPageDown > 0) {
          scannedRows = pgAcc;
          const topTarget = document.activeElement || document.body;
          for (let up = 0; up < didPageDown; up++) {
            try {
              const puOpts = { key: 'PageUp', code: 'PageUp', keyCode: 33, which: 33, bubbles: true, cancelable: true };
              topTarget.dispatchEvent(new KeyboardEvent('keydown', puOpts));
              topTarget.dispatchEvent(new KeyboardEvent('keyup', puOpts));
            } catch (e) {}
            await delay(140);
          }
          await waitForSapReady(2500, 100);
          const backTbl = detectItemTable();
          if (backTbl && backTbl.rows && backTbl.rows.length > 0) tbl = backTbl;
        }
      }`,
    'v812 initial pageDown'
  );
  c = replaceExactOnce(
    c,
    `      } else if (extraRows.length === 0 && !vScroller && (isMultiObdSplit || curTbl.rows.length >= 7)) {
        // Virtual 8-row SAP Overview fallback: check rows past row 8 via PageDown so extra lines are deleted cleanly!
        let foundExtraOnPg = false;
        const pgDel = await scanItemRowsViaPageDown(
          curTbl,
          curTbl.rows,
          (_acc, pgT) => {
            if (pgT && pgT.rows && pgT.rows.some((r) => isRowExtraForActivePlan(r, pgT.rows, workPlan, activeKeys, sharedRowOpts))) {
              foundExtraOnPg = true;
              return true;
            }
            return false;
          },
          { returnToTop: false, maxHops: 5 }
        );
        if (foundExtraOnPg && pgDel && pgDel.tbl) {
          curTbl = pgDel.tbl;
          extraRows = curTbl.rows.filter((r) => isRowExtraForActivePlan(r, curTbl.rows, workPlan, activeKeys, sharedRowOpts));
        } else if (pgDel && pgDel.didPageDown > 0) {
          for (let up = 0; up < pgDel.didPageDown; up++) {
            const topT = document.activeElement || document.body;
            try {
              const puOpts = { key: 'PageUp', code: 'PageUp', keyCode: 33, which: 33, bubbles: true, cancelable: true };
              topT.dispatchEvent(new KeyboardEvent('keydown', puOpts));
              topT.dispatchEvent(new KeyboardEvent('keyup', puOpts));
            } catch (e) {}
            await delay(140);
          }
          await waitForSapReady(2000, 100);
          curTbl = detectItemTable() || curTbl;
        }
      }`,
    `      }`,
    'v812 delete pageDown'
  );
  c = replaceExactOnce(
    c,
    `    if (finalScroller) {
      // On multi-OBD splits or 8+ line orders, scan ALL rows (do not stop early) so leftovers past row 8 are caught too!
      const scFinal = await scanAllItemRowsAcrossScroll(
        finalScroller,
        (isMultiObdSplit || activeKeys.length > 7)
          ? null
          : (rowsSoFar) => activeKeys.every((mk) => matchSapRowsForPlan(rowsSoFar, mk, workPlan[mk].itm).length > 0)
      );
      if (scFinal) finalRows = scFinal.rows;
    } else if (
      activeKeys.some((mk) => matchSapRowsForPlan(finalRows, mk, workPlan[mk].itm).length === 0) ||
      (isMultiObdSplit && activeKeys.length > 7) ||
      (finalRows.length >= 7 && activeKeys.length > 7)
    ) {
      // Virtual 8-row SAP Overview fallback: verify ALL 9+ lines across PageDown before MULTI-OBD GUARD fires!
      const pgFinal = await scanItemRowsViaPageDown(
        finalTblRaw,
        finalRows,
        isMultiObdSplit
          ? null
          : (rowsSoFar) => activeKeys.every((mk) => matchSapRowsForPlan(rowsSoFar, mk, workPlan[mk].itm).length > 0),
        { returnToTop: true, maxHops: 5 }
      );
      if (pgFinal && pgFinal.rows) finalRows = pgFinal.rows;
    }`,
    `    if (finalScroller) {
      const scFinal = await scanAllItemRowsAcrossScroll(finalScroller, (rowsSoFar) =>
        activeKeys.every((mk) => matchSapRowsForPlan(rowsSoFar, mk, workPlan[mk].itm).length > 0)
      );
      if (scFinal) finalRows = scFinal.rows;
    }`,
    'v812 final pageDown'
  );
  return c;
}

function buildRollbackContentV811(contentV812: string): string {
  let c = contentV812;
  c = replaceExactOnce(c, 'Auto-Punch Engine v8.12', 'Auto-Punch Engine v8.11', 'v811 header');
  c = replaceExactOnce(c, "'GD · VL01N v8.12'", "'GD · VL01N v8.11'", 'v811 hud title');
  c = replaceExactOnce(c, "version: '8.12.0',", "version: '8.11.0',", 'v811 export version');
  c = replaceExactOnce(
    c,
    `\n  function findDriverContactOutField() {
    const cal = getCalEl('driverContactField');
    if (cal) return cal;

    const inputs = document.querySelectorAll('input');
    for (let i = 0; i < inputs.length; i++) {
      const inp = inputs[i];
      if (!isEditableInput(inp)) continue;
      if (hudEl && hudEl.contains(inp)) continue;
      const meta = [
        inp.getAttribute('aria-label') || '',
        inp.getAttribute('title') || '',
        inp.getAttribute('name') || '',
        inp.getAttribute('id') || '',
      ].join(' ');
      if (/driver.*contact.*out|contact.*no\\.?\\s*out|driver.*mob.*out/i.test(meta) && !/\\bin\\b|incoming|date|bill|challan|name/i.test(meta)) {
        return inp;
      }
    }
    return findInputRightOfLabel(
      [/driver\\s*contact\\s*no\\.?\\s*out\\s*:?\\*?$/i, /contact\\s*no\\.?\\s*out\\s*:?\\*?$/i],
      [/\\bin\\b/i, /incoming/i, /date/i, /bill/i, /challan/i, /name/i, /gr\\//i, /mge/i, /mrn/i, /slip/i]
    );
  }\n`,
    '\n',
    'v811 findDriverContactOutField'
  );
  c = replaceExactOnce(
    c,
    `\n  function fillDriverContactOutOptional() {
    try {
      const job = getActiveJob();
      const rawMob = (job && job.truck && job.truck.driverMobile) ? String(job.truck.driverMobile) : '';
      const cleanMob = rawMob.replace(/[^\\d+]/g, '').trim();
      if (!cleanMob || cleanMob.replace(/\\D/g, '').length < 6) {
        return { ok: true, skipped: true };
      }
      const mobEl = findDriverContactOutField();
      if (!mobEl) {
        return { ok: true, skipped: true };
      }
      const curVal = String(mobEl.value || '').replace(/[^\\d+]/g, '').trim();
      if (curVal === cleanMob) {
        return { ok: true, alreadySet: true, driverMobile: cleanMob };
      }
      flashEl(mobEl, '#0284c7');
      setSapInputValue(mobEl, cleanMob, false);
      return { ok: true, filled: true, driverMobile: cleanMob };
    } catch (e) {
      return { ok: true, skipped: true };
    }
  }\n`,
    '\n',
    'v811 fillDriverContactOutOptional'
  );
  c = replaceExactOnce(
    c,
    `    if (direct.ok) {
      fillDriverContactOutOptional();
      return direct;
    }`,
    `    if (direct.ok) return direct;`,
    'v811 step3 contact call'
  );
  c = replaceExactOnce(
    c,
    `      fillDriverContactOutOptional();\n      const v = fillVehicleOutNow(false);`,
    `      const v = fillVehicleOutNow(false);`,
    'v811 fillVehOnly contact call'
  );
  c = replaceExactOnce(
    c,
    `      fillDriverContactOutOptional();\n      const v = fillVehicleOutNow(true);`,
    `      const v = fillVehicleOutNow(true);`,
    'v811 fillVehPgi contact call'
  );
  c = replaceExactOnce(
    c,
    `      if (vfCheck) {\n        fillDriverContactOutOptional();\n        let gotVeh =`,
    `      if (vfCheck) {\n        let gotVeh =`,
    'v811 runPgi contact call'
  );
  c = replaceExactOnce(
    c,
    `    calBar.appendChild(makeBtn('Pick Mob', '#fff', '#0369a1', () => dispatchAction('START_PICK', { fieldKey: 'driverContactField', label: 'Driver Contact No Out Field' })));\n`,
    '',
    'v811 pick mob button'
  );
  return c;
}

function buildRollbackContentV810(contentV811: string): string {
  let c = contentV811;
  c = replaceExactOnce(c, 'Auto-Punch Engine v8.11', 'Auto-Punch Engine v8.10', 'v810 header');
  c = replaceExactOnce(c, "'GD · VL01N v8.11'", "'GD · VL01N v8.10'", 'v810 hud title');
  c = replaceExactOnce(c, "version: '8.11.0',", "version: '8.10.0',", 'v810 export version');
  c = replaceExactOnce(
    c,
    `    const scrollers = document.querySelectorAll('[class*="urST"], [class*="lsTbl"], [class*="lsScroll"], [class*="lsST"], [role="grid"], [id*="tbl"], [id*="grid"]');
    for (let i = 0; i < scrollers.length; i++) {
      const s = scrollers[i];
      if (hudEl && hudEl.contains(s)) continue;
      if (s.scrollHeight > s.clientHeight + 20 && s.clientHeight >= 60 && s.contains(anchor)) return s;
    }`,
    `    const scrollers = document.querySelectorAll('[class*="urST"], [class*="lsTbl"], [role="grid"]');
    for (let i = 0; i < scrollers.length; i++) {
      const s = scrollers[i];
      if (hudEl && hudEl.contains(s)) continue;
      if (s.scrollHeight > s.clientHeight + 24 && s.clientHeight >= 60 && s.contains(anchor)) return s;
    }`,
    'v810 vScroller'
  );
  c = replaceExactOnce(
    c,
    `      // Fast virtual-scroll fallback (PageDown max 4 hops) ONLY if demand SKU still missing & no DOM vScroller found (e.g. SAP 8-row Overview with 10+ SKUs)
      if (!findVerticalItemScroller(tbl) && initialKeys.some((mk) => matchSapRowsForPlan(scannedRows, mk, workPlan[mk].itm).length === 0)) {
        const pgAcc = [];
        const pgSeen = new Set();
        scannedRows.forEach((r) => mergeScannedRow(pgAcc, pgSeen, r));
        const focusAnchor = (tbl.rows[0] && (tbl.rows[0].qtyCell || tbl.rows[0].matCell || tbl.rows[0].tr)) || tbl.headerRow;
        let lastSig = scannedRows.map((r) => (r.itm || '') + ':' + (r.matNorm || '')).join('|');
        let didPageDown = 0;
        for (let hop = 0; hop < 4; hop++) {
          if (initialKeys.every((mk) => matchSapRowsForPlan(pgAcc, mk, workPlan[mk].itm).length > 0)) break;
          const liveTarget = (focusAnchor && focusAnchor.isConnected !== false) ? focusAnchor : (document.activeElement || document.body);
          try { if (liveTarget && liveTarget.focus) liveTarget.focus(); } catch (e) {}
          try {
            const pdOpts = { key: 'PageDown', code: 'PageDown', keyCode: 34, which: 34, bubbles: true, cancelable: true };
            liveTarget.dispatchEvent(new KeyboardEvent('keydown', pdOpts));
            liveTarget.dispatchEvent(new KeyboardEvent('keyup', pdOpts));
          } catch (e) {}
          didPageDown += 1;
          await delay(260);
          await waitForSapReady(3000, 120, 'Scrolling virtual SAP rows...');
          const pgTbl = detectItemTable();
          if (!pgTbl || !pgTbl.rows || pgTbl.rows.length === 0) break;
          const curSig = pgTbl.rows.map((r) => (r.itm || '') + ':' + (r.matNorm || '')).join('|');
          pgTbl.rows.forEach((r) => mergeScannedRow(pgAcc, pgSeen, r));
          if (curSig === lastSig) break;
          lastSig = curSig;
        }
        if (didPageDown > 0) {
          scannedRows = pgAcc;
          const topTarget = document.activeElement || document.body;
          for (let up = 0; up < didPageDown; up++) {
            try {
              const puOpts = { key: 'PageUp', code: 'PageUp', keyCode: 33, which: 33, bubbles: true, cancelable: true };
              topTarget.dispatchEvent(new KeyboardEvent('keydown', puOpts));
              topTarget.dispatchEvent(new KeyboardEvent('keyup', puOpts));
            } catch (e) {}
            await delay(140);
          }
          await waitForSapReady(2500, 100);
          const backTbl = detectItemTable();
          if (backTbl && backTbl.rows && backTbl.rows.length > 0) tbl = backTbl;
        }
      }\n`,
    '',
    'v810 pageDown block'
  );
  c = replaceExactOnce(c, '    const autoDroppedMissingKeys = [];\n', '', 'v810 autoDropped decl');
  c = replaceExactOnce(c, '          autoDroppedMissingKeys.push(mk);\n', '', 'v810 autoDropped push');
  c = replaceExactOnce(
    c,
    `      // Safety Guard: NEVER delete a SAP row that matches a Demand SKU previously auto-dropped as missing/scrolled!
      if (autoDroppedMissingKeys.length > 0) {
        const hitHiddenDemand = extraRows.find((r) => autoDroppedMissingKeys.some((dk) => isMatMatch(dk, r.matNorm)));
        if (hitHiddenDemand) {
          lastLineReport = report;
          return {
            ok: false,
            verified: false,
            sharedSoSafeStop: Boolean(isSharedSo),
            msg: '⛔ SAFETY STOP: Demand SKU ' + hitHiddenDemand.mat + ' scroll/view ke baad SAP par mila — galat line delete se bachne ke liye ruka gaya! Dubara "2. Match & Prep" dabayein.',
            blockingErrors: ['Refused deleting hidden demand SKU: ' + hitHiddenDemand.mat],
            report,
          };
        }
      }\n`,
    '',
    'v810 hidden demand guard'
  );
  c = replaceExactOnce(
    c,
    `        if (visRemoved > extraRows.length) {
          lastLineReport = report;
          return {
            ok: false,
            verified: false,
            sharedSoSafeStop: Boolean(isSharedSo),
            msg: '⛔ SAFETY STOP: Bot ne ' + extraRows.length + ' extra line delete ki thi, lekin SAP ne ' + visRemoved + ' line delete kar di — galat OBD block kiya!',
            blockingErrors: ['Over-deleted rows: expected ' + extraRows.length + ', removed ' + visRemoved],
            report,
          };
        }\n`,
    '',
    'v810 over-delete guard'
  );
  c = replaceExactOnce(
    c,
    `      // Commit Vehicle Out via Enter immediately so SAP WebGUI LightSpeed saves it server-side BEFORE PGI/Save click!
      const v = fillVehicleOutNow(true);`,
    `      const v = fillVehicleOutNow(false);`,
    'v810 fillVeh pgi'
  );
  c = replaceExactOnce(
    c,
    `          const fv = fillVehicleOutNow(true);`,
    `          const fv = fillVehicleOutNow(false);`,
    'v810 runPgi fillVeh'
  );
  return c;
}

function buildRollbackContentV89(contentV810: string): string {
  let c = contentV810;
  c = replaceExactOnce(c, 'Auto-Punch Engine v8.10', 'Auto-Punch Engine v8.9', 'v89 header');
  c = replaceExactOnce(c, "'GD · VL01N v8.10'", "'GD · VL01N v8.9'", 'v89 hud title');
  c = replaceExactOnce(c, "version: '8.10.0',", "version: '8.9.0',", 'v89 export version');
  c = replaceExactOnce(
    c,
    `        if (!isVisible(b) || isButtonDisabled(b) || isForbiddenNavEl(b)) continue;
        const bId = String(b.id || '');
        const bLbl = cleanHdrText(getElLabel(b));
        if (bId === 'backBtn' || /-backBtn$/i.test(bId) || /\\b(back|exit|cancel|navigate\\s*back|delete|remove|log\\s*off|sign\\s*out|save|post\\s*goods\\s*issue|print|home)\\b/i.test(bLbl)) continue;`,
    `        if (!isVisible(b)) continue;`,
    'v89 findHeaderButton'
  );
  c = replaceExactOnce(
    c,
    `        verified: false,
        sharedSoSafeStop: Boolean(isSharedSo),
        msg: 'STOPPED! Unmatched SKU delete failed`,
    `        verified: false,
        msg: 'STOPPED! Unmatched SKU delete failed`,
    'v89 delete fail guard'
  );
  c = replaceExactOnce(
    c,
    `            const skippedListNow = Array.isArray(currentState.skippedLog) ? currentState.skippedLog : [];
            const isInSkip = skippedListNow.some((sk) => isSkipEntryForJob(sk, job.truck && job.truck.demandId, job.order.salesOrder, job.order.drCode, job.order.jobId));
            stopAutoRun(isInSkip
              ? 'DONE-LOCK: SO ' + job.order.salesOrder + ' pehle se DONE mark hai (double OBD block). Force dubara run karne ke liye "Ignore Done" OFF karein.'
              : 'DONE! Selected demand / order(s) already have OBDs.');`,
    `            stopAutoRun('DONE! Selected demand / order(s) already have OBDs.');`,
    'v89 done lock msg'
  );
  c = replaceExactOnce(
    c,
    `        const isSharedFatal = isSharedSoInQueue(aj);
        if (currentState.autoRun && currentState.autoRun.running && currentState.skipOnError !== false && !isSplitFatal && !isSharedFatal) {
          skipCurrentOrderAndContinue('SAP Block: ' + d.fatalPopup, true);
          return;
        }
        stopAutoRun((isSplitFatal ? '⛔ MULTI-OBD SAFE STOP: ' : (isSharedFatal ? '⛔ 03 RETAIL SAFE STOP (No Skip / No Exit): ' : 'SAP Block: ')) + d.fatalPopup);`,
    `        if (currentState.autoRun && currentState.autoRun.running && currentState.skipOnError !== false && !isSplitFatal) {
          skipCurrentOrderAndContinue('SAP Block: ' + d.fatalPopup, true);
          return;
        }
        stopAutoRun((isSplitFatal ? '⛔ MULTI-OBD SAFE STOP: ' : 'SAP Block: ') + d.fatalPopup);`,
    'v89 fatalPopup'
  );
  c = replaceExactOnce(
    c,
    `      const isSharedJob = isSharedSoInQueue(activeJ);
      const canSkipVerifiedErr = currentState.skipOnError !== false && !isSplitJob && !isSharedJob && !d.sharedSoSafeStop;
      if (d.wrongOpenOrder) {
        stopAutoRun('⏸ ' + (d.msg || 'Wrong Sales Order open on SAP! Open VL01N Initial screen.'));
      } else if (d.sharedSoSafeStop || isSharedJob) {`,
    `      const canSkipVerifiedErr = currentState.skipOnError !== false && !isSplitJob && !d.sharedSoSafeStop;
      if (d.wrongOpenOrder) {
        stopAutoRun('⏸ ' + (d.msg || 'Wrong Sales Order open on SAP! Open VL01N Initial screen.'));
      } else if (d.sharedSoSafeStop) {`,
    'v89 step2 shared guard'
  );
  return c;
}

export function buildFioriVl01nExtensionFiles(version: Vl01nBotVersionId = '8.17'): {
  fileName: string;
  files: Array<{ path: string; data: string | Uint8Array }>;
} {
  let manifestJson = EXT_MANIFEST_JSON;
  let backgroundJs = EXT_BACKGROUND_JS;
  let popupHtml = EXT_POPUP_HTML;
  let contentJs = EXT_CONTENT_JS;
  let readmeTxt = EXT_README_TXT;
  let fileName = 'GaadiDispatch_Fiori_VL01N_Bot_v8_17.zip';

  if (version !== '8.17') {
    contentJs = replaceExactOnce(contentJs, 'Auto-Punch Engine v8.17', 'Auto-Punch Engine v8.16', 'v816 header');
    contentJs = replaceExactOnce(contentJs, "'GD · VL01N v8.17'", "'GD · VL01N v8.16'", 'v816 hud title');
    contentJs = replaceExactOnce(contentJs, "version: '8.17.0',", "version: '8.16.0',", 'v816 export version');
    manifestJson = JSON.stringify(
      {
        ...JSON.parse(EXT_MANIFEST_JSON),
        version: '8.16.0',
        description:
          'Edge & Chrome SAP S/4HANA Cloud VL01N Workstation v8.16: True 8+ line (9-40+ SKU) parity — virtual-backfill delete detection (row-sig + deleted keys), bidirectional PageDown/PageUp + scrollbar button fallback, 20 delete passes, 15 hops, Picking tab button fallback & short last-page final gate (all v8.15-v8.9 features preserved).',
      },
      null,
      2
    );
    backgroundJs = backgroundJs.replace('VL01N Bot v8.17', 'VL01N Bot v8.16').replace("version: '8.17.0',", "version: '8.16.0',");
    popupHtml = popupHtml.replace('v8.17', 'v8.16');
    fileName = 'GaadiDispatch_Fiori_VL01N_Bot_v8_16.zip';
  }

  if (version === '8.15' || version === '8.14' || version === '8.13' || version === '8.12' || version === '8.11' || version === '8.10' || version === '8.9') {
    contentJs = replaceExactOnce(contentJs, 'Auto-Punch Engine v8.16', 'Auto-Punch Engine v8.15', 'v815 header');
    contentJs = replaceExactOnce(contentJs, "'GD · VL01N v8.16'", "'GD · VL01N v8.15'", 'v815 hud title');
    contentJs = replaceExactOnce(contentJs, "version: '8.16.0',", "version: '8.15.0',", 'v815 export version');
    manifestJson = JSON.stringify(
      {
        ...JSON.parse(EXT_MANIFEST_JSON),
        version: '8.15.0',
        description:
          'Edge & Chrome SAP S/4HANA Cloud VL01N Workstation v8.15: Full 8+ line (9-40+ SKU) demand-based OBD support — PageDown scan in initial check, delete pass, Batch Split, Picking ATP sync & final verification (all v8.14-v8.9 features preserved).',
      },
      null,
      2
    );
    backgroundJs = backgroundJs.replace('VL01N Bot v8.16', 'VL01N Bot v8.15').replace("version: '8.16.0',", "version: '8.15.0',");
    popupHtml = popupHtml.replace('v8.16', 'v8.15');
    readmeTxt = EXT_README_V8_15;
    fileName = 'GaadiDispatch_Fiori_VL01N_Bot_v8_15.zip';
  }

  if (version === '8.14' || version === '8.13' || version === '8.12' || version === '8.11' || version === '8.10' || version === '8.9') {
    contentJs = buildRollbackContentV814(contentJs);
    manifestJson = JSON.stringify(
      {
        ...JSON.parse(EXT_MANIFEST_JSON),
        version: '8.14.0',
        description:
          'Edge & Chrome SAP S/4HANA Cloud VL01N Workstation v8.14: Driver Contact No Out strict column guard (never fills Actual Vehicle No Out) + 9+ line initial virtual PageDown scan fix (all v8.13/v8.12/v8.11/v8.10/v8.9 features preserved).',
      },
      null,
      2
    );
    backgroundJs = backgroundJs.replace('VL01N Bot v8.15', 'VL01N Bot v8.14').replace("version: '8.15.0',", "version: '8.14.0',");
    popupHtml = popupHtml.replace('v8.15', 'v8.14');
    readmeTxt = EXT_README_V8_14;
    fileName = 'GaadiDispatch_Fiori_VL01N_Bot_v8_14.zip';
  }

  if (version === '8.13' || version === '8.12' || version === '8.11' || version === '8.10' || version === '8.9') {
    contentJs = buildRollbackContentV813(contentJs);
    manifestJson = JSON.stringify(
      {
        ...JSON.parse(EXT_MANIFEST_JSON),
        version: '8.13.0',
        description:
          'Edge & Chrome SAP S/4HANA Cloud VL01N Workstation v8.13: 9+ line / DC 10 multi-OBD virtual PageDown scan in delete pass & final verification gate (all v8.12/v8.11/v8.10/v8.9 features preserved).',
      },
      null,
      2
    );
    backgroundJs = backgroundJs.replace('VL01N Bot v8.14', 'VL01N Bot v8.13').replace("version: '8.14.0',", "version: '8.13.0',");
    popupHtml = popupHtml.replace('v8.14', 'v8.13');
    readmeTxt = EXT_README_V8_13;
    fileName = 'GaadiDispatch_Fiori_VL01N_Bot_v8_13.zip';
  }

  if (version === '8.12' || version === '8.11' || version === '8.10' || version === '8.9') {
    contentJs = buildRollbackContentV812(contentJs);
    manifestJson = JSON.stringify(
      {
        ...JSON.parse(EXT_MANIFEST_JSON),
        version: '8.12.0',
        description:
          'Edge & Chrome SAP S/4HANA Cloud VL01N Workstation v8.12: Optional non-blocking Driver Contact No Out auto-fill + Pick Mob calibration (all v8.11/v8.10/v8.9/v8.8 features preserved).',
      },
      null,
      2
    );
    backgroundJs = backgroundJs.replace('VL01N Bot v8.13', 'VL01N Bot v8.12').replace("version: '8.13.0',", "version: '8.12.0',");
    popupHtml = popupHtml.replace('v8.13', 'v8.12');
    readmeTxt = EXT_README_V8_12;
    fileName = 'GaadiDispatch_Fiori_VL01N_Bot_v8_12.zip';
  }

  if (version === '8.11' || version === '8.10' || version === '8.9') {
    contentJs = buildRollbackContentV811(contentJs);
    manifestJson = JSON.stringify(
      {
        ...JSON.parse(EXT_MANIFEST_JSON),
        version: '8.11.0',
        description:
          'Edge & Chrome SAP S/4HANA Cloud VL01N Workstation v8.11: Vehicle Out Enter-commit before PGI/Save + 10+ SKU virtual-scroll scan & over-delete safety guard (all v8.10/v8.9/v8.8 features preserved).',
      },
      null,
      2
    );
    backgroundJs = backgroundJs.replace('VL01N Bot v8.12', 'VL01N Bot v8.11').replace("version: '8.12.0',", "version: '8.11.0',");
    popupHtml = popupHtml.replace('v8.12', 'v8.11');
    readmeTxt = EXT_README_V8_11;
    fileName = 'GaadiDispatch_Fiori_VL01N_Bot_v8_11.zip';
  }

  if (version === '8.10' || version === '8.9') {
    contentJs = buildRollbackContentV810(contentJs);
    manifestJson = JSON.stringify(
      {
        ...JSON.parse(EXT_MANIFEST_JSON),
        version: '8.10.0',
        description:
          'Edge & Chrome SAP S/4HANA Cloud VL01N Workstation v8.10: DC 03 Shared SO fatalPopup & delete-fail no-skip guards + Header fallback Back/Exit block + Done-Lock retry hint (all v8.9 features preserved).',
      },
      null,
      2
    );
    backgroundJs = backgroundJs.replace('VL01N Bot v8.11', 'VL01N Bot v8.10').replace("version: '8.11.0',", "version: '8.10.0',");
    popupHtml = popupHtml.replace('v8.11', 'v8.10');
    readmeTxt = EXT_README_V8_10;
    fileName = 'GaadiDispatch_Fiori_VL01N_Bot_v8_10.zip';
  }

  if (version === '8.9') {
    contentJs = buildRollbackContentV89(contentJs);
    manifestJson = JSON.stringify(
      {
        ...JSON.parse(EXT_MANIFEST_JSON),
        version: '8.9.0',
        description:
          'Edge & Chrome SAP S/4HANA Cloud VL01N Workstation v8.9: DC 03 Shared SO auto-continue & scroll-safe delete + table-header auto-retry + Manual Stop OBD capture lock + Alt+S Sync shortcut (all v8.8 features preserved).',
      },
      null,
      2
    );
    backgroundJs = backgroundJs.replace('VL01N Bot v8.10', 'VL01N Bot v8.9').replace("version: '8.10.0',", "version: '8.9.0',");
    popupHtml = popupHtml.replace('v8.10', 'v8.9');
    readmeTxt = EXT_README_V8_9;
    fileName = 'GaadiDispatch_Fiori_VL01N_Bot_v8_9.zip';
  }

  return {
    fileName,
    files: [
      { path: 'manifest.json', data: manifestJson },
      { path: 'background.js', data: backgroundJs },
      { path: 'popup.html', data: popupHtml },
      { path: 'popup.css', data: EXT_POPUP_CSS },
      { path: 'popup.js', data: EXT_POPUP_JS },
      { path: 'content.js', data: contentJs },
      { path: 'icon.png', data: base64ToUint8ArrayVl01n(EXT_VL01N_ICON_B64) },
      { path: 'README_SETUP.txt', data: readmeTxt },
    ],
  };
}

export async function downloadFioriVl01nExtensionZip(version: Vl01nBotVersionId = '8.17'): Promise<string> {
  const { fileName, files } = buildFioriVl01nExtensionFiles(version);
  const blob = await createZipArchiveBlob(files);

  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1500);
  return fileName;
}
