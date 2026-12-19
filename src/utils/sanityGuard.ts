import { ArchiveRecord, CleanedOrderRow, DemandMatrixData } from '../types/demand';
import { extractAgency, isArchiveDeducted, normalizeSkuKey } from './demandEngine';

export type SanityIssueSeverity = 'warning' | 'danger';

export type SanityIssueKind = 'qty_spike' | 'same_day_dup' | 'missing_id';

export interface DemandSanityIssue {
  id: string;
  kind: SanityIssueKind;
  severity: SanityIssueSeverity;
  rowIndex: number;
  partyName: string;
  title: string;
  detail: string;
}

export interface DemandSanityReport {
  issues: DemandSanityIssue[];
  dangerCount: number;
  warningCount: number;
}

function localYmd(isoOrDate: string): string {
  if (!isoOrDate) return '';
  const d = new Date(isoOrDate);
  if (Number.isNaN(d.getTime())) return isoOrDate.slice(0, 10);
  const y = d.getFullYear();
  const m = String(d.getMonth() + 1).padStart(2, '0');
  const day = String(d.getDate()).padStart(2, '0');
  return `${y}-${m}-${day}`;
}

/**
 * Pure inspection guard checking an active matrix against archive history and
 * same-day duplicate orders without mutating any state or blocking edits.
 */
export function analyzeDemandSanityIssues(
  matrix: DemandMatrixData | null,
  _cleanedData: CleanedOrderRow[],
  archive: ArchiveRecord[]
): DemandSanityReport {
  if (!matrix || matrix.rows.length === 0) {
    return { issues: [], dangerCount: 0, warningCount: 0 };
  }

  const issues: DemandSanityIssue[] = [];
  const currentDemandUp = matrix.demandId.trim().toUpperCase();
  const currentYmd = localYmd(matrix.dateTime);

  // Build historical party averages (sum per party per demandId, excluding current demand)
  const partyDemandTotals = new Map<string, Map<string, number>>();
  const sameDayOtherSoMap = new Map<string, Set<string>>(); // SO -> Set<demandId>
  const sameDayOtherDrMap = new Map<string, Set<string>>(); // DR -> Set<demandId>

  for (const rec of archive) {
    const recDemandUp = (rec.demandId || '').trim().toUpperCase();
    if (!recDemandUp || recDemandUp === currentDemandUp) continue;
    const qty = Number(rec.qty) || 0;
    if (qty <= 0) continue;

    const drKey = (rec.drCode || '').trim().toUpperCase();
    const partyKey = drKey || (rec.partyName || '').trim().toUpperCase();
    if (partyKey) {
      let byDemand = partyDemandTotals.get(partyKey);
      if (!byDemand) {
        byDemand = new Map<string, number>();
        partyDemandTotals.set(partyKey, byDemand);
      }
      byDemand.set(recDemandUp, (byDemand.get(recDemandUp) || 0) + qty);
    }

    if (currentYmd && localYmd(rec.dateTime) === currentYmd) {
      const vehLabel = `${rec.vehicleNo || rec.demandId} (${rec.colorCode || rec.demandId})`;
      const so = (rec.salesOrder || '').trim().toUpperCase();
      if (so && so !== 'MANUAL' && !so.startsWith('MAN')) {
        let s = sameDayOtherSoMap.get(so);
        if (!s) {
          s = new Set<string>();
          sameDayOtherSoMap.set(so, s);
        }
        s.add(vehLabel);
      }
      if (drKey) {
        let dset = sameDayOtherDrMap.get(drKey);
        if (!dset) {
          dset = new Set<string>();
          sameDayOtherDrMap.set(drKey, dset);
        }
        dset.add(vehLabel);
      }
    }
  }

  const cleanVeh = (matrix.vehicleNo || '').trim().toUpperCase();
  if (!cleanVeh || cleanVeh === 'UNKNOWN' || cleanVeh === 'TBD') {
    issues.push({
      id: 'missing_vehicle_header',
      kind: 'missing_id',
      severity: 'warning',
      rowIndex: -1,
      partyName: 'Demand Header',
      title: 'Missing Vehicle No',
      detail: 'Gaadi No abhi blank ya TBD hai — gate pass & challan se pehle vehicle number update karein.',
    });
  }

  matrix.rows.forEach((row, rIdx) => {
    let rowTotal = 0;
    let maxSingleCell = 0;
    for (const prod of matrix.products) {
      const q = Number(row.quantities[prod.key]) || 0;
      rowTotal += q;
      if (q > maxSingleCell) maxSingleCell = q;
    }
    if (rowTotal <= 0) return;

    const drUp = (row.drCode || '').trim().toUpperCase();
    const soUp = (row.salesOrder || '').trim().toUpperCase();
    const partyKey = drUp || (row.partyName || '').trim().toUpperCase();

    // 1. Missing identifiers
    if (!soUp && !row.isManual) {
      issues.push({
        id: `missing_so_${rIdx}`,
        kind: 'missing_id',
        severity: 'warning',
        rowIndex: rIdx,
        partyName: row.partyName,
        title: `Row #${rIdx + 1}: Sales Order Blank`,
        detail: `${row.partyName} (${drUp || row.agNo || 'Party'}) par Sales Order missing hai — SAP punch mein error aa sakta hai.`,
      });
    }

    // 2. Same-day duplicate SO / DR across other demands
    const soList = (row.multiSoList?.length ? row.multiSoList : soUp ? [soUp] : [])
      .map((s) => s.trim().toUpperCase())
      .filter((s) => s && s !== 'MANUAL' && !s.startsWith('MAN'));
    const dupVehicles = new Set<string>();
    for (const s of soList) {
      const hit = sameDayOtherSoMap.get(s);
      if (hit) hit.forEach((v) => dupVehicles.add(v));
    }
    if (dupVehicles.size > 0) {
      issues.push({
        id: `dup_so_${rIdx}`,
        kind: 'same_day_dup',
        severity: 'danger',
        rowIndex: rIdx,
        partyName: row.partyName,
        title: `Row #${rIdx + 1}: Same-Day Duplicate SO`,
        detail: `${row.partyName} ka Sales Order aaj pehle se ${Array.from(dupVehicles).join(', ')} mein planned hai.`,
      });
    } else if (drUp && sameDayOtherDrMap.has(drUp)) {
      const others = Array.from(sameDayOtherDrMap.get(drUp)!);
      issues.push({
        id: `dup_dr_${rIdx}`,
        kind: 'same_day_dup',
        severity: 'warning',
        rowIndex: rIdx,
        partyName: row.partyName,
        title: `Row #${rIdx + 1}: Party Already Loaded Today`,
        detail: `${row.partyName} (${drUp}) aaj ${others.join(', ')} mein bhi load ho chuka hai — double dispatch confirm karein.`,
      });
    }

    // 3. Typo / Unusual Qty Spike vs Party Archive Average
    const histMap = partyKey ? partyDemandTotals.get(partyKey) : undefined;
    if (histMap && histMap.size >= 1) {
      const vals = Array.from(histMap.values());
      const avg = vals.reduce((s, n) => s + n, 0) / vals.length;
      const histMax = Math.max(...vals);
      if (
        (avg > 0 && rowTotal >= avg * 2.2 && rowTotal - avg >= 30 && rowTotal >= 60) ||
        (histMax > 0 && rowTotal > histMax * 2.4 && rowTotal >= 100)
      ) {
        issues.push({
          id: `qty_spike_${rIdx}`,
          kind: 'qty_spike',
          severity: rowTotal >= avg * 3 ? 'danger' : 'warning',
          rowIndex: rIdx,
          partyName: row.partyName,
          title: `Row #${rIdx + 1}: Unusual Qty (${rowTotal} bags)`,
          detail: `${row.partyName} ka past avg ${Math.round(avg)} bags (max ${histMax}) hai — abhi ${rowTotal} bags hai. Extra zero / typo check karein.`,
        });
      }
    } else if (maxSingleCell >= 600) {
      issues.push({
        id: `qty_large_${rIdx}`,
        kind: 'qty_spike',
        severity: 'warning',
        rowIndex: rIdx,
        partyName: row.partyName,
        title: `Row #${rIdx + 1}: High Single-SKU Qty (${maxSingleCell})`,
        detail: `${row.partyName} mein ek SKU par ${maxSingleCell} bags enter hain — typo double-check karein.`,
      });
    }
  });

  const dangerCount = issues.filter((i) => i.severity === 'danger').length;
  const warningCount = issues.filter((i) => i.severity === 'warning').length;
  return { issues, dangerCount, warningCount };
}

/* ------------------------------------------------------------------
 * SAP VA05 ACCURACY ENGINE:
 *   1) Manual -> Real SAP SO Auto-Linker
 *   2) Clipboard Paste Delta Merge
 *   3) Mid-Day VA05 Re-Sync Impact Alerts on Active Trucks
 *   4) Pre-Gate 100% Accuracy Gate Lock Evaluator
 * ------------------------------------------------------------------ */

export const ACCURACY_GATE_LOCK_STORAGE_KEY = 'gaadidispatch_accuracy_gate_lock_v1';

export function loadAccuracyGateLock(): boolean {
  try {
    if (typeof localStorage === 'undefined') return false;
    return localStorage.getItem(ACCURACY_GATE_LOCK_STORAGE_KEY) === '1';
  } catch {
    return false;
  }
}

export function saveAccuracyGateLock(enabled: boolean): void {
  try {
    if (typeof localStorage === 'undefined') return;
    localStorage.setItem(ACCURACY_GATE_LOCK_STORAGE_KEY, enabled ? '1' : '0');
  } catch {
    // ignore storage errors
  }
}

export function isPlaceholderSalesOrder(so: string | undefined): boolean {
  const up = String(so || '').trim().toUpperCase();
  return (
    !up ||
    up === 'MANUAL' ||
    up === 'MANUAL-ORD' ||
    up === 'NO-SO' ||
    up === 'NOSO' ||
    up === 'PENDING' ||
    up === 'NA' ||
    up === '-' ||
    /^MAN(?:UAL)?[-_]?\d*$/i.test(up)
  );
}

function isPlaceholderDr(dr: string | undefined): boolean {
  const up = String(dr || '').trim().toUpperCase();
  return !up || up === 'MANUAL' || up === 'NODR' || up === 'NA' || up === '-';
}

function normMatchToken(val: string | undefined): string {
  let up = String(val || '')
    .trim()
    .toUpperCase()
    .replace(/^(DR|AG|POS)[-\s:_]*/i, '')
    .replace(/[\s-]+/g, '');
  if (!up || up === 'MANUAL' || up === 'NODR' || up === 'NA' || up === '-') return '';
  if (/^\d+$/.test(up)) up = up.replace(/^0+/, '') || '0';
  return up;
}

function normPartyTitle(val: string | undefined): string {
  return String(val || '')
    .trim()
    .toUpperCase()
    .replace(/[^A-Z0-9]+/g, ' ')
    .trim();
}

function doesPendingRowMatchTargetParty(
  row: {
    drCode?: string;
    altDrCode?: string;
    agency?: string;
    agNo?: string;
    posCode?: string;
    partyName?: string;
  },
  cand: CleanedOrderRow
): boolean {
  const recDr = normMatchToken(row.drCode);
  const candDr = normMatchToken(cand.drCode);
  const candAltDr = normMatchToken(cand.altDrCode);
  if (recDr && ((candDr && recDr === candDr) || (candAltDr && recDr === candAltDr))) {
    return true;
  }
  const recPos = normMatchToken(row.posCode);
  const candPos = normMatchToken(cand.posCode);
  if (recPos && candPos && recPos === candPos) {
    return true;
  }
  const recAg = normMatchToken(row.agNo ?? row.agency);
  const candAg = normMatchToken(extractAgency(cand.agency, cand.partyName) || cand.agency);
  if (recAg && candAg && recAg === candAg) {
    return true;
  }
  const recName = normPartyTitle(row.partyName);
  const candName = normPartyTitle(cand.partyName);
  if (recName && candName && recName.length >= 5 && recName === candName) {
    return true;
  }
  return false;
}

export interface PastedMergeSummary {
  mergedCleaned: CleanedOrderRow[];
  addedCount: number;
  updatedCount: number;
  skippedDuplicateCount: number;
  addedQty: number;
}

export function mergePastedPendingRows(
  existingCleaned: CleanedOrderRow[],
  pastedRows: CleanedOrderRow[]
): PastedMergeSummary {
  const next = existingCleaned.map((r) => ({ ...r }));
  const keyToIdx = new Map<string, number>();
  const looseKeyToIdx = new Map<string, number>();

  const buildExactKey = (r: CleanedOrderRow): string => {
    const so = String(r.salesOrder || '').trim().toUpperCase() || 'NO_SO';
    const item = String(r.lineItemNo || '').trim().toUpperCase();
    const dr = String(r.drCode || '').trim().toUpperCase();
    const sku = normalizeSkuKey(r.productCode || r.productDescription || '');
    return `${so}::${item}::${dr}::${sku}`;
  };
  const buildLooseKey = (r: CleanedOrderRow): string => {
    const so = String(r.salesOrder || '').trim().toUpperCase() || 'NO_SO';
    const dr = String(r.drCode || '').trim().toUpperCase();
    const sku = normalizeSkuKey(r.productCode || r.productDescription || '');
    return `${so}::${dr}::${sku}`;
  };

  next.forEach((r, idx) => {
    keyToIdx.set(buildExactKey(r), idx);
    looseKeyToIdx.set(buildLooseKey(r), idx);
  });

  let addedCount = 0;
  let updatedCount = 0;
  let skippedDuplicateCount = 0;
  let addedQty = 0;

  for (const raw of pastedRows) {
    if ((Number(raw.openQuantity) || 0) <= 0) continue;
    const exactK = buildExactKey(raw);
    const looseK = buildLooseKey(raw);
    let existingIdx = keyToIdx.get(exactK);
    if (existingIdx === undefined && (!raw.lineItemNo || !next[looseKeyToIdx.get(looseK) ?? -1]?.lineItemNo)) {
      existingIdx = looseKeyToIdx.get(looseK);
    }

    if (existingIdx !== undefined) {
      const cur = next[existingIdx];
      const curQty = Number(cur.openQuantity) || 0;
      const newQty = Number(raw.openQuantity) || 0;
      const metaUpdated = {
        ...cur,
        orderDate: raw.orderDate || cur.orderDate,
        plantCode: raw.plantCode || cur.plantCode,
        distributionChannel: raw.distributionChannel || cur.distributionChannel,
        creditBlock: raw.creditBlock || cur.creditBlock,
        deliveryBlock: raw.deliveryBlock || cur.deliveryBlock,
        route: raw.route && raw.route !== '#' ? raw.route : cur.route,
      };
      if (newQty > curQty) {
        next[existingIdx] = { ...metaUpdated, openQuantity: newQty };
        updatedCount += 1;
        addedQty += newQty - curQty;
      } else {
        next[existingIdx] = metaUpdated;
        skippedDuplicateCount += 1;
      }
    } else {
      const insertIdx = next.length;
      next.push(raw);
      keyToIdx.set(exactK, insertIdx);
      looseKeyToIdx.set(looseK, insertIdx);
      addedCount += 1;
      addedQty += Number(raw.openQuantity) || 0;
    }
  }

  return {
    mergedCleaned: next,
    addedCount,
    updatedCount,
    skippedDuplicateCount,
    addedQty,
  };
}

export interface AutoLinkedManualSoEvent {
  archiveRecordId: string;
  demandId: string;
  vehicleNo: string;
  partyName: string;
  drCode: string;
  materialCode: string;
  productDescription: string;
  qty: number;
  oldSalesOrder: string;
  newSalesOrder: string;
  orderDate?: string;
}

export function autoLinkManualRecordsToRealSapSos(params: {
  archive: ArchiveRecord[];
  cleanedData: CleanedOrderRow[];
  onlyDemandId?: string;
}): {
  updatedArchive: ArchiveRecord[];
  updatedCleaned: CleanedOrderRow[];
  linkedCount: number;
  linkedEvents: AutoLinkedManualSoEvent[];
  affectedDemandIds: string[];
} {
  const { archive, cleanedData, onlyDemandId } = params;
  const targetDemandUp = (onlyDemandId || '').trim().toUpperCase();

  // Work on mutable clones of cleanedData
  const nextCleaned = cleanedData.map((r) => ({ ...r }));
  const linkedEvents: AutoLinkedManualSoEvent[] = [];
  const affectedSet = new Set<string>();

  const updatedArchive = archive.map((rec) => {
    if (targetDemandUp && (rec.demandId || '').trim().toUpperCase() !== targetDemandUp) {
      return rec;
    }
    if ((rec.status || '').toUpperCase().includes('PUNCHED')) {
      return rec;
    }
    const recQty = Number(rec.qty) || 0;
    if (recQty <= 0) return rec;
    const isManualOrMissingSo =
      Boolean(rec.isManual) || isPlaceholderSalesOrder(rec.salesOrder);
    if (!isManualOrMissingSo) return rec;

    const recSku = normalizeSkuKey(rec.materialCode || rec.productDescription || '');
    if (!recSku) return rec;

    // Gather eligible REAL SAP VA05 candidates in cleanedData
    const candidates = nextCleaned
      .map((c, idx) => ({ c, idx }))
      .filter(({ c }) => {
        if ((Number(c.openQuantity) || 0) <= 0) return false;
        if (isPlaceholderSalesOrder(c.salesOrder)) return false;
        const cSku = normalizeSkuKey(c.productCode || c.productDescription || '');
        if (!cSku || cSku !== recSku) return false;
        return doesPendingRowMatchTargetParty(rec, c);
      });

    if (candidates.length === 0) return rec;

    // Prefer: 1) unblocked, 2) exact qty match, 3) sufficient qty FIFO (oldest orderDate), 4) largest remaining qty
    candidates.sort((a, b) => {
      const aBlocked = Boolean(a.c.creditBlock || a.c.deliveryBlock || a.c.rejectionReason);
      const bBlocked = Boolean(b.c.creditBlock || b.c.deliveryBlock || b.c.rejectionReason);
      if (aBlocked !== bBlocked) return aBlocked ? 1 : -1;

      const aExact = Number(a.c.openQuantity) === recQty;
      const bExact = Number(b.c.openQuantity) === recQty;
      if (aExact !== bExact) return aExact ? -1 : 1;

      const aEnough = Number(a.c.openQuantity) >= recQty;
      const bEnough = Number(b.c.openQuantity) >= recQty;
      if (aEnough !== bEnough) return aEnough ? -1 : 1;

      const aDate = a.c.orderDate || '9999-12-31';
      const bDate = b.c.orderDate || '9999-12-31';
      if (aDate !== bDate) return aDate.localeCompare(bDate);
      return Number(b.c.openQuantity) - Number(a.c.openQuantity);
    });

    const chosen = candidates[0];
    const matchedRow = nextCleaned[chosen.idx];
    const takeQty = Math.min(recQty, Number(matchedRow.openQuantity) || 0);
    if (takeQty <= 0) return rec;

    // Deduct linked qty from real VA05 row so it cannot be double-planned
    nextCleaned[chosen.idx] = {
      ...matchedRow,
      openQuantity: Math.max(0, (Number(matchedRow.openQuantity) || 0) - takeQty),
    };

    // Also zero out any synthetic MANUAL placeholder row in cleanedData for the same party & SKU
    for (let i = 0; i < nextCleaned.length; i += 1) {
      const sc = nextCleaned[i];
      if (
        (Number(sc.openQuantity) || 0) > 0 &&
        isPlaceholderSalesOrder(sc.salesOrder) &&
        normalizeSkuKey(sc.productCode || sc.productDescription || '') === recSku &&
        doesPendingRowMatchTargetParty(rec, sc)
      ) {
        nextCleaned[i] = {
          ...sc,
          openQuantity: Math.max(0, (Number(sc.openQuantity) || 0) - recQty),
        };
      }
    }

    const oldSo = (rec.salesOrder || '').trim() || 'MANUAL';
    const nextStatus =
      (rec.status || '').trim().toUpperCase().includes('DEDUCTED') || rec.deducted
        ? rec.status
        : 'DEDUCTED';

    linkedEvents.push({
      archiveRecordId: rec.id,
      demandId: rec.demandId,
      vehicleNo: rec.vehicleNo,
      partyName: rec.partyName || matchedRow.partyName,
      drCode: !isPlaceholderDr(rec.drCode) ? rec.drCode : matchedRow.drCode,
      materialCode: rec.materialCode,
      productDescription: rec.productDescription || matchedRow.productDescription,
      qty: recQty,
      oldSalesOrder: oldSo,
      newSalesOrder: matchedRow.salesOrder,
      orderDate: matchedRow.orderDate,
    });
    affectedSet.add(rec.demandId.trim().toUpperCase());

    return {
      ...rec,
      salesOrder: matchedRow.salesOrder,
      lineItemNo: matchedRow.lineItemNo || rec.lineItemNo,
      orderDate: matchedRow.orderDate || rec.orderDate,
      plantCode: matchedRow.plantCode || rec.plantCode,
      distributionChannel: matchedRow.distributionChannel || rec.distributionChannel,
      drCode: !isPlaceholderDr(rec.drCode) ? rec.drCode : matchedRow.drCode,
      posCode: rec.posCode || matchedRow.posCode,
      isManual: false,
      deducted: true,
      status: nextStatus,
    };
  });

  const finalCleaned = nextCleaned.filter((r) => (Number(r.openQuantity) || 0) > 0);

  return {
    updatedArchive,
    updatedCleaned: finalCleaned,
    linkedCount: linkedEvents.length,
    linkedEvents,
    affectedDemandIds: Array.from(affectedSet),
  };
}

export type Va05ImpactKind =
  | 'MANUAL_CAN_LINK'
  | 'VA05_SO_DELETED'
  | 'VA05_QTY_REDUCED'
  | 'VA05_CREDIT_BLOCK';

export interface Va05DemandImpact {
  id: string;
  kind: Va05ImpactKind;
  severity: 'danger' | 'warning' | 'info';
  rowIndex: number;
  drCode: string;
  partyName: string;
  salesOrder: string;
  materialCode: string;
  productDescription: string;
  plannedQty: number;
  va05Qty?: number;
  suggestedSo?: string;
  blockReason?: string;
  title: string;
  detail: string;
}

export function analyzeVa05DemandImpacts(
  matrix: DemandMatrixData | null,
  cleanedData: CleanedOrderRow[],
  archive: ArchiveRecord[]
): Va05DemandImpact[] {
  if (!matrix || matrix.isMultiDemand || matrix.rows.length === 0 || cleanedData.length === 0) {
    return [];
  }

  const demandUp = matrix.demandId.trim().toUpperCase();
  const demandArchRecs = archive.filter(
    (r) => (r.demandId || '').trim().toUpperCase() === demandUp
  );
  const isDemandPunched = demandArchRecs.some(
    (r) =>
      Boolean((r.sapObdNo || '').trim()) ||
      (r.status || '').trim().toUpperCase().includes('PUNCHED')
  );
  if (isDemandPunched) {
    return [];
  }

  const isDemandDeducted = demandArchRecs.some((r) => isArchiveDeducted(r));

  const realCleanRows = cleanedData.filter((c) => !isPlaceholderSalesOrder(c.salesOrder));
  if (realCleanRows.length === 0) return [];

  const rowsBySo = new Map<string, CleanedOrderRow[]>();
  const qtyBySoSku = new Map<string, number>();
  const blockBySo = new Map<string, string>();

  for (const c of realCleanRows) {
    const soUp = c.salesOrder.trim().toUpperCase();
    const list = rowsBySo.get(soUp) || [];
    list.push(c);
    rowsBySo.set(soUp, list);

    const sku = normalizeSkuKey(c.productCode || c.productDescription || '');
    if (sku) {
      const k = `${soUp}::${sku}`;
      qtyBySoSku.set(k, (qtyBySoSku.get(k) || 0) + (Number(c.openQuantity) || 0));
    }

    const blk = [c.creditBlock, c.deliveryBlock, c.rejectionReason].filter(Boolean).join(' · ');
    if (blk && !blockBySo.has(soUp)) {
      blockBySo.set(soUp, blk);
    }
  }

  const impacts: Va05DemandImpact[] = [];

  matrix.rows.forEach((row, rIdx) => {
    const rowSoList = (
      row.multiSoList?.length ? row.multiSoList : row.salesOrder ? [row.salesOrder] : []
    )
      .map((s) => s.trim().toUpperCase())
      .filter(Boolean);

    const positiveProds = matrix.products
      .map((p) => ({
        prod: p,
        qty: Number(row.quantities[p.key]) || 0,
      }))
      .filter((x) => x.qty > 0);

    if (positiveProds.length === 0) return;

    const isRowManual =
      Boolean(row.isManual) ||
      rowSoList.length === 0 ||
      rowSoList.every((s) => isPlaceholderSalesOrder(s));

    // 1. Check MANUAL / Missing SO lines against fresh real VA05 rows
    if (isRowManual) {
      for (const { prod, qty } of positiveProds) {
        const sku = normalizeSkuKey(prod.materialCode || prod.productDescription || '');
        const match = realCleanRows.find(
          (c) =>
            (Number(c.openQuantity) || 0) > 0 &&
            normalizeSkuKey(c.productCode || c.productDescription || '') === sku &&
            doesPendingRowMatchTargetParty(row, c)
        );
        if (match) {
          impacts.push({
            id: `manual_link_${rIdx}_${sku}`,
            kind: 'MANUAL_CAN_LINK',
            severity: 'info',
            rowIndex: rIdx,
            drCode: row.drCode || match.drCode,
            partyName: row.partyName,
            salesOrder: row.salesOrder || 'MANUAL',
            materialCode: prod.materialCode,
            productDescription: prod.productDescription,
            plannedQty: qty,
            va05Qty: match.openQuantity,
            suggestedSo: match.salesOrder,
            title: `Row #${rIdx + 1}: Real SAP SO Found (${match.salesOrder})`,
            detail: `${row.partyName} — ${prod.productDescription} (${qty} bags) ka real VA05 order ${match.salesOrder} (${match.openQuantity} open) aa gaya hai.`,
          });
        }
      }
      return;
    }

    const realSos = rowSoList.filter((s) => !isPlaceholderSalesOrder(s));
    for (const so of realSos) {
      // 2. Credit / Delivery Block / Rejection Alert (even if deducted, delivery block stops SAP OBD!)
      const blk = blockBySo.get(so);
      if (blk) {
        impacts.push({
          id: `va05_blk_${rIdx}_${so}`,
          kind: 'VA05_CREDIT_BLOCK',
          severity: 'danger',
          rowIndex: rIdx,
          drCode: row.drCode,
          partyName: row.partyName,
          salesOrder: so,
          materialCode: '',
          productDescription: '',
          plannedQty: positiveProds.reduce((s, x) => s + x.qty, 0),
          blockReason: blk,
          title: `Row #${rIdx + 1}: SO ${so} Blocked (${blk})`,
          detail: `${row.partyName} (${so}) SAP VA05 me blocked/hold hai — billing se pehle release check karein.`,
        });
      }

      // 3 & 4. Check VA05 disappearance or open qty drop ONLY when demand has not yet been deducted against current VA05
      if (!isDemandDeducted) {
        if (!rowsBySo.has(so)) {
          impacts.push({
            id: `va05_del_${rIdx}_${so}`,
            kind: 'VA05_SO_DELETED',
            severity: 'danger',
            rowIndex: rIdx,
            drCode: row.drCode,
            partyName: row.partyName,
            salesOrder: so,
            materialCode: positiveProds[0]?.prod.materialCode || '',
            productDescription: positiveProds[0]?.prod.productDescription || '',
            plannedQty: positiveProds.reduce((s, x) => s + x.qty, 0),
            va05Qty: 0,
            title: `Row #${rIdx + 1}: SO ${so} Missing in Latest VA05`,
            detail: `${row.partyName} ka SO ${so} latest VA05 file me open nahi mila (cancelled / already billed / wrong plant).`,
          });
        } else if (realSos.length === 1) {
          for (const { prod, qty } of positiveProds) {
            const sku = normalizeSkuKey(prod.materialCode || prod.productDescription || '');
            const vaQty = qtyBySoSku.get(`${so}::${sku}`);
            if (vaQty !== undefined && vaQty < qty) {
              impacts.push({
                id: `va05_qty_${rIdx}_${so}_${sku}`,
                kind: 'VA05_QTY_REDUCED',
                severity: 'warning',
                rowIndex: rIdx,
                drCode: row.drCode,
                partyName: row.partyName,
                salesOrder: so,
                materialCode: prod.materialCode,
                productDescription: prod.productDescription,
                plannedQty: qty,
                va05Qty: vaQty,
                title: `Row #${rIdx + 1}: VA05 Open Qty Dropped (${vaQty} < ${qty})`,
                detail: `${row.partyName} (${so} · ${prod.productDescription}) planned ${qty} hai par VA05 me sirf ${vaQty} bacha hai.`,
              });
            }
          }
        }
      }
    }
  });

  return impacts;
}

export interface AccuracyGateCheckItem {
  id: string;
  label: string;
  passed: boolean;
  detail: string;
}

export interface AccuracyGateEvaluation {
  passed: boolean;
  blockerCount: number;
  checks: AccuracyGateCheckItem[];
  blockerSummaryLines: string[];
}

export function evaluateAccuracyGate(params: {
  matrix: DemandMatrixData | null;
  sanityReport: DemandSanityReport | null;
  va05Impacts: Va05DemandImpact[];
  shortVariantCount: number;
}): AccuracyGateEvaluation {
  const { matrix, sanityReport, va05Impacts, shortVariantCount } = params;
  if (!matrix || matrix.rows.length === 0) {
    return {
      passed: false,
      blockerCount: 1,
      checks: [
        {
          id: 'empty_matrix',
          label: 'Active Demand',
          passed: false,
          detail: 'Koi active truck demand load nahi hai.',
        },
      ],
      blockerSummaryLines: ['Active demand missing'],
    };
  }

  const blockerLines: string[] = [];

  // Check 1: Valid Vehicle No
  const cleanVeh = (matrix.vehicleNo || '').trim().toUpperCase();
  const hasValidVeh =
    Boolean(cleanVeh) &&
    cleanVeh !== 'UNKNOWN' &&
    cleanVeh !== 'TBD' &&
    !cleanVeh.startsWith('HOLD');
  if (!hasValidVeh) {
    blockerLines.push(`Vehicle No "${cleanVeh || 'Blank'}" invalid/HOLD hai — Gate-out se pehle asli Gaadi No dalein.`);
  }

  // Check 2: Real SAP Sales Order on all positive rows
  const missingSoRows: string[] = [];
  matrix.rows.forEach((row, idx) => {
    const rowBags = matrix.products.reduce(
      (s, p) => s + (Number(row.quantities[p.key]) || 0),
      0
    );
    if (rowBags <= 0) return;
    if (row.isManual || isPlaceholderSalesOrder(row.salesOrder)) {
      missingSoRows.push(`Row #${idx + 1} (${row.partyName})`);
    }
  });
  const allRowsHaveRealSo = missingSoRows.length === 0;
  if (!allRowsHaveRealSo) {
    blockerLines.push(
      `Manual / Blank SO par ${missingSoRows.length} party hai (${missingSoRows.slice(0, 2).join(', ')}) — real SAP SO link karein.`
    );
  }

  // Check 3: Live VA05 Impact Match
  const va05BlockingCount = va05Impacts.length;
  const va05Ok = va05BlockingCount === 0;
  if (!va05Ok) {
    va05Impacts.slice(0, 3).forEach((imp) => blockerLines.push(imp.title));
  }

  // Check 4: Same-day Duplicate SO & FG Negative Variance
  const dupIssues = (sanityReport?.issues || []).filter(
    (i) => i.kind === 'same_day_dup' && i.severity === 'danger'
  );
  const noDupOrShort = dupIssues.length === 0 && shortVariantCount === 0;
  if (dupIssues.length > 0) {
    blockerLines.push(`${dupIssues.length} Same-day Duplicate SO conflict active hai.`);
  }
  if (shortVariantCount > 0) {
    blockerLines.push(`${shortVariantCount} SKU FG Stock se short/minus me hai.`);
  }

  const checks: AccuracyGateCheckItem[] = [
    {
      id: 'real_so',
      label: 'Real SAP SO',
      passed: allRowsHaveRealSo,
      detail: allRowsHaveRealSo
        ? 'All rows have valid SAP Sales Order'
        : `${missingSoRows.length} Manual/Blank SO row(s)`,
    },
    {
      id: 'va05_sync',
      label: 'VA05 Live Match',
      passed: va05Ok,
      detail: va05Ok ? '0 VA05 conflicts/blocks' : `${va05BlockingCount} VA05 mismatch/link pending`,
    },
    {
      id: 'vehicle_valid',
      label: 'Gaadi Verified',
      passed: hasValidVeh,
      detail: hasValidVeh ? matrix.vehicleNo : 'Blank / TBD / HOLD Vehicle',
    },
    {
      id: 'fg_dup_clean',
      label: 'FG & Dup Clear',
      passed: noDupOrShort,
      detail: noDupOrShort
        ? '0 Duplicate SO & 0 FG Short'
        : `${dupIssues.length} dup SO, ${shortVariantCount} FG short`,
    },
  ];

  const blockerCount = checks.filter((c) => !c.passed).length;

  return {
    passed: blockerCount === 0,
    blockerCount,
    checks,
    blockerSummaryLines: blockerLines,
  };
}

