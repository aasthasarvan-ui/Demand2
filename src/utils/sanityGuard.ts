import { ArchiveRecord, CleanedOrderRow, DemandMatrixData } from '../types/demand';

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
