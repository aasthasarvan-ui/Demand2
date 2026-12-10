import * as XLSX from 'xlsx';
import { jsPDF } from 'jspdf';
import { DemandMatrixData } from '../types/demand';

export type LoadingZone = 'gate' | 'middle' | 'cabin';
export type BayAssignmentMode = 'auto' | 'custom';

export interface SequencePartyRow {
  id: string;
  party: string;
  pos: string;
  quantities: Record<string, number>;
  preferredZone: LoadingZone;
  bayMode: BayAssignmentMode;
  customBays: number[];
}

export interface SequencePartyBreakdown {
  partyKey: string;
  partyName: string;
  pos: string;
  dropNumber: number;
  materials: Record<string, number>;
  totalBags: number;
}

export interface SequencePlanLine {
  lineIndex: number;
  lineNo: string;
  bayMaxCapacity: number;
  position: string;
  materials: Record<string, number>;
  partyBreakdown: SequencePartyBreakdown[];
  totalBags: number;
}

export interface SequenceAssignedPartyRow extends SequencePartyRow {
  originalIndex: number;
  dropNumber: number;
  zone: LoadingZone;
  zoneRank: number;
}

export interface GeneratedSequencePlan {
  slipNo: string;
  date: string;
  operator: string;
  vehicleNo: string;
  driver: string;
  capacity: number;
  numLines: number;
  materials: string[];
  materialCodes?: Record<string, string>;
  planLines: SequencePlanLine[];
  partyLineAllocation: Record<string, number[]>;
  sortedRows: SequenceAssignedPartyRow[];
  timestamp: string;
  linkedDemandId?: string;
}

export const DEFAULT_SEQUENCE_MATERIALS: string[] = [
  'MS10 M',
  'MS10 P',
  'MS18 M',
  'MS18 P',
  'MS30',
  'BC10',
  'BC18',
  'MSSP +',
  'HC',
  'TF',
  'CB',
  'PC-60',
  'C/G',
  'SHAKTI MSH',
  'BC-30',
  'MS-55',
  'PS',
];

export function generateSlipNumber(prefix = 'SLIP'): string {
  const now = new Date();
  const mmdd = `${String(now.getMonth() + 1).padStart(2, '0')}${String(now.getDate()).padStart(2, '0')}`;
  const rnd = Math.floor(100 + Math.random() * 900);
  return `${prefix}-${mmdd}-${rnd}`;
}

export function buildEqualBayCapacities(totalCapacity: number, numLines: number): number[] {
  const cap = Math.max(0, Math.floor(totalCapacity));
  const lines = Math.max(0, Math.floor(numLines));
  if (cap <= 0 || lines <= 0) return [];
  const base = Math.floor(cap / lines);
  let rem = cap % lines;
  const out: number[] = [];
  for (let i = 0; i < lines; i++) {
    out.push(base + (rem > 0 ? 1 : 0));
    if (rem > 0) rem -= 1;
  }
  return out;
}

export function rebalanceBayCapacitiesOnEdit(
  current: number[],
  editedIdx: number,
  newValue: number,
  totalCapacity: number,
  autoSyncRemaining: boolean
): number[] {
  const next = [...current];
  if (editedIdx < 0 || editedIdx >= next.length) return next;
  next[editedIdx] = Math.max(0, Math.floor(newValue));

  if (autoSyncRemaining && next.length > 1 && totalCapacity > 0) {
    const remainingLinesCount = next.length - (editedIdx + 1);
    if (remainingLinesCount > 0) {
      let allocatedSoFar = 0;
      for (let i = 0; i <= editedIdx; i++) {
        allocatedSoFar += Math.max(0, next[i] || 0);
      }
      const remaining = Math.max(0, Math.floor(totalCapacity) - allocatedSoFar);
      const baseRem = Math.floor(remaining / remainingLinesCount);
      let rem = remaining % remainingLinesCount;
      for (let j = editedIdx + 1; j < next.length; j++) {
        next[j] = baseRem + (rem > 0 ? 1 : 0);
        if (rem > 0) rem -= 1;
      }
    }
  }
  return next;
}

export function getBayPositionLabel(lineIndex: number, totalLines: number): string {
  if (lineIndex === 1) return 'Cabin Side';
  if (lineIndex === totalLines) return 'Gate / Dala Side';
  if (lineIndex <= Math.ceil(totalLines * 0.35)) return 'Cabin Area';
  if (lineIndex >= Math.floor(totalLines * 0.7)) return 'Gate Area';
  return 'Middle';
}

export function autoAssignLifoZones(rows: SequencePartyRow[]): SequencePartyRow[] {
  const total = rows.length;
  return rows.map((row, idx) => ({
    ...row,
    preferredZone: idx === 0 ? 'gate' : idx === total - 1 ? 'cabin' : 'middle',
  }));
}

export function getPartyTotalBags(row: SequencePartyRow, materials: string[]): number {
  return materials.reduce((sum, m) => sum + Math.max(0, Number(row.quantities[m]) || 0), 0);
}

export function collectOrderedMaterials(rows: SequencePartyRow[], baseColumns: string[]): string[] {
  const seen = new Set<string>();
  const ordered: string[] = [];
  for (const m of baseColumns) {
    const clean = m.trim();
    if (clean && !seen.has(clean)) {
      seen.add(clean);
      ordered.push(clean);
    }
  }
  for (const r of rows) {
    for (const [k, v] of Object.entries(r.quantities)) {
      if ((Number(v) || 0) > 0 && !seen.has(k)) {
        seen.add(k);
        ordered.push(k);
      }
    }
  }
  return ordered;
}

export function generateTruckLoadingSequencePlan(params: {
  slipNo: string;
  date: string;
  operator: string;
  vehicleNo: string;
  driver: string;
  capacity: number;
  numLines: number;
  rows: SequencePartyRow[];
  materials: string[];
  materialCodes?: Record<string, string>;
  customBayCapacities: number[];
  linkedDemandId?: string;
}): GeneratedSequencePlan {
  const capacity = Math.max(1, Math.floor(params.capacity));
  const numLines = Math.max(1, Math.min(30, Math.floor(params.numLines)));
  const allMaterials = collectOrderedMaterials(params.rows, params.materials);

  const zonePriorityMap: Record<LoadingZone, number> = {
    cabin: 1,
    middle: 2,
    gate: 3,
  };

  const sortedRows: SequenceAssignedPartyRow[] = params.rows
    .map((row, idx) => {
      const zone = row.preferredZone || 'gate';
      return {
        ...row,
        originalIndex: idx,
        dropNumber: idx + 1,
        zone,
        zoneRank: zonePriorityMap[zone] || 2,
      };
    })
    .sort((a, b) => {
      if (a.bayMode === 'custom' && b.bayMode === 'custom') {
        const aMin = a.customBays.length > 0 ? Math.min(...a.customBays) : 999;
        const bMin = b.customBays.length > 0 ? Math.min(...b.customBays) : 999;
        return aMin - bMin;
      }
      if (a.bayMode === 'custom') {
        const aMin = a.customBays.length > 0 ? Math.min(...a.customBays) : 1;
        const bEst = b.zoneRank === 1 ? 1 : b.zoneRank === 3 ? numLines : Math.ceil(numLines / 2);
        return aMin - bEst;
      }
      if (b.bayMode === 'custom') {
        const bMin = b.customBays.length > 0 ? Math.min(...b.customBays) : 1;
        const aEst = a.zoneRank === 1 ? 1 : a.zoneRank === 3 ? numLines : Math.ceil(numLines / 2);
        return aEst - bMin;
      }
      if (a.zoneRank !== b.zoneRank) return a.zoneRank - b.zoneRank;
      return b.dropNumber - a.dropNumber;
    });

  const defaultAvgTarget = Math.ceil(capacity / numLines);
  const bayCaps =
    Array.isArray(params.customBayCapacities) && params.customBayCapacities.length === numLines
      ? params.customBayCapacities
      : buildEqualBayCapacities(capacity, numLines);
  const hasExplicitPositiveBay = bayCaps.some((c) => (Number(c) || 0) > 0);

  const planLines: SequencePlanLine[] = [];
  for (let l = 1; l <= numLines; l++) {
    const matsInit: Record<string, number> = {};
    allMaterials.forEach((m) => {
      matsInit[m] = 0;
    });
    const rawCap = Math.max(0, Number(bayCaps[l - 1]) || 0);
    planLines.push({
      lineIndex: l,
      lineNo: `Line ${l}`,
      bayMaxCapacity: hasExplicitPositiveBay ? rawCap : rawCap > 0 ? rawCap : defaultAvgTarget,
      position: getBayPositionLabel(l, numLines),
      materials: matsInit,
      partyBreakdown: [],
      totalBags: 0,
    });
  }

  let currentLineIdx = 0;
  const partyLineAllocationSets: Record<string, Set<number>> = {};

  sortedRows.forEach((partyRow) => {
    const partyKey = `${partyRow.pos || partyRow.party || 'Party'}#${partyRow.originalIndex}`;
    partyLineAllocationSets[partyKey] = new Set<number>();

    const hasCustomBays = partyRow.bayMode === 'custom' && partyRow.customBays.length > 0;
    let customBayPointer = 0;

    allMaterials.forEach((mat) => {
      let qty = Math.max(0, Math.floor(Number(partyRow.quantities[mat]) || 0));
      if (qty <= 0) return;

      while (qty > 0) {
        let targetIdx: number;
        if (hasCustomBays) {
          const bayNo =
            partyRow.customBays[customBayPointer] ??
            partyRow.customBays[partyRow.customBays.length - 1];
          targetIdx = Math.max(0, Math.min(numLines - 1, bayNo - 1));
        } else {
          targetIdx = currentLineIdx;
        }

        const activeLine = planLines[targetIdx];
        const lineLimit = hasExplicitPositiveBay
          ? Math.max(0, activeLine.bayMaxCapacity)
          : activeLine.bayMaxCapacity || defaultAvgTarget;
        let spaceAvailable = lineLimit - activeLine.totalBags;

        if (spaceAvailable <= 0 && !hasCustomBays) {
          if (currentLineIdx < numLines - 1) {
            currentLineIdx += 1;
            continue;
          } else {
            spaceAvailable = qty;
          }
        } else if (spaceAvailable <= 0 && hasCustomBays) {
          if (customBayPointer < partyRow.customBays.length - 1) {
            customBayPointer += 1;
            continue;
          } else {
            spaceAvailable = qty;
          }
        }

        const fillQty = Math.min(qty, Math.max(1, spaceAvailable));
        partyLineAllocationSets[partyKey].add(targetIdx + 1);

        activeLine.materials[mat] = (activeLine.materials[mat] || 0) + fillQty;
        activeLine.totalBags += fillQty;

        let breakdown = activeLine.partyBreakdown.find((p) => p.partyKey === partyKey);
        if (!breakdown) {
          const matsMap: Record<string, number> = {};
          allMaterials.forEach((m) => {
            matsMap[m] = 0;
          });
          breakdown = {
            partyKey,
            partyName: partyRow.party || 'Customer',
            pos: partyRow.pos || '',
            dropNumber: partyRow.dropNumber,
            materials: matsMap,
            totalBags: 0,
          };
          activeLine.partyBreakdown.push(breakdown);
        }
        breakdown.materials[mat] = (breakdown.materials[mat] || 0) + fillQty;
        breakdown.totalBags += fillQty;

        if (!hasCustomBays && activeLine.totalBags >= lineLimit && currentLineIdx < numLines - 1) {
          currentLineIdx += 1;
        }

        qty -= fillQty;
      }
    });
  });

  const activeMaterials = allMaterials.filter((m) =>
    planLines.some((line) => (line.materials[m] || 0) > 0)
  );

  const partyLineAllocation: Record<string, number[]> = {};
  Object.entries(partyLineAllocationSets).forEach(([k, set]) => {
    partyLineAllocation[k] = Array.from(set).sort((a, b) => a - b);
  });

  return {
    slipNo: params.slipNo.trim() || 'SLIP-001',
    date: params.date || new Date().toISOString().split('T')[0],
    operator: params.operator.trim() || 'Dispatch Operator',
    vehicleNo: params.vehicleNo.trim().toUpperCase() || 'N/A',
    driver: params.driver.trim() || 'N/A',
    capacity,
    numLines,
    materials: activeMaterials,
    materialCodes: params.materialCodes ? { ...params.materialCodes } : undefined,
    planLines,
    partyLineAllocation,
    sortedRows,
    timestamp: new Date().toISOString(),
    linkedDemandId: params.linkedDemandId,
  };
}

export function convertDemandMatrixToSequenceInput(
  matrix: DemandMatrixData,
  driverLabel = ''
): {
  rows: SequencePartyRow[];
  materials: string[];
  materialCodes: Record<string, string>;
  totalBags: number;
  vehicleNo: string;
  driver: string;
  date: string;
} {
  const rawDescs = matrix.products.map(
    (p) => p.productDescription.trim() || p.materialCode.trim()
  );
  const descFreq: Record<string, number> = {};
  rawDescs.forEach((d) => {
    descFreq[d] = (descFreq[d] || 0) + 1;
  });

  const materialCodes: Record<string, string> = {};
  const prodLabelMap = new Map<string, string>();
  const materials = matrix.products.map((p) => {
    const desc = p.productDescription.trim();
    const code = p.materialCode.trim();
    let label = desc || code;
    if (desc && code && (descFreq[desc] || 0) > 1) {
      label = `${desc} (${code})`;
    }
    prodLabelMap.set(p.key, label);
    if (code) {
      materialCodes[label] = code;
    }
    return label;
  });

  let totalBags = 0;
  const rowsRaw: SequencePartyRow[] = matrix.rows.map((row, idx) => {
    const quantities: Record<string, number> = {};
    matrix.products.forEach((prod) => {
      const label = prodLabelMap.get(prod.key) || prod.productDescription.trim() || prod.materialCode;
      const q = Math.max(0, Math.floor(Number(row.quantities[prod.key]) || 0));
      if (q > 0) {
        quantities[label] = (quantities[label] || 0) + q;
        totalBags += q;
      }
    });
    return {
      id: `seq_row_${idx}_${Date.now()}`,
      party: row.partyName.trim() || `Party ${idx + 1}`,
      pos: (row.agNo ? `AG${row.agNo}` : row.drCode || '').trim(),
      quantities,
      preferredZone: 'middle',
      bayMode: 'auto',
      customBays: [],
    };
  });

  const rows = autoAssignLifoZones(rowsRaw);
  let parsedDate = new Date().toISOString().split('T')[0];
  if (matrix.dateTime) {
    const dt = new Date(matrix.dateTime);
    if (!Number.isNaN(dt.getTime())) {
      parsedDate = dt.toISOString().split('T')[0];
    }
  }

  return {
    rows,
    materials,
    materialCodes,
    totalBags,
    vehicleNo: matrix.vehicleNo || '',
    driver: driverLabel,
    date: parsedDate,
  };
}

export async function parseExcelOrCsvForSequence(file: File): Promise<{
  rows: SequencePartyRow[];
  materials: string[];
  materialCodes: Record<string, string>;
}> {
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: 'array' });
  const sheet = wb.Sheets[wb.SheetNames[0]];
  const rawGrid = XLSX.utils.sheet_to_json<unknown[]>(sheet, { header: 1, defval: '' });
  if (!rawGrid || rawGrid.length < 2) {
    throw new Error('Excel / CSV sheet is empty.');
  }

  let headerIdx = 0;
  let materialCodeRowIdx = -1;
  for (let r = 0; r < Math.min(12, rawGrid.length); r++) {
    const rowStr = rawGrid[r].map((c) => String(c || '')).join(' ').toUpperCase();
    if (rowStr.includes('MATERIAL CODE')) {
      materialCodeRowIdx = r;
      continue;
    }
    if (
      rowStr.includes('PARTY') ||
      rowStr.includes('CUSTOMER') ||
      rowStr.includes('FARMER') ||
      rowStr.includes('DR') ||
      rowStr.includes('POS') ||
      rowStr.includes('MS30') ||
      rowStr.includes('MS18')
    ) {
      headerIdx = r;
      break;
    }
  }

  const headers = rawGrid[headerIdx].map((h) => String(h || '').trim());
  const codeRow = materialCodeRowIdx >= 0 ? rawGrid[materialCodeRowIdx] : null;
  const skipCols = new Set([
    'sr',
    'sr.',
    'no',
    '#',
    'vehicle',
    'vehicle no',
    'route',
    'ag',
    'ag no',
    'dr',
    'dr code',
    'pos',
    'pos code',
    'pos / dr code',
    'party',
    'party name',
    'farmer / party name',
    'customer',
    'total',
    'total bags',
    'sales order',
    'remark',
    'so alert / remark',
    'dist. chl',
    'plant',
  ]);

  const partyCol = headers.findIndex((h) =>
    /party|customer|farmer|dealer|name/i.test(h)
  );
  const posCol = headers.findIndex((h) => /pos|dr\s*code|^dr$|ag\s*no/i.test(h));

  const skuCols: Array<{ idx: number; label: string }> = [];
  const materialCodes: Record<string, string> = {};
  headers.forEach((h, idx) => {
    if (!h) return;
    if (idx === partyCol || idx === posCol) return;
    if (skipCols.has(h.toLowerCase())) return;
    const rawCode = codeRow ? String(codeRow[idx] || '').trim() : '';
    const uniqueLabel =
      rawCode && skuCols.some((c) => c.label === h) ? `${h} (${rawCode})` : h;
    skuCols.push({ idx, label: uniqueLabel });
    if (rawCode) {
      materialCodes[uniqueLabel] = rawCode;
    }
  });

  const parsedRows: SequencePartyRow[] = [];
  for (let r = headerIdx + 1; r < rawGrid.length; r++) {
    const row = rawGrid[r];
    if (!row || row.length === 0) continue;
    const joined = row.map((c) => String(c || '')).join(' ').trim().toUpperCase();
    if (!joined || joined.startsWith('TOTAL') || joined.includes('GRAND TOTAL')) continue;

    const party = String(row[partyCol >= 0 ? partyCol : 1] ?? row[0] ?? '').trim();
    const pos = String(posCol >= 0 ? row[posCol] ?? '' : '').trim();

    const quantities: Record<string, number> = {};
    let rowSum = 0;
    skuCols.forEach(({ idx, label }) => {
      const q = Math.max(0, Math.floor(Number(row[idx]) || 0));
      if (q > 0) {
        quantities[label] = (quantities[label] || 0) + q;
        rowSum += q;
      }
    });

    if (rowSum > 0 || (party && !/^(total|sub-total|sum|material code)/i.test(party))) {
      if (rowSum > 0 || party.length > 2) {
        parsedRows.push({
          id: `imp_${r}_${Date.now()}`,
          party: party || `Party ${parsedRows.length + 1}`,
          pos,
          quantities,
          preferredZone: 'middle',
          bayMode: 'auto',
          customBays: [],
        });
      }
    }
  }

  return {
    rows: autoAssignLifoZones(parsedRows),
    materials: skuCols.map((c) => c.label),
    materialCodes,
  };
}

export function exportLoadingPlanCsv(plan: GeneratedSequencePlan): void {
  const esc = (v: string | number) => `"${String(v ?? '').replace(/"/g, '""')}"`;
  const lines: string[] = [];
  lines.push(['Line No', 'Bay Position', 'Target', ...plan.materials, 'Total Bags'].map(esc).join(','));

  const hasCodes = plan.materials.some((m) => Boolean(plan.materialCodes?.[m]));
  if (hasCodes) {
    lines.push(
      ['Material Code', '', '', ...plan.materials.map((m) => plan.materialCodes?.[m] || ''), '']
        .map(esc)
        .join(',')
    );
  }

  plan.planLines.forEach((line) => {
    const vals = plan.materials.map((m) => line.materials[m] || 0);
    lines.push([line.lineNo, line.position, line.bayMaxCapacity, ...vals, line.totalBags].map(esc).join(','));
  });

  const colTotals = plan.materials.map((m) =>
    plan.planLines.reduce((acc, l) => acc + (l.materials[m] || 0), 0)
  );
  const grandTotal = plan.planLines.reduce((acc, l) => acc + l.totalBags, 0);
  lines.push(['TOTAL', 'All Bays', plan.capacity, ...colTotals, grandTotal].map(esc).join(','));

  const blob = new Blob([lines.join('\n')], { type: 'text/csv;charset=utf-8;' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = `Loading_Sequence_${plan.slipNo}_${plan.vehicleNo}.csv`;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

interface EngineFlowPoint {
  x: number;
  y: number;
  cellLeft: number;
  cellRight: number;
  cellBottom: number;
}

/**
 * Computes border-gutter polyline waypoints between consecutive flow nodes so
 * row-to-row transitions travel cleanly along empty row/column borders instead
 * of diagonally slicing through middle cells & quantity digits.
 */
export function buildBorderGutterRoute(
  p1: EngineFlowPoint,
  p2: EngineFlowPoint,
  sameRowTol: number,
  edgeInset: number
): Array<{ x: number; y: number }> {
  if (Math.abs(p2.y - p1.y) <= sameRowTol) {
    return [{ x: p2.x, y: p2.y }];
  }
  const gutterY = p1.cellBottom;
  const goingRight = p2.x >= p1.x;
  const entryX = goingRight
    ? Math.min(p2.x, p2.cellLeft + edgeInset)
    : Math.max(p2.x, p2.cellRight - edgeInset);
  return [
    { x: p1.x, y: gutterY },
    { x: entryX, y: gutterY },
    { x: entryX, y: p2.y },
    { x: p2.x, y: p2.y },
  ];
}

/**
 * Pure Canvas2D high-DPI visual slip renderer (PNG + WhatsApp Share)
 * Supports both Color & B&W Clear (No Color) modes with zero-overlap flow path.
 */
export function renderLoadingPlanToCanvas(
  plan: GeneratedSequencePlan,
  showFlowPath = true,
  bwMode = false
): HTMLCanvasElement {
  const mats = plan.materials;
  const fixedLeftW = 78 + 104 + 275; // Line + Position + Party/Action
  const matColW = Math.max(54, Math.min(76, Math.floor(680 / Math.max(1, mats.length))));
  const totalColW = 86;
  const contentW = Math.max(1180, fixedLeftW + mats.length * matColW + totalColW + 64);

  const summaryRowsH = Math.max(1, plan.sortedRows.length) * 24 + 34;
  let planBodyRowsCount = 0;
  plan.planLines.forEach((l) => {
    planBodyRowsCount += Math.max(1, l.partyBreakdown.length);
  });
  const chartHeaderH = 48;
  const rowH = 38;
  const planTableH = chartHeaderH + planBodyRowsCount * rowH + 34;

  const headerH = 112;
  const footerSignH = 68;
  const totalH = headerH + summaryRowsH + 54 + planTableH + footerSignH + 64;

  const scale = 2;
  const canvas = document.createElement('canvas');
  canvas.width = contentW * scale;
  canvas.height = totalH * scale;
  const ctx = canvas.getContext('2d')!;
  ctx.scale(scale, scale);

  const ink = bwMode ? '#000000' : '#0f172a';
  const mutedInk = bwMode ? '#111111' : '#475569';
  const accentInk = bwMode ? '#000000' : '#0369a1';
  const borderDark = bwMode ? '#000000' : '#0f172a';
  const borderMid = bwMode ? '#000000' : '#334155';

  // Clean paper background
  ctx.fillStyle = '#ffffff';
  ctx.fillRect(0, 0, contentW, totalH);

  const padX = 28;
  const tableW = contentW - padX * 2;
  let y = 26;

  // Title header
  ctx.fillStyle = ink;
  ctx.font = '800 18px system-ui, -apple-system, sans-serif';
  ctx.fillText('TRUCK LOADING MANIFEST & BAY SEQUENCE', padX, y + 16);

  ctx.fillStyle = mutedInk;
  ctx.font = '700 10px system-ui, -apple-system, sans-serif';
  ctx.fillText('LIFO LOADING SEQUENCE & WAREHOUSE STAGING SLIP', padX, y + 32);

  // Right Slip Metadata
  ctx.textAlign = 'right';
  ctx.fillStyle = accentInk;
  ctx.font = '800 14px monospace';
  ctx.fillText(plan.slipNo, contentW - padX, y + 15);
  ctx.fillStyle = bwMode ? '#000000' : '#334155';
  ctx.font = '600 11px system-ui, sans-serif';
  ctx.fillText(`Date: ${plan.date}`, contentW - padX, y + 31);
  ctx.textAlign = 'left';

  y += 42;
  ctx.fillStyle = borderDark;
  ctx.fillRect(padX, y, tableW, 2);
  y += 8;

  // Vehicle Info Box
  ctx.fillStyle = bwMode ? '#ffffff' : '#f8fafc';
  ctx.fillRect(padX, y, tableW, 38);
  ctx.strokeStyle = bwMode ? '#000000' : '#cbd5e1';
  ctx.lineWidth = 1;
  ctx.strokeRect(padX, y, tableW, 38);

  const infoCols = [
    ['Vehicle Reg No:', plan.vehicleNo],
    ['Driver:', plan.driver],
    ['Total Capacity:', `${plan.capacity} Bags`],
    ['Loading Structure:', `${plan.numLines} Bays (LIFO)`],
  ];
  const infoStep = tableW / 4;
  infoCols.forEach(([lbl, val], i) => {
    const cx = padX + i * infoStep + 10;
    if (bwMode && i > 0) {
      ctx.beginPath();
      ctx.moveTo(padX + i * infoStep, y);
      ctx.lineTo(padX + i * infoStep, y + 38);
      ctx.stroke();
    }
    ctx.fillStyle = bwMode ? '#222222' : '#64748b';
    ctx.font = '600 10px system-ui, sans-serif';
    ctx.fillText(lbl, cx, y + 14);
    ctx.fillStyle = i === 3 ? accentInk : ink;
    ctx.font = '700 12px monospace';
    ctx.fillText(val.slice(0, 30), cx, y + 30);
  });

  y += 52;

  // Party Summary Section
  ctx.fillStyle = bwMode ? '#000000' : '#334155';
  ctx.font = '700 11px system-ui, sans-serif';
  ctx.fillText('PARTY ZONE & BAY MAPPING SUMMARY', padX, y);
  y += 8;

  const sW = [tableW * 0.34, tableW * 0.14, tableW * 0.2, tableW * 0.21, tableW * 0.11];
  ctx.fillStyle = bwMode ? '#ffffff' : '#f1f5f9';
  ctx.fillRect(padX, y, tableW, 24);
  ctx.strokeStyle = borderDark;
  ctx.lineWidth = bwMode ? 1.5 : 1.2;
  ctx.strokeRect(padX, y, tableW, 24);

  const sHeaders = ['Party / Customer', 'POS / DR Code', 'Target Zone', 'Assigned Lines', 'Total Bags'];
  let sx = padX;
  ctx.fillStyle = ink;
  ctx.font = '700 10px system-ui, sans-serif';
  sHeaders.forEach((h, i) => {
    ctx.fillText(h, sx + 8, y + 16);
    if (i > 0) {
      ctx.beginPath();
      ctx.moveTo(sx, y);
      ctx.lineTo(sx, y + 24);
      ctx.stroke();
    }
    sx += sW[i];
  });
  y += 24;

  plan.sortedRows.forEach((row) => {
    const sRowH = 24;
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(padX, y, tableW, sRowH);
    ctx.strokeStyle = borderMid;
    ctx.lineWidth = bwMode ? 1 : 0.8;
    ctx.strokeRect(padX, y, tableW, sRowH);

    const pKey = `${row.pos || row.party || 'Party'}#${row.originalIndex}`;
    const linesArr = plan.partyLineAllocation[pKey] || [];
    const totalBags = getPartyTotalBags(row, mats);
    const zoneLabel =
      row.zone === 'cabin'
        ? 'Cabin Side (Last)'
        : row.zone === 'gate'
        ? 'Gate Side (1st)'
        : 'Middle Bay';

    const vals = [
      `Drop #${row.dropNumber}: ${row.party}`,
      row.pos || '-',
      zoneLabel,
      linesArr.map((l) => `L${l}`).join(', ') || '-',
      `${totalBags} Bags`,
    ];

    let rx = padX;
    vals.forEach((v, i) => {
      ctx.fillStyle = i === 1 ? accentInk : ink;
      ctx.font = i >= 3 ? '700 10px monospace' : '600 10px system-ui, sans-serif';
      ctx.fillText(String(v).slice(0, 42), rx + 8, y + 16);
      if (i > 0) {
        ctx.beginPath();
        ctx.moveTo(rx, y);
        ctx.lineTo(rx, y + sRowH);
        ctx.stroke();
      }
      rx += sW[i];
    });
    y += sRowH;
  });

  y += 24;

  // Final Line-Wise Chart
  ctx.fillStyle = bwMode ? '#000000' : '#334155';
  ctx.font = '700 11px system-ui, sans-serif';
  ctx.fillText('FINAL LINE-WISE LOADING CHART (LINE 1 CABIN TO LINE N GATE)', padX, y);
  y += 8;

  const wLine = 74;
  const wPos = 104;
  const wAction = tableW - wLine - wPos - mats.length * matColW - totalColW;

  // Header showing both SAP Material Code & Product Description (White + Black Outline in B&W mode)
  ctx.fillStyle = bwMode ? '#ffffff' : '#0f172a';
  ctx.fillRect(padX, y, tableW, chartHeaderH);
  ctx.strokeStyle = borderDark;
  ctx.lineWidth = bwMode ? 1.8 : 1.5;
  ctx.strokeRect(padX, y, tableW, chartHeaderH);

  const hdrInk = bwMode ? '#000000' : '#ffffff';
  const hdrCodeInk = bwMode ? '#000000' : '#fde047';

  ctx.fillStyle = hdrInk;
  ctx.font = '700 10px system-ui, sans-serif';
  let hx = padX;
  ctx.fillText('Line No.', hx + 6, y + 28);
  hx += wLine;
  if (bwMode) {
    ctx.beginPath();
    ctx.moveTo(hx, y);
    ctx.lineTo(hx, y + chartHeaderH);
    ctx.stroke();
  }
  ctx.fillText('Bay Position', hx + 6, y + 28);
  hx += wPos;
  if (bwMode) {
    ctx.beginPath();
    ctx.moveTo(hx, y);
    ctx.lineTo(hx, y + chartHeaderH);
    ctx.stroke();
  }
  ctx.fillText('Physical Loader Action / Stacking Step', hx + 8, y + 28);
  hx += wAction;
  ctx.textAlign = 'center';
  mats.forEach((m) => {
    if (bwMode) {
      ctx.strokeStyle = '#000000';
      ctx.lineWidth = 1;
      ctx.beginPath();
      ctx.moveTo(hx, y);
      ctx.lineTo(hx, y + chartHeaderH);
      ctx.stroke();
    }
    const code = (plan.materialCodes?.[m] || '').trim();
    if (code) {
      ctx.fillStyle = hdrCodeInk;
      ctx.font = '800 8.5px monospace';
      ctx.fillText(code.slice(0, 11), hx + matColW / 2, y + 14);
      ctx.fillStyle = hdrInk;
      ctx.font = '700 9px system-ui, sans-serif';
      const line1 = m.slice(0, 10);
      const line2 = m.length > 10 ? m.slice(10, 20) : '';
      ctx.fillText(line1, hx + matColW / 2, y + 28);
      if (line2) ctx.fillText(line2, hx + matColW / 2, y + 39);
    } else {
      ctx.fillStyle = hdrInk;
      ctx.font = '700 9.5px system-ui, sans-serif';
      const line1 = m.slice(0, 10);
      const line2 = m.length > 10 ? m.slice(10, 20) : '';
      ctx.fillText(line1, hx + matColW / 2, line2 ? y + 22 : y + 28);
      if (line2) ctx.fillText(line2, hx + matColW / 2, y + 34);
    }
    hx += matColW;
  });
  if (bwMode) {
    ctx.beginPath();
    ctx.moveTo(hx, y);
    ctx.lineTo(hx, y + chartHeaderH);
    ctx.stroke();
  }
  ctx.fillStyle = hdrInk;
  ctx.font = '800 10px system-ui, sans-serif';
  ctx.fillText('Bay Total', hx + totalColW / 2, y + 28);
  ctx.textAlign = 'left';
  y += chartHeaderH;

  const flowPoints: EngineFlowPoint[] = [];
  const qtyLabelsToDraw: Array<{
    x: number;
    y: number;
    text: string;
    isPositive: boolean;
  }> = [];

  plan.planLines.forEach((line) => {
    const pCount = line.partyBreakdown.length;
    const subRows = pCount > 1 ? line.partyBreakdown : [line.partyBreakdown[0] || null];
    const bayTotalH = subRows.length * rowH;

    subRows.forEach((sub, sIdx) => {
      const ry = y + sIdx * rowH;
      ctx.fillStyle = bwMode
        ? '#ffffff'
        : pCount > 1
        ? sIdx === 0
          ? '#eef2ff'
          : '#ecfdf5'
        : '#ffffff';
      ctx.fillRect(padX, ry, tableW, rowH);
      ctx.strokeStyle = borderMid;
      ctx.lineWidth = 1;
      ctx.strokeRect(padX, ry, tableW, rowH);

      const ax = padX + wLine + wPos;
      if (sub) {
        const prefix =
          pCount > 1 ? (sIdx === 0 ? 'STEP 1 CABIN: ' : 'STEP 2 GATE: ') : '';
        ctx.fillStyle = bwMode
          ? '#000000'
          : pCount > 1
          ? sIdx === 0
            ? '#312e81'
            : '#065f46'
          : '#0f172a';
        ctx.font = '700 10px system-ui, sans-serif';
        const txt = `${prefix}${sub.pos ? `${sub.pos} | ` : ''}${sub.partyName} (${sub.totalBags}b)`;
        ctx.fillText(txt.slice(0, 52), ax + 8, ry + 22);
      } else {
        ctx.fillStyle = bwMode ? '#444444' : '#94a3b8';
        ctx.font = '500 10px system-ui, sans-serif';
        ctx.fillText('Empty Bay', ax + 8, ry + 22);
      }

      let mx = ax + wAction;
      mats.forEach((m) => {
        const q = sub ? sub.materials[m] || 0 : 0;
        if (q > 0) {
          ctx.fillStyle = bwMode
            ? '#ffffff'
            : pCount > 1
            ? sIdx === 0
              ? '#e0e7ff'
              : '#d1fae5'
            : '#fef3c7';
          ctx.fillRect(mx, ry, matColW, rowH);
          flowPoints.push({
            x: mx + matColW / 2,
            y: ry + rowH - 5,
            cellLeft: mx,
            cellRight: mx + matColW,
            cellBottom: ry + rowH,
          });
        }
        ctx.strokeStyle = bwMode ? '#000000' : '#475569';
        ctx.strokeRect(mx, ry, matColW, rowH);
        qtyLabelsToDraw.push({
          x: mx + matColW / 2,
          y: ry + 18,
          text: q > 0 ? String(q) : '-',
          isPositive: q > 0,
        });
        mx += matColW;
      });
    });

    ctx.fillStyle = bwMode ? '#ffffff' : pCount > 1 ? '#f1f5f9' : '#f8fafc';
    ctx.fillRect(padX, y, wLine, bayTotalH);
    ctx.strokeStyle = borderMid;
    ctx.strokeRect(padX, y, wLine, bayTotalH);
    ctx.fillStyle = ink;
    ctx.font = '800 11px system-ui, sans-serif';
    ctx.fillText(line.lineNo, padX + 8, y + bayTotalH / 2 + 2);

    ctx.fillStyle = '#ffffff';
    ctx.fillRect(padX + wLine, y, wPos, bayTotalH);
    ctx.strokeRect(padX + wLine, y, wPos, bayTotalH);
    ctx.fillStyle = bwMode
      ? '#000000'
      : line.position.includes('Cabin')
      ? '#4338ca'
      : line.position.includes('Gate')
      ? '#047857'
      : '#334155';
    ctx.font = '700 10px system-ui, sans-serif';
    ctx.fillText(line.position, padX + wLine + 6, y + bayTotalH / 2 + 3);

    const tx = padX + tableW - totalColW;
    ctx.fillStyle = bwMode ? '#ffffff' : pCount > 1 ? '#fef3c7' : '#f1f5f9';
    ctx.fillRect(tx, y, totalColW, bayTotalH);
    ctx.strokeRect(tx, y, totalColW, bayTotalH);
    ctx.textAlign = 'center';
    ctx.fillStyle = ink;
    ctx.font = '800 12px monospace';
    ctx.fillText(String(line.totalBags), tx + totalColW / 2, y + bayTotalH / 2 + 4);
    ctx.textAlign = 'left';

    y += bayTotalH;
  });

  // Draw Flow Path BEFORE drawing quantity digits so numbers stay crisp & unobstructed on top
  if (showFlowPath && flowPoints.length >= 2) {
    ctx.save();
    ctx.strokeStyle = bwMode ? '#000000' : '#dc2626';
    ctx.lineWidth = bwMode ? 1.5 : 1.5;
    ctx.lineJoin = 'round';
    ctx.lineCap = 'round';
    if (bwMode) {
      ctx.setLineDash([5, 3]);
    }
    ctx.beginPath();
    ctx.moveTo(flowPoints[0].x, flowPoints[0].y);
    for (let i = 0; i < flowPoints.length - 1; i++) {
      const segs = buildBorderGutterRoute(flowPoints[i], flowPoints[i + 1], 4, 3);
      segs.forEach((pt) => ctx.lineTo(pt.x, pt.y));
    }
    ctx.stroke();
    ctx.setLineDash([]);
    flowPoints.forEach((pt, idx) => {
      ctx.beginPath();
      ctx.arc(pt.x, pt.y, idx === 0 ? 3.2 : idx === flowPoints.length - 1 ? 2.8 : 1.9, 0, Math.PI * 2);
      ctx.fillStyle = bwMode ? '#000000' : idx === 0 ? '#16a34a' : '#dc2626';
      ctx.fill();
    });
    ctx.restore();
  }

  // Draw Quantity numbers strictly ABOVE the flow path
  ctx.textAlign = 'center';
  qtyLabelsToDraw.forEach((lbl) => {
    ctx.fillStyle = lbl.isPositive ? ink : bwMode ? '#666666' : '#cbd5e1';
    ctx.font = lbl.isPositive ? '800 11px monospace' : '500 10px monospace';
    ctx.fillText(lbl.text, lbl.x, lbl.y);
  });
  ctx.textAlign = 'left';

  ctx.fillStyle = bwMode ? '#ffffff' : '#dbeafe';
  ctx.fillRect(padX, y, tableW, 32);
  ctx.strokeStyle = borderDark;
  ctx.lineWidth = bwMode ? 1.8 : 1.5;
  ctx.strokeRect(padX, y, tableW, 32);
  ctx.fillStyle = ink;
  ctx.font = '800 11px system-ui, sans-serif';
  ctx.fillText('TOTAL MANIFEST SUMMARY (VERIFIED)', padX + 10, y + 20);

  let fx = padX + wLine + wPos + wAction;
  ctx.textAlign = 'center';
  let grandTotal = 0;
  mats.forEach((m) => {
    const sum = plan.planLines.reduce((acc, l) => acc + (l.materials[m] || 0), 0);
    grandTotal += sum;
    if (bwMode) {
      ctx.beginPath();
      ctx.moveTo(fx, y);
      ctx.lineTo(fx, y + 32);
      ctx.stroke();
    }
    ctx.fillStyle = ink;
    ctx.font = '800 11px monospace';
    ctx.fillText(String(sum), fx + matColW / 2, y + 20);
    fx += matColW;
  });
  if (bwMode) {
    ctx.beginPath();
    ctx.moveTo(fx, y);
    ctx.lineTo(fx, y + 32);
    ctx.stroke();
  }
  ctx.fillStyle = bwMode ? '#000000' : '#1e3a8a';
  ctx.font = '900 13px monospace';
  ctx.fillText(String(grandTotal), fx + totalColW / 2, y + 21);
  ctx.textAlign = 'left';

  y += 56;
  const signW = tableW / 3;
  const signs = ['Warehouse Supervisor', 'Driver Acknowledgement', 'Gate Out Security'];
  signs.forEach((s, i) => {
    const sxPos = padX + i * signW + 24;
    ctx.strokeStyle = bwMode ? '#000000' : '#64748b';
    ctx.lineWidth = 1;
    ctx.beginPath();
    ctx.moveTo(sxPos, y);
    ctx.lineTo(sxPos + signW - 48, y);
    ctx.stroke();
    ctx.fillStyle = ink;
    ctx.font = '700 10px system-ui, sans-serif';
    ctx.textAlign = 'center';
    ctx.fillText(s, sxPos + (signW - 48) / 2, y + 14);
  });
  ctx.textAlign = 'left';

  return canvas;
}

function toPdfAscii(val: string | number): string {
  return String(val ?? '')
    .replace(/₹/g, 'Rs.')
    .replace(/[➔→]/g, '->')
    .replace(/↓/g, 'v')
    .replace(/↑/g, '^')
    .replace(/[·•]/g, '|')
    .replace(/[—–]/g, '-')
    .replace(/[^\x20-\x7E]/g, ' ')
    .trim();
}

function fitPdfText(pdf: jsPDF, rawText: string, maxWidthMm: number): string {
  const txt = toPdfAscii(rawText);
  if (!txt || pdf.getTextWidth(txt) <= maxWidthMm) return txt;
  let end = txt.length;
  while (end > 2 && pdf.getTextWidth(`${txt.slice(0, end)}..`) > maxWidthMm) {
    end--;
  }
  return `${txt.slice(0, Math.max(1, end))}..`;
}

/**
 * Pure Vector Compressed Single-Page A4 Landscape PDF Generator.
 * Replaces multi-MB PNG bitmap embedding with ultra-sharp vector text + lines (~8-20 KB).
 * Supports Color and B&W Clear (No Color) crisp monochrome printing + zero-overlap flow path.
 */
export function buildLoadingPlanLandscapePdfDoc(
  plan: GeneratedSequencePlan,
  showFlowPath = true,
  bwMode = false
): jsPDF {
  const pdf = new jsPDF({
    orientation: 'landscape',
    unit: 'mm',
    format: 'a4',
    compress: true,
  });

  const pageWidth = 297;
  const pageHeight = 210;
  const margin = 6;
  const availW = pageWidth - margin * 2; // 285mm
  const availH = pageHeight - margin * 2; // 198mm

  const mats = plan.materials;
  const matCount = Math.max(1, mats.length);
  const hasAnyCode = mats.some((m) => Boolean(plan.materialCodes?.[m]));

  // Count rendered sub-rows in Section 5 chart
  let chartBodySubRows = 0;
  plan.planLines.forEach((line) => {
    chartBodySubRows += Math.max(1, line.partyBreakdown.length);
  });

  // Natural heights (mm) before auto-fit scaling onto single A4 Landscape sheet
  const titleBlockH = 11.5;
  const infoBoxH = 9.5;
  const sumSectionLabelH = 4.2;
  const sumHeadH = 5.5;
  const sumRowH = 5.0;
  const sumTableH = sumHeadH + Math.max(1, plan.sortedRows.length) * sumRowH;
  const chartSectionLabelH = 4.5;
  const chartHeadDescH = 7.5;
  const chartCodeRowH = hasAnyCode ? 4.8 : 0;
  const chartSubRowH = 6.8;
  const chartTotalRowH = 6.2;
  const signAreaH = 11.5;
  const gapsH = 2.5 + 2.5 + 3.0 + 3.0;

  const estTotalH =
    titleBlockH +
    infoBoxH +
    sumSectionLabelH +
    sumTableH +
    chartSectionLabelH +
    chartHeadDescH +
    chartCodeRowH +
    chartBodySubRows * chartSubRowH +
    chartTotalRowH +
    signAreaH +
    gapsH;

  const vComp = Math.min(1, availH / estTotalH);
  const scaleFs = (pt: number) => Math.max(5.2, pt * (0.65 + 0.35 * vComp));

  let y = margin;

  // 1. Header Banner
  pdf.setTextColor(bwMode ? 0 : 15, bwMode ? 0 : 23, bwMode ? 0 : 42);
  pdf.setFont('helvetica', 'bold');
  pdf.setFontSize(scaleFs(13));
  pdf.text('TRUCK LOADING MANIFEST & BAY SEQUENCE', margin, y + 4.2 * vComp);

  pdf.setTextColor(bwMode ? 0 : 71, bwMode ? 0 : 85, bwMode ? 0 : 105);
  pdf.setFontSize(scaleFs(7.5));
  pdf.text('LIFO LOADING SEQUENCE & WAREHOUSE STAGING SLIP', margin, y + 8.2 * vComp);

  if (bwMode) pdf.setTextColor(0, 0, 0);
  else pdf.setTextColor(3, 105, 161);
  pdf.setFont('helvetica', 'bold');
  pdf.setFontSize(scaleFs(10.5));
  pdf.text(toPdfAscii(plan.slipNo), pageWidth - margin, y + 4.2 * vComp, { align: 'right' });

  pdf.setTextColor(bwMode ? 0 : 51, bwMode ? 0 : 65, bwMode ? 0 : 85);
  pdf.setFont('helvetica', 'normal');
  pdf.setFontSize(scaleFs(8));
  pdf.text(
    `Date: ${toPdfAscii(plan.date)} | Operator: ${toPdfAscii(plan.operator)}`,
    pageWidth - margin,
    y + 8.2 * vComp,
    { align: 'right' }
  );

  y += titleBlockH * vComp;
  pdf.setDrawColor(bwMode ? 0 : 15, bwMode ? 0 : 23, bwMode ? 0 : 42);
  pdf.setLineWidth(0.5);
  pdf.line(margin, y, margin + availW, y);
  y += 2.2 * vComp;

  // 2. Vehicle Info Strip
  const scaledInfoH = infoBoxH * vComp;
  if (bwMode) {
    pdf.setFillColor(255, 255, 255);
    pdf.setDrawColor(0, 0, 0);
  } else {
    pdf.setFillColor(248, 250, 252);
    pdf.setDrawColor(203, 213, 225);
  }
  pdf.setLineWidth(0.28);
  pdf.rect(margin, y, availW, scaledInfoH, 'FD');

  const infoItems = [
    ['Vehicle Reg No:', plan.vehicleNo],
    ['Driver Details:', plan.driver],
    ['Total Capacity:', `${plan.capacity} Bags`],
    ['Loading Structure:', `${plan.numLines} Bays (LIFO)`],
  ];
  const infoStep = availW / 4;
  infoItems.forEach(([lbl, val], i) => {
    const cx = margin + i * infoStep + 2.5;
    if (i > 0) {
      pdf.setDrawColor(bwMode ? 0 : 226, bwMode ? 0 : 232, bwMode ? 0 : 240);
      pdf.line(margin + i * infoStep, y, margin + i * infoStep, y + scaledInfoH);
    }
    pdf.setTextColor(bwMode ? 30 : 100, bwMode ? 30 : 116, bwMode ? 30 : 139);
    pdf.setFont('helvetica', 'normal');
    pdf.setFontSize(scaleFs(6.8));
    pdf.text(lbl, cx, y + 3.4 * vComp);

    if (bwMode) pdf.setTextColor(0, 0, 0);
    else pdf.setTextColor(i === 3 ? 3 : 15, i === 3 ? 105 : 23, i === 3 ? 161 : 42);
    pdf.setFont('helvetica', 'bold');
    pdf.setFontSize(scaleFs(8.5));
    pdf.text(fitPdfText(pdf, val, infoStep - 5), cx, y + 7.4 * vComp);
  });

  y += scaledInfoH + 2.5 * vComp;

  // 3. Party Summary Section
  pdf.setTextColor(bwMode ? 0 : 51, bwMode ? 0 : 65, bwMode ? 0 : 85);
  pdf.setFont('helvetica', 'bold');
  pdf.setFontSize(scaleFs(7.5));
  pdf.text('PARTY ZONE & BAY MAPPING SUMMARY', margin, y + 2.8 * vComp);
  y += sumSectionLabelH * vComp;

  const sW = [availW * 0.35, availW * 0.14, availW * 0.19, availW * 0.21, availW * 0.11];
  const sHeads = ['Party / Customer Details', 'POS / DR Code', 'Target Zone', 'Assigned Lines', 'Total Bags'];
  const sHeadH = sumHeadH * vComp;

  if (bwMode) {
    pdf.setFillColor(255, 255, 255);
    pdf.setDrawColor(0, 0, 0);
  } else {
    pdf.setFillColor(241, 245, 249);
    pdf.setDrawColor(15, 23, 42);
  }
  pdf.setLineWidth(bwMode ? 0.42 : 0.35);
  pdf.rect(margin, y, availW, sHeadH, 'FD');

  let sx = margin;
  pdf.setTextColor(bwMode ? 0 : 15, bwMode ? 0 : 23, bwMode ? 0 : 42);
  pdf.setFont('helvetica', 'bold');
  pdf.setFontSize(scaleFs(7));
  sHeads.forEach((h, i) => {
    if (i > 0) pdf.line(sx, y, sx, y + sHeadH);
    pdf.text(h, sx + 2, y + sHeadH * 0.67);
    sx += sW[i];
  });
  y += sHeadH;

  const sRowH = sumRowH * vComp;
  plan.sortedRows.forEach((row) => {
    pdf.setFillColor(255, 255, 255);
    pdf.setDrawColor(bwMode ? 0 : 71, bwMode ? 0 : 85, bwMode ? 0 : 105);
    pdf.setLineWidth(bwMode ? 0.25 : 0.2);
    pdf.rect(margin, y, availW, sRowH, 'FD');

    const pKey = `${row.pos || row.party || 'Party'}#${row.originalIndex}`;
    const linesArr = plan.partyLineAllocation[pKey] || [];
    const totalBags = getPartyTotalBags(row, mats);
    const zoneLabel =
      row.zone === 'cabin'
        ? 'Cabin Side (Last)'
        : row.zone === 'gate'
        ? 'Gate Side (1st)'
        : 'Middle Bay';

    const vals = [
      `Drop #${row.dropNumber}: ${row.party || 'Customer'}`,
      row.pos || '-',
      zoneLabel,
      linesArr.map((l) => `L${l}`).join(', ') || '-',
      `${totalBags} Bags`,
    ];

    let rx = margin;
    vals.forEach((v, i) => {
      if (i > 0) pdf.line(rx, y, rx, y + sRowH);
      if (bwMode) pdf.setTextColor(0, 0, 0);
      else pdf.setTextColor(i === 1 ? 3 : 15, i === 1 ? 105 : 23, i === 1 ? 161 : 42);
      pdf.setFont('helvetica', i === 1 || i >= 3 ? 'bold' : 'normal');
      pdf.setFontSize(scaleFs(6.9));
      const alignRight = i === 4;
      if (alignRight) {
        pdf.text(fitPdfText(pdf, v, sW[i] - 3), rx + sW[i] - 2, y + sRowH * 0.68, { align: 'right' });
      } else {
        pdf.text(fitPdfText(pdf, v, sW[i] - 3), rx + 2, y + sRowH * 0.68);
      }
      rx += sW[i];
    });
    y += sRowH;
  });

  y += 2.8 * vComp;

  // 4. Final Line-Wise Chart
  pdf.setTextColor(bwMode ? 0 : 51, bwMode ? 0 : 65, bwMode ? 0 : 85);
  pdf.setFont('helvetica', 'bold');
  pdf.setFontSize(scaleFs(7.5));
  pdf.text(
    `FINAL LINE-WISE LOADING CHART (LINE 1 CABIN TO LINE ${plan.numLines} GATE)`,
    margin,
    y + 3 * vComp
  );
  y += chartSectionLabelH * vComp;

  const wLine = 17;
  const wPos = 24;
  const wTotal = 18;
  const fixedNonMatW = wLine + wPos + wTotal;
  const wAction = Math.max(48, Math.min(72, availW * 0.25));
  const remMatW = availW - fixedNonMatW - wAction;
  const wMat = remMatW / matCount;

  const cDescH = chartHeadDescH * vComp;
  const cCodeH = chartCodeRowH * vComp;
  const fullHeaderH = cDescH + cCodeH;

  // Header Row (Dark navy in Color mode; Pure White + Bold Black Borders in B&W Clear mode)
  if (bwMode) {
    pdf.setFillColor(255, 255, 255);
    pdf.setDrawColor(0, 0, 0);
    pdf.setLineWidth(0.45);
  } else {
    pdf.setFillColor(15, 23, 42);
    pdf.setDrawColor(15, 23, 42);
    pdf.setLineWidth(0.35);
  }
  pdf.rect(margin, y, availW, fullHeaderH, 'FD');

  // Material Code sub-strip inside bottom of header
  if (hasAnyCode) {
    if (!bwMode) {
      pdf.setFillColor(30, 41, 59);
      pdf.rect(margin + wLine + wPos + wAction, y + cDescH, wMat * matCount, cCodeH, 'F');
    }
    pdf.setDrawColor(bwMode ? 0 : 71, bwMode ? 0 : 85, bwMode ? 0 : 105);
    pdf.setLineWidth(bwMode ? 0.25 : 0.18);
    pdf.line(
      bwMode ? margin + wLine + wPos : margin + wLine + wPos + wAction,
      y + cDescH,
      margin + availW - wTotal,
      y + cDescH
    );
  }

  let hx = margin;
  if (bwMode) pdf.setTextColor(0, 0, 0);
  else pdf.setTextColor(255, 255, 255);
  pdf.setFont('helvetica', 'bold');
  pdf.setFontSize(scaleFs(7));
  pdf.text('Line No.', hx + 1.5, y + fullHeaderH * 0.56);
  hx += wLine;
  pdf.setDrawColor(bwMode ? 0 : 51, bwMode ? 0 : 65, bwMode ? 0 : 85);
  pdf.line(hx, y, hx, y + fullHeaderH);
  pdf.text('Bay Pos', hx + 1.5, y + fullHeaderH * 0.56);
  hx += wPos;
  pdf.line(hx, y, hx, y + fullHeaderH);
  pdf.text('Physical Loader Action / Stacking Step', hx + 2, y + (hasAnyCode ? cDescH * 0.65 : fullHeaderH * 0.56));
  if (hasAnyCode) {
    if (bwMode) pdf.setTextColor(0, 0, 0);
    else pdf.setTextColor(253, 224, 71);
    pdf.setFontSize(scaleFs(6.4));
    pdf.text('Material Code ->', hx + wAction - 2, y + cDescH + cCodeH * 0.68, { align: 'right' });
  }
  hx += wAction;

  // Material columns header: Description on top + SAP Material Code below
  mats.forEach((m) => {
    pdf.setDrawColor(bwMode ? 0 : 51, bwMode ? 0 : 65, bwMode ? 0 : 85);
    pdf.line(hx, y, hx, y + fullHeaderH);

    if (bwMode) pdf.setTextColor(0, 0, 0);
    else pdf.setTextColor(255, 255, 255);
    pdf.setFont('helvetica', 'bold');
    const cleanDesc = toPdfAscii(m);
    const matFontPt = scaleFs(wMat < 11 ? 5.3 : wMat < 14 ? 5.8 : 6.4);
    pdf.setFontSize(matFontPt);
    const wrapped = pdf.splitTextToSize(cleanDesc, Math.max(6, wMat - 1.4)) as string[];
    const descLines = wrapped.slice(0, 2);
    if (descLines.length === 1) {
      pdf.text(descLines[0], hx + wMat / 2, y + cDescH * 0.62, { align: 'center' });
    } else {
      pdf.text(descLines[0], hx + wMat / 2, y + cDescH * 0.39, { align: 'center' });
      pdf.text(descLines[1], hx + wMat / 2, y + cDescH * 0.78, { align: 'center' });
    }

    if (hasAnyCode) {
      const code = toPdfAscii(plan.materialCodes?.[m] || '');
      if (bwMode) pdf.setTextColor(0, 0, 0);
      else pdf.setTextColor(253, 224, 71);
      pdf.setFont('helvetica', 'bold');
      pdf.setFontSize(scaleFs(wMat < 11 ? 5.0 : 5.6));
      pdf.text(
        code ? fitPdfText(pdf, code, wMat - 1) : '-',
        hx + wMat / 2,
        y + cDescH + cCodeH * 0.68,
        { align: 'center' }
      );
    }

    hx += wMat;
  });

  pdf.setDrawColor(bwMode ? 0 : 51, bwMode ? 0 : 65, bwMode ? 0 : 85);
  pdf.line(hx, y, hx, y + fullHeaderH);
  if (bwMode) pdf.setTextColor(0, 0, 0);
  else pdf.setTextColor(255, 255, 255);
  pdf.setFont('helvetica', 'bold');
  pdf.setFontSize(scaleFs(7));
  pdf.text('Bay Total', hx + wTotal / 2, y + fullHeaderH * 0.56, { align: 'center' });

  y += fullHeaderH;

  // Plan Body Rows — Defer qty digit text until AFTER flow path is rendered so numbers sit cleanly on top
  const cSubRowH = chartSubRowH * vComp;
  const flowPoints: EngineFlowPoint[] = [];
  const pdfQtyLabels: Array<{
    x: number;
    y: number;
    text: string;
    isPositive: boolean;
  }> = [];

  plan.planLines.forEach((line) => {
    const pCount = line.partyBreakdown.length;
    const subRows = pCount > 1 ? line.partyBreakdown : [line.partyBreakdown[0] || null];
    const bayTotalH = subRows.length * cSubRowH;

    subRows.forEach((sub, sIdx) => {
      const ry = y + sIdx * cSubRowH;
      if (bwMode) {
        pdf.setFillColor(255, 255, 255);
      } else if (pCount > 1) {
        pdf.setFillColor(sIdx === 0 ? 238 : 236, sIdx === 0 ? 242 : 253, sIdx === 0 ? 255 : 245);
      } else {
        pdf.setFillColor(255, 255, 255);
      }
      pdf.setDrawColor(bwMode ? 0 : 71, bwMode ? 0 : 85, bwMode ? 0 : 105);
      pdf.setLineWidth(bwMode ? 0.25 : 0.2);
      pdf.rect(margin, ry, availW, cSubRowH, 'FD');

      const ax = margin + wLine + wPos;
      if (sub) {
        const prefix = pCount > 1 ? (sIdx === 0 ? 'STEP 1 CABIN: ' : 'STEP 2 GATE: ') : '';
        if (bwMode) {
          pdf.setTextColor(0, 0, 0);
        } else if (pCount > 1) {
          if (sIdx === 0) pdf.setTextColor(49, 46, 129);
          else pdf.setTextColor(6, 95, 70);
        } else {
          pdf.setTextColor(15, 23, 42);
        }
        pdf.setFont('helvetica', 'bold');
        pdf.setFontSize(scaleFs(6.6));
        const txt = `${prefix}${sub.pos ? `${sub.pos} | ` : ''}${sub.partyName} (${sub.totalBags}b)`;
        pdf.text(fitPdfText(pdf, txt, wAction - 3), ax + 1.8, ry + cSubRowH * 0.62);
      } else {
        pdf.setTextColor(bwMode ? 80 : 148, bwMode ? 80 : 163, bwMode ? 80 : 184);
        pdf.setFont('helvetica', 'normal');
        pdf.setFontSize(scaleFs(6.6));
        pdf.text('Empty Bay', ax + 1.8, ry + cSubRowH * 0.62);
      }

      let mx = ax + wAction;
      mats.forEach((m) => {
        const q = sub ? sub.materials[m] || 0 : 0;
        if (q > 0) {
          if (bwMode) {
            pdf.setFillColor(255, 255, 255);
          } else if (pCount > 1) {
            pdf.setFillColor(sIdx === 0 ? 224 : 209, sIdx === 0 ? 231 : 250, sIdx === 0 ? 255 : 229);
          } else {
            pdf.setFillColor(254, 243, 199);
          }
          pdf.setDrawColor(bwMode ? 0 : 71, bwMode ? 0 : 85, bwMode ? 0 : 105);
          pdf.rect(mx, ry, wMat, cSubRowH, 'FD');
          flowPoints.push({
            x: mx + wMat / 2,
            y: ry + cSubRowH - 0.9 * vComp,
            cellLeft: mx,
            cellRight: mx + wMat,
            cellBottom: ry + cSubRowH,
          });
        } else {
          pdf.setDrawColor(bwMode ? 0 : 71, bwMode ? 0 : 85, bwMode ? 0 : 105);
          pdf.rect(mx, ry, wMat, cSubRowH, 'D');
        }

        pdfQtyLabels.push({
          x: mx + wMat / 2,
          y: ry + cSubRowH * 0.48,
          text: q > 0 ? String(q) : '-',
          isPositive: q > 0,
        });
        mx += wMat;
      });
    });

    // Merged Line No cell
    if (bwMode) {
      pdf.setFillColor(255, 255, 255);
      pdf.setDrawColor(0, 0, 0);
    } else {
      pdf.setFillColor(pCount > 1 ? 241 : 248, pCount > 1 ? 245 : 250, pCount > 1 ? 249 : 252);
      pdf.setDrawColor(51, 65, 85);
    }
    pdf.setLineWidth(bwMode ? 0.25 : 0.22);
    pdf.rect(margin, y, wLine, bayTotalH, 'FD');
    pdf.setTextColor(bwMode ? 0 : 15, bwMode ? 0 : 23, bwMode ? 0 : 42);
    pdf.setFont('helvetica', 'bold');
    pdf.setFontSize(scaleFs(7));
    pdf.text(toPdfAscii(line.lineNo), margin + 1.5, y + bayTotalH / 2 + 0.8);

    // Merged Position cell
    pdf.setFillColor(255, 255, 255);
    pdf.rect(margin + wLine, y, wPos, bayTotalH, 'FD');
    if (bwMode) pdf.setTextColor(0, 0, 0);
    else if (line.position.includes('Cabin')) pdf.setTextColor(67, 56, 202);
    else if (line.position.includes('Gate')) pdf.setTextColor(4, 120, 87);
    else pdf.setTextColor(51, 65, 85);
    pdf.setFont('helvetica', 'bold');
    pdf.setFontSize(scaleFs(6.4));
    pdf.text(fitPdfText(pdf, line.position, wPos - 2), margin + wLine + 1.2, y + bayTotalH / 2 + 0.8);

    // Merged Bay Total cell
    const tx = margin + availW - wTotal;
    if (bwMode) pdf.setFillColor(255, 255, 255);
    else if (pCount > 1) pdf.setFillColor(254, 243, 199);
    else pdf.setFillColor(241, 245, 249);
    pdf.rect(tx, y, wTotal, bayTotalH, 'FD');
    pdf.setTextColor(bwMode ? 0 : 15, bwMode ? 0 : 23, bwMode ? 0 : 42);
    pdf.setFont('helvetica', 'bold');
    pdf.setFontSize(scaleFs(7.8));
    pdf.text(String(line.totalBags), tx + wTotal / 2, y + bayTotalH / 2 + 1.0, { align: 'center' });

    y += bayTotalH;
  });

  // Draw Vector Flow Path along dedicated bottom tracks & empty row/column gutters (zero overlap)
  if (showFlowPath && flowPoints.length >= 2) {
    pdf.setDrawColor(bwMode ? 0 : 220, bwMode ? 0 : 38, bwMode ? 0 : 38);
    pdf.setLineWidth(bwMode ? 0.36 : 0.42);
    if (bwMode && typeof (pdf as unknown as { setLineDashPattern?: (a: number[], p: number) => void }).setLineDashPattern === 'function') {
      (pdf as unknown as { setLineDashPattern: (a: number[], p: number) => void }).setLineDashPattern([1.2, 0.8], 0);
    }
    let prevX = flowPoints[0].x;
    let prevY = flowPoints[0].y;
    for (let i = 0; i < flowPoints.length - 1; i++) {
      const segs = buildBorderGutterRoute(flowPoints[i], flowPoints[i + 1], 1.2, Math.min(0.65, wMat * 0.08));
      segs.forEach((pt) => {
        pdf.line(prevX, prevY, pt.x, pt.y);
        prevX = pt.x;
        prevY = pt.y;
      });
    }
    if (bwMode && typeof (pdf as unknown as { setLineDashPattern?: (a: number[], p: number) => void }).setLineDashPattern === 'function') {
      (pdf as unknown as { setLineDashPattern: (a: number[], p: number) => void }).setLineDashPattern([], 0);
    }

    flowPoints.forEach((pt, idx) => {
      if (bwMode) pdf.setFillColor(0, 0, 0);
      else if (idx === 0) pdf.setFillColor(22, 163, 74);
      else pdf.setFillColor(220, 38, 38);
      const rad = idx === 0 ? 0.85 : idx === flowPoints.length - 1 ? 0.78 : 0.48;
      pdf.circle(pt.x, pt.y, rad, 'F');
    });
  }

  // Draw all quantity numbers in upper half AFTER path so digits stay 100% unobstructed
  pdfQtyLabels.forEach((lbl) => {
    if (lbl.isPositive) {
      pdf.setTextColor(bwMode ? 0 : 15, bwMode ? 0 : 23, bwMode ? 0 : 42);
      pdf.setFont('helvetica', 'bold');
      pdf.setFontSize(scaleFs(7.2));
    } else {
      pdf.setTextColor(bwMode ? 105 : 203, bwMode ? 105 : 213, bwMode ? 105 : 225);
      pdf.setFont('helvetica', 'normal');
      pdf.setFontSize(scaleFs(6.4));
    }
    pdf.text(lbl.text, lbl.x, lbl.y, { align: 'center' });
  });

  // Grand Total Row
  const cTotH = chartTotalRowH * vComp;
  if (bwMode) {
    pdf.setFillColor(255, 255, 255);
    pdf.setDrawColor(0, 0, 0);
    pdf.setLineWidth(0.45);
  } else {
    pdf.setFillColor(219, 234, 254);
    pdf.setDrawColor(15, 23, 42);
    pdf.setLineWidth(0.38);
  }
  pdf.rect(margin, y, availW, cTotH, 'FD');

  pdf.setTextColor(bwMode ? 0 : 15, bwMode ? 0 : 23, bwMode ? 0 : 42);
  pdf.setFont('helvetica', 'bold');
  pdf.setFontSize(scaleFs(7.2));
  pdf.text('TOTAL MANIFEST SUMMARY (VERIFIED)', margin + 2, y + cTotH * 0.66);

  let fx = margin + wLine + wPos + wAction;
  let grandTotal = 0;
  mats.forEach((m) => {
    const sum = plan.planLines.reduce((acc, l) => acc + (l.materials[m] || 0), 0);
    grandTotal += sum;
    if (bwMode) {
      pdf.setDrawColor(0, 0, 0);
      pdf.setLineWidth(0.25);
      pdf.line(fx, y, fx, y + cTotH);
    }
    pdf.setTextColor(bwMode ? 0 : 15, bwMode ? 0 : 23, bwMode ? 0 : 42);
    pdf.setFontSize(scaleFs(7.2));
    pdf.text(String(sum), fx + wMat / 2, y + cTotH * 0.66, { align: 'center' });
    fx += wMat;
  });

  if (bwMode) {
    pdf.line(fx, y, fx, y + cTotH);
    pdf.setTextColor(0, 0, 0);
  } else {
    pdf.setTextColor(30, 58, 138);
  }
  pdf.setFontSize(scaleFs(8.5));
  pdf.text(String(grandTotal), fx + wTotal / 2, y + cTotH * 0.68, { align: 'center' });

  y += cTotH + 7.5 * vComp;

  // Verification Signatures
  const signW = availW / 3;
  const signs = ['Warehouse Supervisor', 'Driver Acknowledgement', 'Gate Out Security'];
  signs.forEach((s, i) => {
    const sxPos = margin + i * signW + 8;
    pdf.setDrawColor(bwMode ? 0 : 100, bwMode ? 0 : 116, bwMode ? 0 : 139);
    pdf.setLineWidth(0.28);
    pdf.line(sxPos, y, sxPos + signW - 16, y);
    pdf.setTextColor(bwMode ? 0 : 15, bwMode ? 0 : 23, bwMode ? 0 : 42);
    pdf.setFont('helvetica', 'bold');
    pdf.setFontSize(scaleFs(7));
    pdf.text(s, sxPos + (signW - 16) / 2, y + 3.6 * vComp, { align: 'center' });
  });

  return pdf;
}

export async function exportLoadingPlanLandscapePdf(
  plan: GeneratedSequencePlan,
  showFlowPath = true,
  bwMode = false
): Promise<number> {
  const pdf = buildLoadingPlanLandscapePdfDoc(plan, showFlowPath, bwMode);
  const bytes = pdf.output('arraybuffer').byteLength;
  const modeTag = bwMode ? '_BW' : '';
  const fileName = `Loading_Sequence_${plan.slipNo}_${plan.vehicleNo}${modeTag}_Landscape.pdf`;
  pdf.save(fileName);
  return bytes;
}
