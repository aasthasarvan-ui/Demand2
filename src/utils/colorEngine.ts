import { SheetTabId } from '../types/demand';

export interface DemandColorTheme {
  rowFill: string;
  rowFont: string;
  headerFill: string;
  borderTint: string;
}

export interface DemandColorHexTheme {
  rowFillArgb: string;
  rowFontArgb: string;
  headerFillArgb: string;
}

// Exact 24 high-contrast pastel fill palette from VBA GetDemandRowFillColorBySlotV16
const PASTEL_PALETTE: ReadonlyArray<[number, number, number]> = [
  [217, 234, 253],
  [253, 233, 217],
  [226, 239, 218],
  [242, 220, 251],
  [217, 247, 244],
  [255, 224, 230],
  [255, 246, 204],
  [224, 226, 255],
  [240, 245, 212],
  [252, 228, 244],
  [214, 242, 255],
  [250, 226, 214],
  [219, 245, 228],
  [235, 224, 255],
  [255, 238, 204],
  [217, 238, 235],
  [253, 219, 222],
  [232, 244, 216],
  [222, 232, 250],
  [248, 224, 236],
  [218, 246, 238],
  [252, 236, 222],
  [230, 228, 252],
  [244, 242, 216],
];

function toRgbCss(r: number, g: number, b: number): string {
  return `rgb(${Math.round(r)}, ${Math.round(g)}, ${Math.round(b)})`;
}

function toArgbHex(r: number, g: number, b: number): string {
  const clamp = (v: number) => Math.max(0, Math.min(255, Math.round(v)));
  const hex = (v: number) => clamp(v).toString(16).padStart(2, '0').toUpperCase();
  return `FF${hex(r)}${hex(g)}${hex(b)}`;
}

export function extractDigits(value: string): string {
  return (value || '').replace(/\D+/g, '');
}

export function formatColorCode(seq: number): string {
  if (seq <= 999) {
    return `CLR-${String(seq).padStart(3, '0')}`;
  }
  return `CLR-${seq}`;
}

export function colorCodeSeedNumber(colorCode: string): number {
  const digits = extractDigits(colorCode);
  const parsed = parseInt(digits || '1', 10);
  return Number.isNaN(parsed) || parsed < 1 ? 1 : parsed;
}

export function nextUnusedColorCode(
  usedCodes: Set<string>,
  storedCounter: number
): { code: string; nextCounter: number } {
  let maxNum = Math.max(0, storedCounter);

  usedCodes.forEach((code) => {
    const num = parseInt(extractDigits(code), 10);
    if (!Number.isNaN(num) && num > maxNum) {
      maxNum = num;
    }
  });

  let nextSeq = maxNum + 1;
  let candidate = formatColorCode(nextSeq);
  while (usedCodes.has(candidate.toUpperCase())) {
    nextSeq += 1;
    candidate = formatColorCode(nextSeq);
  }

  return { code: candidate, nextCounter: nextSeq };
}

const CURATED_INDEX_MAP: Map<number, number> = (() => {
  const RANGE_SPAN = 66;
  const map = new Map<number, number>();
  PASTEL_PALETTE.forEach(([r, g, b], i) => {
    const linearIdx = (r - 190) * RANGE_SPAN * RANGE_SPAN + (g - 190) * RANGE_SPAN + (b - 190);
    map.set(linearIdx, i);
  });
  return map;
})();

function computeDemandRgbTriples(colorCode: string): {
  fill: [number, number, number];
  font: [number, number, number];
  header: [number, number, number];
} {
  if ((colorCode || '').toUpperCase() === 'CLR-ALL') {
    return {
      fill: [241, 245, 249],
      font: [15, 23, 42],
      header: [31, 78, 120],
    };
  }

  const slotNum = colorCodeSeedNumber(colorCode);
  const s = Math.max(1, slotNum);

  let rFill: number;
  let gFill: number;
  let bFill: number;

  const RANGE_SPAN = 66;
  const TOTAL_PASTELS = 287496; // 66 * 66 * 66 = 2^3 * 3^3 * 11^3
  // Strictly coprime to 287496 (not divisible by 2, 3, or 11) -> full 287,496 bijection
  const COPRIME_STEP = 109379;
  const NON_CURATED_LIMIT = TOTAL_PASTELS - PASTEL_PALETTE.length;

  if (s <= PASTEL_PALETTE.length) {
    [rFill, gFill, bFill] = PASTEL_PALETTE[s - 1];
  } else if (s <= TOTAL_PASTELS) {
    const seqIdx = s - PASTEL_PALETTE.length - 1; // 0 .. NON_CURATED_LIMIT - 1
    let idx = (seqIdx * COPRIME_STEP) % TOTAL_PASTELS;
    // If the bijective step lands on one of the 24 curated RGBs, deterministically
    // remap it into the unused tail slots [NON_CURATED_LIMIT .. TOTAL_PASTELS - 1]
    // (re-probing in the rare case a tail slot is itself curated) -> 0 collisions across 287,496 colors.
    if (CURATED_INDEX_MAP.has(idx)) {
      let tailSlot = NON_CURATED_LIMIT + CURATED_INDEX_MAP.get(idx)!;
      idx = (tailSlot * COPRIME_STEP) % TOTAL_PASTELS;
      let guard = 0;
      while (CURATED_INDEX_MAP.has(idx) && guard < PASTEL_PALETTE.length) {
        tailSlot = NON_CURATED_LIMIT + ((tailSlot - NON_CURATED_LIMIT + 1) % PASTEL_PALETTE.length);
        idx = (tailSlot * COPRIME_STEP) % TOTAL_PASTELS;
        guard += 1;
      }
    }
    rFill = 190 + Math.floor(idx / (RANGE_SPAN * RANGE_SPAN));
    gFill = 190 + Math.floor((idx % (RANGE_SPAN * RANGE_SPAN)) / RANGE_SPAN);
    bFill = 190 + (idx % RANGE_SPAN);
  } else {
    // Beyond 287,496 demands: full 24-bit RGB coprime bijection (odd multiplier coprime to 2^24)
    const fullIdx = ((s - TOTAL_PASTELS - 1) * 1103515245) % 16777216;
    rFill = Math.floor(fullIdx / 65536) % 256;
    gFill = Math.floor((fullIdx % 65536) / 256) % 256;
    bFill = fullIdx % 256;
  }

  const rFont = 15 + ((s * 37) % 70);
  const gFont = 15 + ((s * 71) % 70);
  const bFont = 15 + ((s * 103) % 70);

  const rHdr = 35 + ((s * 59) % 120);
  const gHdr = 35 + ((s * 89) % 120);
  const bHdr = 35 + ((s * 127) % 120);

  return {
    fill: [rFill, gFill, bFill],
    font: [rFont, gFont, bFont],
    header: [rHdr, gHdr, bHdr],
  };
}

export function getDemandColorTheme(colorCode: string): DemandColorTheme {
  const { fill, font, header } = computeDemandRgbTriples(colorCode);
  return {
    rowFill: toRgbCss(fill[0], fill[1], fill[2]),
    rowFont: toRgbCss(font[0], font[1], font[2]),
    headerFill: toRgbCss(header[0], header[1], header[2]),
    borderTint: toRgbCss(
      Math.max(160, fill[0] - 28),
      Math.max(160, fill[1] - 28),
      Math.max(160, fill[2] - 28)
    ),
  };
}

export function getDemandColorHexTheme(colorCode: string): DemandColorHexTheme {
  const { fill, font, header } = computeDemandRgbTriples(colorCode);
  return {
    rowFillArgb: toArgbHex(fill[0], fill[1], fill[2]),
    rowFontArgb: toArgbHex(font[0], font[1], font[2]),
    headerFillArgb: toArgbHex(header[0], header[1], header[2]),
  };
}

// Unique tab accent colors matching VBA ApplyUniqueSheetTabColorV16 + Row-Wise + Product Tally + Route Plan sheets
export const SHEET_TAB_COLORS: Record<SheetTabId, string> = {
  quick_input: 'rgb(0, 112, 192)',
  route_planner: 'rgb(2, 132, 199)',
  fg_pipeline: 'rgb(5, 150, 105)',
  demand_view: 'rgb(0, 176, 80)',
  row_wise: 'rgb(15, 118, 110)',
  demand_archive: 'rgb(112, 48, 160)',
  sap_punch: 'rgb(237, 125, 49)',
  product_tally: 'rgb(190, 24, 93)',
  daily_summary: 'rgb(31, 78, 120)',
  remaining_balance: 'rgb(192, 0, 0)',
  partial_materials: 'rgb(217, 119, 6)',
  dispatch_register: 'rgb(13, 148, 136)',
  loading_floor: 'rgb(21, 128, 61)',
  loading_sequence: 'rgb(3, 105, 161)',
  freight_ledger: 'rgb(79, 70, 229)',
  master_sheet: 'rgb(67, 56, 202)',
  all_merged: 'rgb(0, 139, 139)',
  all_individual: 'rgb(184, 134, 11)',
  cleaned_data: 'rgb(68, 114, 196)',
};

export const SHEET_TAB_ARGB: Record<SheetTabId, string> = {
  quick_input: 'FF0070C0',
  route_planner: 'FF0284C7',
  fg_pipeline: 'FF059669',
  demand_view: 'FF00B050',
  row_wise: 'FF0F766E',
  demand_archive: 'FF7030A0',
  sap_punch: 'FFED7D31',
  product_tally: 'FFBE185D',
  daily_summary: 'FF1F4E78',
  remaining_balance: 'FFC00000',
  partial_materials: 'FFD97706',
  dispatch_register: 'FF0D9488',
  loading_floor: 'FF15803D',
  loading_sequence: 'FF0369A1',
  freight_ledger: 'FF4F46E5',
  master_sheet: 'FF4338CA',
  all_merged: 'FF008B8B',
  all_individual: 'FFB8860B',
  cleaned_data: 'FF4472C4',
};
