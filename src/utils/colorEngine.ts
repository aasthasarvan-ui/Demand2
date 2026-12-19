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
  vl06o_reco: 'rgb(37, 99, 235)',
  product_tally: 'rgb(190, 24, 93)',
  daily_summary: 'rgb(31, 78, 120)',
  remaining_balance: 'rgb(192, 0, 0)',
  partial_materials: 'rgb(217, 119, 6)',
  dispatch_register: 'rgb(13, 148, 136)',
  ops_radar: 'rgb(180, 83, 9)',
  loading_floor: 'rgb(21, 128, 61)',
  loading_sequence: 'rgb(3, 105, 161)',
  freight_ledger: 'rgb(79, 70, 229)',
  master_sheet: 'rgb(67, 56, 202)',
  self_builder: 'rgb(14, 116, 144)',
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
  vl06o_reco: 'FF2563EB',
  product_tally: 'FFBE185D',
  daily_summary: 'FF1F4E78',
  remaining_balance: 'FFC00000',
  partial_materials: 'FFD97706',
  dispatch_register: 'FF0D9488',
  ops_radar: 'FFB45309',
  loading_floor: 'FF15803D',
  loading_sequence: 'FF0369A1',
  freight_ledger: 'FF4F46E5',
  master_sheet: 'FF4338CA',
  self_builder: 'FF0E7490',
  all_merged: 'FF008B8B',
  all_individual: 'FFB8860B',
  cleaned_data: 'FF4472C4',
};

export interface DistinctBadgeStyle {
  code: string;
  shortCode: string;
  displayLabel: string;
  bgCss: string;
  textCss: string;
  borderCss: string;
  dotCss: string;
  rgbFill: [number, number, number];
  rgbText: [number, number, number];
  rgbBorder: [number, number, number];
}

interface PaletteEntry {
  fill: [number, number, number];
  text: [number, number, number];
  border: [number, number, number];
  dot: [number, number, number];
}

// High-contrast accessible badge palette for Plant Codes
const PLANT_BADGE_PALETTE: ReadonlyArray<PaletteEntry> = [
  { fill: [219, 234, 254], text: [30, 64, 175], border: [147, 197, 253], dot: [37, 99, 235] },   // Blue (P1)
  { fill: [209, 250, 229], text: [6, 95, 70], border: [110, 231, 183], dot: [5, 150, 105] },     // Emerald (P2)
  { fill: [243, 232, 255], text: [107, 33, 168], border: [216, 180, 254], dot: [147, 51, 234] }, // Purple (P3)
  { fill: [255, 228, 230], text: [159, 18, 57], border: [253, 164, 175], dot: [225, 29, 72] },   // Rose (P4)
  { fill: [254, 243, 199], text: [146, 64, 14], border: [252, 211, 77], dot: [217, 119, 6] },    // Amber (P5)
  { fill: [207, 250, 254], text: [21, 94, 117], border: [103, 232, 249], dot: [8, 145, 178] },   // Cyan (P6)
  { fill: [250, 232, 255], text: [134, 25, 143], border: [240, 171, 252], dot: [192, 38, 211] }, // Fuchsia (P7)
  { fill: [236, 252, 203], text: [63, 98, 18], border: [190, 242, 100], dot: [101, 163, 13] },  // Lime (P8)
];

// High-contrast accessible badge palette for Distribution Channels (visually distinct from Plant palette)
const DIST_CH_BADGE_PALETTE: ReadonlyArray<PaletteEntry> = [
  { fill: [224, 242, 254], text: [7, 89, 133], border: [125, 211, 252], dot: [2, 132, 199] },    // 10 -> Sky Blue
  { fill: [237, 233, 254], text: [91, 33, 182], border: [196, 181, 253], dot: [124, 58, 237] },  // 20 -> Violet
  { fill: [204, 251, 241], text: [17, 94, 89], border: [94, 234, 212], dot: [13, 148, 136] },    // 30 -> Teal
  { fill: [255, 237, 213], text: [154, 52, 18], border: [253, 186, 116], dot: [234, 88, 12] },   // 40 / POS -> Orange
  { fill: [220, 252, 231], text: [22, 101, 52], border: [134, 239, 172], dot: [22, 163, 74] },   // 50 / Open Market -> Green
  { fill: [252, 231, 243], text: [157, 23, 77], border: [249, 168, 212], dot: [219, 39, 119] },  // 60 -> Pink
  { fill: [224, 231, 255], text: [55, 48, 163], border: [165, 180, 252], dot: [79, 70, 229] },   // 70 -> Indigo
  { fill: [254, 249, 195], text: [133, 77, 14], border: [253, 224, 71], dot: [202, 138, 4] },    // 80 -> Gold
];

function entryToStyle(
  code: string,
  shortCode: string,
  displayLabel: string,
  entry: PaletteEntry
): DistinctBadgeStyle {
  return {
    code,
    shortCode,
    displayLabel,
    bgCss: toRgbCss(entry.fill[0], entry.fill[1], entry.fill[2]),
    textCss: toRgbCss(entry.text[0], entry.text[1], entry.text[2]),
    borderCss: toRgbCss(entry.border[0], entry.border[1], entry.border[2]),
    dotCss: toRgbCss(entry.dot[0], entry.dot[1], entry.dot[2]),
    rgbFill: entry.fill,
    rgbText: entry.text,
    rgbBorder: entry.border,
  };
}

function stableStringHash(input: string): number {
  let h = 2166136261;
  for (let i = 0; i < input.length; i++) {
    h ^= input.charCodeAt(i);
    h = Math.imul(h, 16777619);
  }
  return h >>> 0;
}

export function normalizeBadgePlantCode(raw?: string): string {
  return String(raw ?? '')
    .trim()
    .replace(/^(?:P:|P\d+[:·]\s*)/i, '')
    .trim()
    .toUpperCase();
}

export function splitRowPlantCodes(raw?: string): string[] {
  if (!raw) return [];
  const parts = String(raw)
    .split(/[/,;]+/)
    .map((s) => normalizeBadgePlantCode(s))
    .filter(Boolean);
  return Array.from(new Set(parts));
}

export function normalizeDistChannelCode(raw?: string): string {
  return String(raw ?? '').trim().toUpperCase();
}

function preferredDistChannelSlot(code: string): number {
  const c = code.trim().toUpperCase();
  if (!c) return 0;
  if (c === '10' || c === 'STD' || c === 'STANDARD') return 0;
  if (c === '20' || c === 'INST' || c === 'INSTITUTIONAL') return 1;
  if (c === '30' || c === 'DEPOT' || c === 'EXPORT') return 2;
  if (c === '40' || c === 'POS') return 3;
  if (c === '50' || c === 'OM' || c === 'OPEN MARKET' || c === 'OPEN_MARKET') return 4;
  if (c === '60' || c === 'SELF' || c === 'SELF PICKUP' || c === 'SELF_PICKUP') return 5;
  if (c === '70') return 6;
  if (c === '80') return 7;
  return stableStringHash(c) % DIST_CH_BADGE_PALETTE.length;
}

export function getDistributionChannelStyle(rawDistCh?: string): DistinctBadgeStyle | null {
  const code = normalizeDistChannelCode(rawDistCh);
  if (!code) return null;
  const idx = preferredDistChannelSlot(code);
  const entry = DIST_CH_BADGE_PALETTE[idx];
  const shortCode = code.length <= 4 ? code : code.slice(0, 4);
  return entryToStyle(code, shortCode, code, entry);
}

export function getPlantCodeStyle(rawPlant?: string, explicitIndex?: number): DistinctBadgeStyle | null {
  const code = normalizeBadgePlantCode(rawPlant);
  if (!code) return null;
  const slot =
    typeof explicitIndex === 'number' && explicitIndex >= 0
      ? explicitIndex % PLANT_BADGE_PALETTE.length
      : stableStringHash(code) % PLANT_BADGE_PALETTE.length;
  const shortCode =
    typeof explicitIndex === 'number' && explicitIndex >= 0
      ? `P${explicitIndex + 1}`
      : `P${(stableStringHash(code) % 9) + 1}`;
  return entryToStyle(code, shortCode, `${shortCode}·${code}`, PLANT_BADGE_PALETTE[slot]);
}

export function buildDemandPlantStyleMap(
  rows: Array<{
    plantCode?: string;
    plantCodes?: Record<string, string>;
    quantities?: Record<string, number>;
  }>
): Map<string, DistinctBadgeStyle> {
  const plants: string[] = [];
  const seen = new Set<string>();
  const addPlant = (raw?: string) => {
    for (const p of splitRowPlantCodes(raw)) {
      if (p && !seen.has(p)) {
        seen.add(p);
        plants.push(p);
      }
    }
  };

  for (const r of rows) {
    if (r.plantCodes) {
      for (const [k, rawP] of Object.entries(r.plantCodes)) {
        const qty = r.quantities ? Number(r.quantities[k]) || 0 : 1;
        if (qty > 0) addPlant(rawP);
      }
    }
    addPlant(r.plantCode);
  }

  // Deterministic order by plant code so P1/P2 stay consistent across reorders in a demand
  const sorted = [...plants].sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));
  const map = new Map<string, DistinctBadgeStyle>();
  sorted.forEach((plantCode, idx) => {
    const shortCode = `P${idx + 1}`;
    const paletteEntry = PLANT_BADGE_PALETTE[idx % PLANT_BADGE_PALETTE.length];
    map.set(
      plantCode,
      entryToStyle(plantCode, shortCode, `${shortCode}·${plantCode}`, paletteEntry)
    );
  });
  return map;
}

export function buildDemandDistChannelStyleMap(
  rows: Array<{ distributionChannel?: string }>
): Map<string, DistinctBadgeStyle> {
  const dists: string[] = [];
  const seen = new Set<string>();
  for (const r of rows) {
    const code = normalizeDistChannelCode(r.distributionChannel);
    if (code && !seen.has(code)) {
      seen.add(code);
      dists.push(code);
    }
  }
  const map = new Map<string, DistinctBadgeStyle>();
  const usedSlots = new Set<number>();
  dists.forEach((code) => {
    let slot = preferredDistChannelSlot(code);
    let guard = 0;
    while (usedSlots.has(slot) && guard < DIST_CH_BADGE_PALETTE.length) {
      slot = (slot + 1) % DIST_CH_BADGE_PALETTE.length;
      guard += 1;
    }
    usedSlots.add(slot);
    const shortCode = code.length <= 4 ? code : code.slice(0, 4);
    map.set(code, entryToStyle(code, shortCode, code, DIST_CH_BADGE_PALETTE[slot]));
  });
  return map;
}

