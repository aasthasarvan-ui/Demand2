export const DEMAND_PRINT_SETTINGS_STORAGE_KEY = 'gaadi_demand_print_settings_v1';
export const DEMAND_PRINT_SETTINGS_EVENT = 'gd-demand-print-settings-changed';

export type DemandFontFamily = 'sans' | 'arial' | 'mono' | 'serif' | 'condensed';

export const DEMAND_FONT_FAMILY_OPTIONS: Array<{
  id: DemandFontFamily;
  label: string;
  pdfFont: 'helvetica' | 'courier' | 'times';
}> = [
  { id: 'sans', label: 'DM Sans (Default)', pdfFont: 'helvetica' },
  { id: 'arial', label: 'Arial / Clean Print', pdfFont: 'helvetica' },
  { id: 'mono', label: 'Monospace Ledger', pdfFont: 'courier' },
  { id: 'serif', label: 'Times Serif (Formal)', pdfFont: 'times' },
  { id: 'condensed', label: 'Condensed Compact', pdfFont: 'helvetica' },
];

export interface DemandPrintSettings {
  pageFitMode: 'full' | 'half_page' | 'custom_scale';
  customScalePct: number;
  showHalfPageCutLine: boolean;
  orientation: 'landscape' | 'portrait';
  marginPreset: 'narrow' | 'normal' | 'wide';
  fontFamily: DemandFontFamily;
  fontSizePt: number;
  rowPaddingPx: number;
  partyColWidthPx: number;
  skuColWidthPx: number;
  showVehCol: boolean;
  showRouteCol: boolean;
  showAgCol: boolean;
  showDrCol: boolean;
  showSoCol: boolean;
  showSoDateCol: boolean;
  showDistChCol: boolean;
  showPlantCode: boolean;
  showLineItemNo: boolean;
  showRemarkCol: boolean;
  boldDataNumbers: boolean;
  bwHighContrast: boolean;
}

export const DEFAULT_DEMAND_PRINT_SETTINGS: DemandPrintSettings = {
  pageFitMode: 'full',
  customScalePct: 85,
  showHalfPageCutLine: true,
  orientation: 'landscape',
  marginPreset: 'narrow',
  fontFamily: 'sans',
  fontSizePt: 9.8,
  rowPaddingPx: 5,
  partyColWidthPx: 155,
  skuColWidthPx: 64,
  showVehCol: true,
  showRouteCol: true,
  showAgCol: true,
  showDrCol: true,
  showSoCol: true,
  showSoDateCol: true,
  showDistChCol: true,
  showPlantCode: true,
  showLineItemNo: true,
  showRemarkCol: true,
  boldDataNumbers: true,
  bwHighContrast: true,
};

export function clampPrintNum(
  val: unknown,
  min: number,
  max: number,
  fallback: number
): number {
  const n = Number(val);
  if (!Number.isFinite(n)) return fallback;
  return Math.max(min, Math.min(max, n));
}

export function normalizeDemandFontFamily(val: unknown): DemandFontFamily {
  if (
    val === 'arial' ||
    val === 'mono' ||
    val === 'serif' ||
    val === 'condensed' ||
    val === 'sans'
  ) {
    return val;
  }
  return 'sans';
}

export function loadDemandPrintSettings(): DemandPrintSettings {
  if (typeof window === 'undefined') return DEFAULT_DEMAND_PRINT_SETTINGS;
  try {
    const raw = window.localStorage.getItem(DEMAND_PRINT_SETTINGS_STORAGE_KEY);
    if (!raw) return DEFAULT_DEMAND_PRINT_SETTINGS;
    const parsed = JSON.parse(raw) as Partial<DemandPrintSettings> & {
      fitToOnePage?: boolean;
      fontSizePreset?: 'compact' | 'normal' | 'large';
      hideVehRouteCols?: boolean;
    };
    const migratedFitMode: DemandPrintSettings['pageFitMode'] =
      parsed.pageFitMode === 'half_page' ||
      parsed.pageFitMode === 'custom_scale' ||
      parsed.pageFitMode === 'full'
        ? parsed.pageFitMode
        : parsed.fitToOnePage === false
        ? 'custom_scale'
        : 'full';
    const migratedFontPt =
      typeof parsed.fontSizePt === 'number'
        ? clampPrintNum(parsed.fontSizePt, 7, 13, 9.8)
        : parsed.fontSizePreset === 'compact'
        ? 8.4
        : parsed.fontSizePreset === 'large'
        ? 11
        : 9.8;
    const migratedPadY =
      typeof parsed.rowPaddingPx === 'number'
        ? Math.round(clampPrintNum(parsed.rowPaddingPx, 1, 14, 5))
        : parsed.fontSizePreset === 'compact'
        ? 2
        : parsed.fontSizePreset === 'large'
        ? 7
        : 5;
    const hideLegacy = Boolean(parsed.hideVehRouteCols);
    return {
      pageFitMode: migratedFitMode,
      customScalePct: Math.round(clampPrintNum(parsed.customScalePct, 35, 120, 85)),
      showHalfPageCutLine:
        typeof parsed.showHalfPageCutLine === 'boolean' ? parsed.showHalfPageCutLine : true,
      orientation: parsed.orientation === 'portrait' ? 'portrait' : 'landscape',
      marginPreset:
        parsed.marginPreset === 'wide' || parsed.marginPreset === 'normal'
          ? parsed.marginPreset
          : 'narrow',
      fontFamily: normalizeDemandFontFamily(parsed.fontFamily),
      fontSizePt: migratedFontPt,
      rowPaddingPx: migratedPadY,
      partyColWidthPx: Math.round(clampPrintNum(parsed.partyColWidthPx, 100, 280, 155)),
      skuColWidthPx: Math.round(clampPrintNum(parsed.skuColWidthPx, 36, 90, 64)),
      showVehCol: typeof parsed.showVehCol === 'boolean' ? parsed.showVehCol : !hideLegacy,
      showRouteCol: typeof parsed.showRouteCol === 'boolean' ? parsed.showRouteCol : !hideLegacy,
      showAgCol: typeof parsed.showAgCol === 'boolean' ? parsed.showAgCol : true,
      showDrCol: typeof parsed.showDrCol === 'boolean' ? parsed.showDrCol : true,
      showSoCol: typeof parsed.showSoCol === 'boolean' ? parsed.showSoCol : true,
      showSoDateCol: typeof parsed.showSoDateCol === 'boolean' ? parsed.showSoDateCol : true,
      showDistChCol: typeof parsed.showDistChCol === 'boolean' ? parsed.showDistChCol : true,
      showPlantCode: typeof parsed.showPlantCode === 'boolean' ? parsed.showPlantCode : true,
      showLineItemNo: typeof parsed.showLineItemNo === 'boolean' ? parsed.showLineItemNo : true,
      showRemarkCol: typeof parsed.showRemarkCol === 'boolean' ? parsed.showRemarkCol : true,
      boldDataNumbers:
        typeof parsed.boldDataNumbers === 'boolean' ? parsed.boldDataNumbers : true,
      bwHighContrast:
        typeof parsed.bwHighContrast === 'boolean' ? parsed.bwHighContrast : true,
    };
  } catch {
    return DEFAULT_DEMAND_PRINT_SETTINGS;
  }
}

export function buildDemandHideClassNames(settings: DemandPrintSettings): string {
  const fontClass = `gd-demand-font-${normalizeDemandFontFamily(settings.fontFamily)}`;
  return [
    fontClass,
    !settings.showVehCol ? 'gd-hide-veh' : '',
    !settings.showRouteCol ? 'gd-hide-route' : '',
    !settings.showAgCol ? 'gd-hide-ag' : '',
    !settings.showDrCol ? 'gd-hide-dr' : '',
    !settings.showSoCol ? 'gd-hide-so' : '',
    !settings.showSoDateCol ? 'gd-hide-so-date' : '',
    !settings.showDistChCol ? 'gd-hide-dist-ch' : '',
    !settings.showPlantCode ? 'gd-hide-plant' : '',
    !settings.showLineItemNo ? 'gd-hide-line-item' : '',
    !settings.showRemarkCol ? 'gd-hide-remark' : '',
    settings.boldDataNumbers ? 'gd-print-bold-nums' : '',
    settings.bwHighContrast ? 'gd-print-colour-off' : 'gd-print-colour-on',
  ]
    .filter(Boolean)
    .join(' ');
}
