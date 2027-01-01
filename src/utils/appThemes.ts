export type AppThemeId =
  | 'classic_slate'
  | 'sap_horizon'
  | 'excel_office'
  | 'tally_ledger'
  | 'apple_aqua'
  | 'coloros_aqua'
  | 'crimson_command'
  | 'royal_indigo'
  | 'midnight_dark'
  | 'graphite_dark'
  | 'apple_dark'
  | 'coloros_night';

export type TableDensityMode = 'comfortable' | 'compact';
export type SubWindowSizeMode = 'compact' | 'standard' | 'wide' | 'fullscreen';
export type WorkspaceWidthMode = 'narrow' | 'standard' | 'wide' | 'full';
export type TabBarSizeMode = 'compact' | 'normal' | 'large';
export type TabBarLayoutMode = 'scroll' | 'wrap' | 'hidden';
export type TabBarScopeMode = 'pinned' | 'all';

export interface DisplaySizeSettings {
  uiScalePct: number; // 85 to 115 (100 = Actual Size)
  sidebarWidthPx: number; // 190 to 340 (248 = Actual Size)
  sidebarCollapsed: boolean; // false = Expanded, true = Mini Rail
  subWindowSize: SubWindowSizeMode; // 'standard' = Actual Size
  workspaceWidth: WorkspaceWidthMode; // 'standard' (1600px) = Actual Size
  tabBarSize: TabBarSizeMode; // 'normal' = Actual Size
  tabBarLayout: TabBarLayoutMode; // 'scroll' = 1-row, 'wrap' = multi-row, 'hidden' = collapsed
  tabBarScope: TabBarScopeMode; // 'pinned' = Quick-Pin tabs, 'all' = All Workbook tabs
  tabBarHeightPx: number; // 28 to 64 (36 = Actual Size)
  tabButtonFontPx: number; // 10 to 16 (12 = Actual Size)
  tabButtonPadX: number; // 4 to 22 (8 = Actual Size)
  sidebarTabFontPx: number; // 10 to 16 (12 = Actual Size)
  sidebarTabPadX: number; // 6 to 18 (10 = Actual Size)
  sidebarTabPadY: number; // 3 to 14 (7 = Actual Size)
  subTabFontPx: number; // 10 to 16 (12 = Actual Size)
  subTabPadX: number; // 6 to 24 (12 = Actual Size)
  subTabPadY: number; // 3 to 14 (6 = Actual Size)
  actionBtnFontPx: number; // 10 to 15 (12 = Actual Size)
  actionBtnPadX: number; // 4 to 18 (8 = Actual Size)
  actionBtnPadY: number; // 2 to 10 (6 = Actual Size)
  kpiLabelFontPx: number; // 9 to 15 (12 = Actual Size)
  kpiValueFontPx: number; // 14 to 34 (24 = Actual Size)
  kpiCardPadPx: number; // 6 to 24 (16 = Actual Size)
  uiBtnFontPx: number; // 10 to 16 (12 = Actual Size)
  uiBtnPadX: number; // 4 to 20 (12 = Actual Size)
  uiBtnPadY: number; // 2 to 12 (6 = Actual Size)
  chipFontPx: number; // 9 to 15 (11 = Actual Size)
  chipPadX: number; // 4 to 16 (8 = Actual Size)
  chipPadY: number; // 1 to 10 (3 = Actual Size)
  inputFontPx: number; // 11 to 17 (14 = Actual Size)
  inputPadY: number; // 4 to 14 (10 = Actual Size)
  cardPadPx: number; // 8 to 32 (24 = Actual Size)
  tableFontPx: number; // 9 to 16 (12 = Actual Size)
  tableCellPadY: number; // 2 to 12 (5 = Actual Size)
  hideAllKbdBadges: boolean; // false = Show shortcut badges, true = Hide all <kbd> badges
  showKpiStrip: boolean; // true = Show top 4 KPI cards
  showQueueStrips: boolean; // true = Show Carry-Forward & Gate Queue strips
  showOptimizerStrips: boolean; // true = Show Target Truck, Split Optimizer, Merger & Top-up chips
  showVariantFgTable: boolean; // true = Show Variant-Wise Demand vs Live FG table
  tabOrder: string[]; // Custom ordered SheetTabId list
  hiddenTabs: string[]; // Hidden SheetTabIds
  headerCompact: boolean; // false = Normal top bar, true = Compact top bar
}

export const ACTUAL_NATIVE_DISPLAY_SIZE: DisplaySizeSettings = {
  uiScalePct: 100,
  sidebarWidthPx: 248,
  sidebarCollapsed: false,
  subWindowSize: 'standard',
  workspaceWidth: 'standard',
  tabBarSize: 'normal',
  tabBarLayout: 'scroll',
  tabBarScope: 'all',
  tabBarHeightPx: 36,
  tabButtonFontPx: 12,
  tabButtonPadX: 8,
  sidebarTabFontPx: 12,
  sidebarTabPadX: 10,
  sidebarTabPadY: 7,
  subTabFontPx: 12,
  subTabPadX: 12,
  subTabPadY: 6,
  actionBtnFontPx: 12,
  actionBtnPadX: 8,
  actionBtnPadY: 6,
  kpiLabelFontPx: 12,
  kpiValueFontPx: 24,
  kpiCardPadPx: 16,
  uiBtnFontPx: 12,
  uiBtnPadX: 12,
  uiBtnPadY: 6,
  chipFontPx: 11,
  chipPadX: 8,
  chipPadY: 3,
  inputFontPx: 14,
  inputPadY: 10,
  cardPadPx: 24,
  tableFontPx: 12,
  tableCellPadY: 5,
  hideAllKbdBadges: false,
  showKpiStrip: true,
  showQueueStrips: true,
  showOptimizerStrips: true,
  showVariantFgTable: true,
  tabOrder: [],
  hiddenTabs: [],
  headerCompact: false,
};

export const LAPTOP_COMFORT_DISPLAY_SIZE: DisplaySizeSettings = {
  uiScalePct: 100,
  sidebarWidthPx: 216,
  sidebarCollapsed: false,
  subWindowSize: 'wide',
  workspaceWidth: 'full',
  tabBarSize: 'normal',
  tabBarLayout: 'scroll',
  tabBarScope: 'all',
  tabBarHeightPx: 34,
  tabButtonFontPx: 11.5,
  tabButtonPadX: 8,
  sidebarTabFontPx: 12,
  sidebarTabPadX: 9,
  sidebarTabPadY: 6,
  subTabFontPx: 12,
  subTabPadX: 11,
  subTabPadY: 6,
  actionBtnFontPx: 11.5,
  actionBtnPadX: 8,
  actionBtnPadY: 5,
  kpiLabelFontPx: 11,
  kpiValueFontPx: 20,
  kpiCardPadPx: 12,
  uiBtnFontPx: 12,
  uiBtnPadX: 11,
  uiBtnPadY: 6,
  chipFontPx: 11,
  chipPadX: 8,
  chipPadY: 4,
  inputFontPx: 13,
  inputPadY: 7,
  cardPadPx: 16,
  tableFontPx: 12,
  tableCellPadY: 6,
  hideAllKbdBadges: false,
  showKpiStrip: true,
  showQueueStrips: true,
  showOptimizerStrips: true,
  showVariantFgTable: true,
  tabOrder: [],
  hiddenTabs: [],
  headerCompact: true,
};

export interface AppThemeDefinition {
  id: AppThemeId;
  name: string;
  softwareStyle: string;
  description: string;
  isDark: boolean;
  swatches: {
    sidebar: string;
    canvas: string;
    surface: string;
    accent: string;
    border: string;
    text: string;
  };
}

export const APP_THEMES: AppThemeDefinition[] = [
  {
    id: 'classic_slate',
    name: 'Classic Slate & Navy',
    softwareStyle: 'Original Dispatch Theme',
    description: 'Standard crisp slate workspace with deep navy sidebar and cobalt blue actions.',
    isDark: false,
    swatches: {
      sidebar: '#0f172a',
      canvas: '#f8fafc',
      surface: '#ffffff',
      accent: '#1d4ed8',
      border: '#e2e8f0',
      text: '#0f172a',
    },
  },
  {
    id: 'sap_horizon',
    name: 'SAP Horizon Steel',
    softwareStyle: 'Enterprise ERP Look',
    description: 'Clean SAP-inspired Fiori steel chrome, cool neutral panels, and crisp action blue.',
    isDark: false,
    swatches: {
      sidebar: '#1d2d3e',
      canvas: '#eff2f5',
      surface: '#ffffff',
      accent: '#0064d9',
      border: '#d3dce6',
      text: '#131e29',
    },
  },
  {
    id: 'excel_office',
    name: 'Excel Office Green',
    softwareStyle: 'Spreadsheet Ribbon Look',
    description: 'Familiar Microsoft Excel-style forest green navigation, grid borders, and crisp cells.',
    isDark: false,
    swatches: {
      sidebar: '#14452b',
      canvas: '#f2f4f3',
      surface: '#ffffff',
      accent: '#217346',
      border: '#d1d5db',
      text: '#111827',
    },
  },
  {
    id: 'tally_ledger',
    name: 'Tally Ledger Classic',
    softwareStyle: 'Accounting Register Look',
    description: 'Soft eye-comfort sage & warm ledger paper surfaces tailored for long billing shifts.',
    isDark: false,
    swatches: {
      sidebar: '#0b3d34',
      canvas: '#f1f5ee',
      surface: '#fffef8',
      accent: '#0f766e',
      border: '#d5ddd0',
      text: '#14261f',
    },
  },
  {
    id: 'midnight_dark',
    name: 'Midnight Console Dark',
    softwareStyle: 'Night Dispatch Console',
    description: 'High-contrast dark navy workspace for low-glare evening dispatch & weighbridge desks.',
    isDark: true,
    swatches: {
      sidebar: '#070b14',
      canvas: '#0b1120',
      surface: '#111827',
      accent: '#0284c7',
      border: '#243044',
      text: '#e2e8f0',
    },
  },
  {
    id: 'graphite_dark',
    name: 'Graphite Industrial Dark',
    softwareStyle: 'Charcoal Terminal Look',
    description: 'Neutral matte charcoal UI with warm industrial amber highlights and crisp monospace focus.',
    isDark: true,
    swatches: {
      sidebar: '#111215',
      canvas: '#16181d',
      surface: '#1e2128',
      accent: '#d97706',
      border: '#2e333d',
      text: '#f1f5f9',
    },
  },
  {
    id: 'apple_aqua',
    name: 'Apple macOS Sequoia',
    softwareStyle: 'Apple Glass Light',
    description: 'Clean Apple-inspired frosted canvas, brushed dark dock sidebar, and crisp SF Cobalt Blue controls.',
    isDark: false,
    swatches: {
      sidebar: '#1b1d24',
      canvas: '#f3f6fb',
      surface: '#ffffff',
      accent: '#007aff',
      border: '#d8e0ec',
      text: '#111827',
    },
  },
  {
    id: 'apple_dark',
    name: 'Apple Midnight Glass',
    softwareStyle: 'Apple Dark Edition',
    description: 'Deep obsidian macOS dark theme with translucent slate panes and glowing Apple Blue actions.',
    isDark: true,
    swatches: {
      sidebar: '#0c0e14',
      canvas: '#090b10',
      surface: '#141821',
      accent: '#0a84ff',
      border: '#272d3d',
      text: '#f8fafc',
    },
  },
  {
    id: 'coloros_aqua',
    name: 'ColorOS Aquamorphic',
    softwareStyle: 'ColorOS Day Edition',
    description: 'Fluid aqua-mint breeze surfaces, deep oceanic sidebar, and vibrant emerald-teal Aquamorphic pills.',
    isDark: false,
    swatches: {
      sidebar: '#0a2b36',
      canvas: '#eef7f7',
      surface: '#ffffff',
      accent: '#00a884',
      border: '#cde4e2',
      text: '#0f252b',
    },
  },
  {
    id: 'coloros_night',
    name: 'ColorOS Cosmos Night',
    softwareStyle: 'ColorOS Dark Edition',
    description: 'Dark oceanic cosmos canvas with neon aqua-mint accents and smooth Aquamorphic cards.',
    isDark: true,
    swatches: {
      sidebar: '#06131a',
      canvas: '#09161e',
      surface: '#10222d',
      accent: '#14d4b0',
      border: '#1f3b4a',
      text: '#ecfeff',
    },
  },
  {
    id: 'crimson_command',
    name: 'Crimson Command',
    softwareStyle: 'High-Focus Dispatch',
    description: 'Warm porcelain workspace paired with deep burgundy navigation and bold crimson primary buttons.',
    isDark: false,
    swatches: {
      sidebar: '#3b0f1b',
      canvas: '#fbf8f8',
      surface: '#ffffff',
      accent: '#be123c',
      border: '#ebd8dc',
      text: '#221015',
    },
  },
  {
    id: 'royal_indigo',
    name: 'Royal Indigo Studio',
    softwareStyle: 'Modern SaaS Studio',
    description: 'Crisp studio lavender-tinted canvas, deep indigo sidebar, and vivid violet-indigo controls.',
    isDark: false,
    swatches: {
      sidebar: '#1e1b4b',
      canvas: '#f4f5fc',
      surface: '#ffffff',
      accent: '#4f46e5',
      border: '#dadcf0',
      text: '#16143a',
    },
  },
];

export const THEME_STORAGE_KEYS = {
  activeTheme: 'gaadidispatch_v18_active_theme',
  defaultTheme: 'gaadidispatch_v18_default_theme',
  tableDensity: 'gaadidispatch_v18_table_density',
  displaySize: 'gaadidispatch_v20_display_size',
  defaultDisplaySize: 'gaadidispatch_v20_default_display_size',
  themeSchedule: 'gaadidispatch_v21_theme_schedule',
};

export interface ThemeScheduleSettings {
  enabled: boolean;
  dayThemeId: AppThemeId;
  nightThemeId: AppThemeId;
  dayStartHour: number; // 0-23 (e.g. 7 = 07:00 AM)
  nightStartHour: number; // 0-23 (e.g. 19 = 07:00 PM)
}

export const DEFAULT_THEME_SCHEDULE: ThemeScheduleSettings = {
  enabled: false,
  dayThemeId: 'classic_slate',
  nightThemeId: 'midnight_dark',
  dayStartHour: 7,
  nightStartHour: 19,
};

const VALID_THEME_IDS = new Set<AppThemeId>(APP_THEMES.map((t) => t.id));

export function isValidThemeId(val: unknown): val is AppThemeId {
  return typeof val === 'string' && VALID_THEME_IDS.has(val as AppThemeId);
}

export function normalizeThemeSchedule(
  raw: Partial<ThemeScheduleSettings> | null | undefined
): ThemeScheduleSettings {
  const dayH = Number(raw?.dayStartHour);
  const nightH = Number(raw?.nightStartHour);
  return {
    enabled: Boolean(raw?.enabled),
    dayThemeId: isValidThemeId(raw?.dayThemeId)
      ? raw.dayThemeId
      : DEFAULT_THEME_SCHEDULE.dayThemeId,
    nightThemeId: isValidThemeId(raw?.nightThemeId)
      ? raw.nightThemeId
      : DEFAULT_THEME_SCHEDULE.nightThemeId,
    dayStartHour: Number.isFinite(dayH) ? Math.min(23, Math.max(0, Math.round(dayH))) : 7,
    nightStartHour: Number.isFinite(nightH) ? Math.min(23, Math.max(0, Math.round(nightH))) : 19,
  };
}

export function loadThemeSchedule(): ThemeScheduleSettings {
  try {
    const raw = localStorage.getItem(THEME_STORAGE_KEYS.themeSchedule);
    if (raw) {
      return normalizeThemeSchedule(JSON.parse(raw));
    }
  } catch {
    // ignore storage errors
  }
  return { ...DEFAULT_THEME_SCHEDULE };
}

export function saveThemeSchedule(schedule: ThemeScheduleSettings): void {
  try {
    localStorage.setItem(
      THEME_STORAGE_KEYS.themeSchedule,
      JSON.stringify(normalizeThemeSchedule(schedule))
    );
  } catch {
    // ignore storage errors
  }
}

export function resolveScheduledThemeId(
  schedule: ThemeScheduleSettings,
  now: Date = new Date()
): AppThemeId {
  const hour = now.getHours();
  const { dayStartHour, nightStartHour, dayThemeId, nightThemeId } = schedule;
  let isDay = true;
  if (dayStartHour < nightStartHour) {
    isDay = hour >= dayStartHour && hour < nightStartHour;
  } else if (dayStartHour > nightStartHour) {
    isDay = hour >= dayStartHour || hour < nightStartHour;
  }
  return isDay ? dayThemeId : nightThemeId;
}

export function normalizeDisplaySizeSettings(raw: Partial<DisplaySizeSettings> | null | undefined): DisplaySizeSettings {
  const clamp = (val: unknown, min: number, max: number, fallback: number): number => {
    const n = Number(val);
    return Number.isFinite(n) ? Math.min(max, Math.max(min, Math.round(n))) : fallback;
  };
  const subWin = raw?.subWindowSize;
  const wsWidth = raw?.workspaceWidth;
  const tabSize = raw?.tabBarSize;
  const tabLayout = raw?.tabBarLayout;
  const tabScope = raw?.tabBarScope;
  const cleanTabOrder = Array.isArray(raw?.tabOrder)
    ? Array.from(new Set(raw.tabOrder.map((t) => String(t || '').trim()).filter(Boolean)))
    : [];
  const cleanHiddenTabs = Array.isArray(raw?.hiddenTabs)
    ? Array.from(new Set(raw.hiddenTabs.map((t) => String(t || '').trim()).filter(Boolean)))
    : [];
  const legacyTabFont = clamp(raw?.tabButtonFontPx, 10, 16, 12);
  const legacyTabPadX = clamp(raw?.tabButtonPadX, 4, 22, 8);
  return {
    uiScalePct: clamp(raw?.uiScalePct, 85, 115, 100),
    sidebarWidthPx: clamp(raw?.sidebarWidthPx, 190, 340, 248),
    sidebarCollapsed: Boolean(raw?.sidebarCollapsed),
    subWindowSize:
      subWin === 'compact' || subWin === 'standard' || subWin === 'wide' || subWin === 'fullscreen'
        ? subWin
        : 'standard',
    workspaceWidth:
      wsWidth === 'narrow' || wsWidth === 'standard' || wsWidth === 'wide' || wsWidth === 'full'
        ? wsWidth
        : 'standard',
    tabBarSize:
      tabSize === 'compact' || tabSize === 'normal' || tabSize === 'large' ? tabSize : 'normal',
    tabBarLayout:
      tabLayout === 'scroll' || tabLayout === 'wrap' || tabLayout === 'hidden'
        ? tabLayout
        : 'scroll',
    tabBarScope: tabScope === 'pinned' || tabScope === 'all' ? tabScope : 'all',
    tabBarHeightPx: clamp(raw?.tabBarHeightPx, 28, 64, 36),
    tabButtonFontPx: legacyTabFont,
    tabButtonPadX: legacyTabPadX,
    sidebarTabFontPx: clamp(raw?.sidebarTabFontPx, 10, 16, legacyTabFont),
    sidebarTabPadX: clamp(raw?.sidebarTabPadX, 6, 18, 10),
    sidebarTabPadY: clamp(raw?.sidebarTabPadY, 3, 14, 7),
    subTabFontPx: clamp(raw?.subTabFontPx, 10, 16, legacyTabFont),
    subTabPadX: clamp(raw?.subTabPadX, 6, 24, 12),
    subTabPadY: clamp(raw?.subTabPadY, 3, 14, 6),
    actionBtnFontPx: clamp(raw?.actionBtnFontPx, 10, 15, 12),
    actionBtnPadX: clamp(raw?.actionBtnPadX, 4, 18, 8),
    actionBtnPadY: clamp(raw?.actionBtnPadY, 2, 10, 6),
    kpiLabelFontPx: clamp(raw?.kpiLabelFontPx, 9, 15, 12),
    kpiValueFontPx: clamp(raw?.kpiValueFontPx, 14, 34, 24),
    kpiCardPadPx: clamp(raw?.kpiCardPadPx, 6, 24, 16),
    uiBtnFontPx: clamp(raw?.uiBtnFontPx, 10, 16, 12),
    uiBtnPadX: clamp(raw?.uiBtnPadX, 4, 20, 12),
    uiBtnPadY: clamp(raw?.uiBtnPadY, 2, 12, 6),
    chipFontPx: clamp(raw?.chipFontPx, 9, 15, 11),
    chipPadX: clamp(raw?.chipPadX, 4, 16, 8),
    chipPadY: clamp(raw?.chipPadY, 1, 10, 3),
    inputFontPx: clamp(raw?.inputFontPx, 11, 17, 14),
    inputPadY: clamp(raw?.inputPadY, 4, 14, 10),
    cardPadPx: clamp(raw?.cardPadPx, 8, 32, 24),
    tableFontPx: clamp(raw?.tableFontPx, 9, 16, 12),
    tableCellPadY: clamp(raw?.tableCellPadY, 2, 12, 5),
    hideAllKbdBadges: Boolean(raw?.hideAllKbdBadges),
    showKpiStrip: raw?.showKpiStrip !== false,
    showQueueStrips: raw?.showQueueStrips !== false,
    showOptimizerStrips: raw?.showOptimizerStrips !== false,
    showVariantFgTable: raw?.showVariantFgTable !== false,
    tabOrder: cleanTabOrder,
    hiddenTabs: cleanHiddenTabs,
    headerCompact: Boolean(raw?.headerCompact),
  };
}

export function isDisplaySizeEqual(a: DisplaySizeSettings, b: DisplaySizeSettings): boolean {
  const na = normalizeDisplaySizeSettings(a);
  const nb = normalizeDisplaySizeSettings(b);
  return (
    na.uiScalePct === nb.uiScalePct &&
    na.sidebarWidthPx === nb.sidebarWidthPx &&
    na.sidebarCollapsed === nb.sidebarCollapsed &&
    na.subWindowSize === nb.subWindowSize &&
    na.workspaceWidth === nb.workspaceWidth &&
    na.tabBarSize === nb.tabBarSize &&
    na.tabBarLayout === nb.tabBarLayout &&
    na.tabBarScope === nb.tabBarScope &&
    na.tabBarHeightPx === nb.tabBarHeightPx &&
    na.tabButtonFontPx === nb.tabButtonFontPx &&
    na.tabButtonPadX === nb.tabButtonPadX &&
    na.sidebarTabFontPx === nb.sidebarTabFontPx &&
    na.sidebarTabPadX === nb.sidebarTabPadX &&
    na.sidebarTabPadY === nb.sidebarTabPadY &&
    na.subTabFontPx === nb.subTabFontPx &&
    na.subTabPadX === nb.subTabPadX &&
    na.subTabPadY === nb.subTabPadY &&
    na.actionBtnFontPx === nb.actionBtnFontPx &&
    na.actionBtnPadX === nb.actionBtnPadX &&
    na.actionBtnPadY === nb.actionBtnPadY &&
    na.kpiLabelFontPx === nb.kpiLabelFontPx &&
    na.kpiValueFontPx === nb.kpiValueFontPx &&
    na.kpiCardPadPx === nb.kpiCardPadPx &&
    na.uiBtnFontPx === nb.uiBtnFontPx &&
    na.uiBtnPadX === nb.uiBtnPadX &&
    na.uiBtnPadY === nb.uiBtnPadY &&
    na.chipFontPx === nb.chipFontPx &&
    na.chipPadX === nb.chipPadX &&
    na.chipPadY === nb.chipPadY &&
    na.inputFontPx === nb.inputFontPx &&
    na.inputPadY === nb.inputPadY &&
    na.cardPadPx === nb.cardPadPx &&
    na.tableFontPx === nb.tableFontPx &&
    na.tableCellPadY === nb.tableCellPadY &&
    na.hideAllKbdBadges === nb.hideAllKbdBadges &&
    na.showKpiStrip === nb.showKpiStrip &&
    na.showQueueStrips === nb.showQueueStrips &&
    na.showOptimizerStrips === nb.showOptimizerStrips &&
    na.showVariantFgTable === nb.showVariantFgTable &&
    na.headerCompact === nb.headerCompact &&
    JSON.stringify(na.tabOrder) === JSON.stringify(nb.tabOrder) &&
    JSON.stringify(na.hiddenTabs) === JSON.stringify(nb.hiddenTabs)
  );
}

export function getSavedDefaultDisplaySize(): DisplaySizeSettings {
  try {
    const raw = localStorage.getItem(THEME_STORAGE_KEYS.defaultDisplaySize);
    if (raw) {
      return normalizeDisplaySizeSettings(JSON.parse(raw));
    }
  } catch {
    // Ignore storage error
  }
  return { ...ACTUAL_NATIVE_DISPLAY_SIZE };
}

export function getInitialDisplaySize(): DisplaySizeSettings {
  try {
    const raw = localStorage.getItem(THEME_STORAGE_KEYS.displaySize);
    if (raw) {
      return normalizeDisplaySizeSettings(JSON.parse(raw));
    }
  } catch {
    // Ignore storage error
  }
  return getSavedDefaultDisplaySize();
}

export function saveDisplaySize(settings: DisplaySizeSettings): void {
  try {
    localStorage.setItem(
      THEME_STORAGE_KEYS.displaySize,
      JSON.stringify(normalizeDisplaySizeSettings(settings))
    );
  } catch {
    // Ignore storage error
  }
}

export function saveDefaultDisplaySize(settings: DisplaySizeSettings): void {
  try {
    localStorage.setItem(
      THEME_STORAGE_KEYS.defaultDisplaySize,
      JSON.stringify(normalizeDisplaySizeSettings(settings))
    );
  } catch {
    // Ignore storage error
  }
}

export function getSavedDefaultThemeId(): AppThemeId {
  try {
    const raw = localStorage.getItem(THEME_STORAGE_KEYS.defaultTheme);
    if (isValidThemeId(raw)) return raw;
  } catch {
    // Ignore storage error
  }
  return 'classic_slate';
}

export function getInitialActiveThemeId(): AppThemeId {
  try {
    const active = localStorage.getItem(THEME_STORAGE_KEYS.activeTheme);
    if (isValidThemeId(active)) return active;
  } catch {
    // Ignore storage error
  }
  return getSavedDefaultThemeId();
}

export function saveActiveThemeId(id: AppThemeId): void {
  try {
    localStorage.setItem(THEME_STORAGE_KEYS.activeTheme, id);
  } catch {
    // Ignore storage error
  }
}

export function saveDefaultThemeId(id: AppThemeId): void {
  try {
    localStorage.setItem(THEME_STORAGE_KEYS.defaultTheme, id);
  } catch {
    // Ignore storage error
  }
}

export function getInitialTableDensity(): TableDensityMode {
  try {
    const raw = localStorage.getItem(THEME_STORAGE_KEYS.tableDensity);
    if (raw === 'compact' || raw === 'comfortable') return raw;
  } catch {
    // Ignore storage error
  }
  return 'comfortable';
}

export function saveTableDensity(density: TableDensityMode): void {
  try {
    localStorage.setItem(THEME_STORAGE_KEYS.tableDensity, density);
  } catch {
    // Ignore storage error
  }
}

export function getThemeDefinition(id: AppThemeId): AppThemeDefinition {
  return APP_THEMES.find((t) => t.id === id) || APP_THEMES[0];
}

export function applyThemeToDocument(
  themeId: AppThemeId,
  density: TableDensityMode,
  displaySize?: DisplaySizeSettings
): void {
  if (typeof document === 'undefined') return;
  const def = getThemeDefinition(themeId);
  const root = document.documentElement;
  root.setAttribute('data-app-theme', def.id);
  root.setAttribute('data-density', density);
  if (def.isDark) {
    root.classList.add('dark');
  } else {
    root.classList.remove('dark');
  }
  if (displaySize) {
    const norm = normalizeDisplaySizeSettings(displaySize);
    root.style.setProperty('--gd-ui-scale', String(norm.uiScalePct / 100));
    root.setAttribute('data-modal-size', norm.subWindowSize);
    root.setAttribute('data-workspace-width', norm.workspaceWidth);
    root.setAttribute('data-tab-size', norm.tabBarSize);
    root.setAttribute('data-tab-layout', norm.tabBarLayout);
    root.setAttribute('data-header-compact', norm.headerCompact ? '1' : '0');
    root.setAttribute('data-hide-kbd', norm.hideAllKbdBadges ? '1' : '0');
    root.setAttribute(
      'data-custom-table',
      norm.tableFontPx !== 12 ||
        norm.tableCellPadY !== 5 ||
        (norm.uiScalePct !== 100 && density === 'comfortable')
        ? '1'
        : '0'
    );
    root.style.setProperty('--gd-tab-bar-min-h', `${norm.tabBarHeightPx}px`);
    root.style.setProperty('--gd-tab-font-px', `${norm.tabButtonFontPx}px`);
    root.style.setProperty('--gd-tab-px', `${norm.tabButtonPadX}px`);
    const padY = Math.min(10, Math.max(2, Math.round((norm.tabBarHeightPx - norm.tabButtonFontPx - 14) / 2)));
    root.style.setProperty('--gd-tab-py', `${padY}px`);
    root.style.setProperty('--gd-sidebar-tab-font-px', `${norm.sidebarTabFontPx}px`);
    root.style.setProperty('--gd-sidebar-tab-px', `${norm.sidebarTabPadX}px`);
    root.style.setProperty('--gd-sidebar-tab-py', `${norm.sidebarTabPadY}px`);
    root.style.setProperty('--gd-subtab-font-px', `${norm.subTabFontPx}px`);
    root.style.setProperty('--gd-subtab-px', `${norm.subTabPadX}px`);
    root.style.setProperty('--gd-subtab-py', `${norm.subTabPadY}px`);
    root.style.setProperty('--gd-action-font-px', `${norm.actionBtnFontPx}px`);
    root.style.setProperty('--gd-action-px', `${norm.actionBtnPadX}px`);
    root.style.setProperty('--gd-action-py', `${norm.actionBtnPadY}px`);
    root.style.setProperty('--gd-kpi-label-px', `${norm.kpiLabelFontPx}px`);
    root.style.setProperty('--gd-kpi-val-px', `${norm.kpiValueFontPx}px`);
    root.style.setProperty('--gd-kpi-pad-px', `${norm.kpiCardPadPx}px`);
    root.style.setProperty('--gd-uibtn-font-px', `${norm.uiBtnFontPx}px`);
    root.style.setProperty('--gd-uibtn-px', `${norm.uiBtnPadX}px`);
    root.style.setProperty('--gd-uibtn-py', `${norm.uiBtnPadY}px`);
    root.style.setProperty('--gd-chip-font-px', `${norm.chipFontPx}px`);
    root.style.setProperty('--gd-chip-px', `${norm.chipPadX}px`);
    root.style.setProperty('--gd-chip-py', `${norm.chipPadY}px`);
    root.style.setProperty('--gd-input-font-px', `${norm.inputFontPx}px`);
    root.style.setProperty('--gd-input-py', `${norm.inputPadY}px`);
    root.style.setProperty('--gd-card-pad-px', `${norm.cardPadPx}px`);
    root.style.setProperty('--gd-table-font-px', `${norm.tableFontPx}px`);
    root.style.setProperty('--gd-table-py', `${norm.tableCellPadY}px`);
    const maxW =
      norm.workspaceWidth === 'narrow'
        ? '1280px'
        : norm.workspaceWidth === 'wide'
        ? '1880px'
        : norm.workspaceWidth === 'full'
        ? '100%'
        : '1600px';
    root.style.setProperty('--gd-main-max-w', maxW);
    root.style.setProperty(
      '--gd-sidebar-w',
      norm.sidebarCollapsed ? '68px' : `${norm.sidebarWidthPx}px`
    );
  }
}

