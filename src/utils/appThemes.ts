export type AppThemeId =
  | 'classic_slate'
  | 'sap_horizon'
  | 'excel_office'
  | 'tally_ledger'
  | 'midnight_dark'
  | 'graphite_dark';

export type TableDensityMode = 'comfortable' | 'compact';
export type SubWindowSizeMode = 'compact' | 'standard' | 'wide' | 'fullscreen';
export type WorkspaceWidthMode = 'narrow' | 'standard' | 'wide' | 'full';

export interface DisplaySizeSettings {
  uiScalePct: number; // 85 to 115 (100 = Actual Size)
  sidebarWidthPx: number; // 190 to 340 (248 = Actual Size)
  sidebarCollapsed: boolean; // false = Expanded, true = Mini Rail
  subWindowSize: SubWindowSizeMode; // 'standard' = Actual Size
  workspaceWidth: WorkspaceWidthMode; // 'standard' (1600px) = Actual Size
}

export const ACTUAL_NATIVE_DISPLAY_SIZE: DisplaySizeSettings = {
  uiScalePct: 100,
  sidebarWidthPx: 248,
  sidebarCollapsed: false,
  subWindowSize: 'standard',
  workspaceWidth: 'standard',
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
  const scale = Number(raw?.uiScalePct);
  const sbWidth = Number(raw?.sidebarWidthPx);
  const subWin = raw?.subWindowSize;
  const wsWidth = raw?.workspaceWidth;
  return {
    uiScalePct: Number.isFinite(scale) ? Math.min(115, Math.max(85, Math.round(scale))) : 100,
    sidebarWidthPx: Number.isFinite(sbWidth) ? Math.min(340, Math.max(190, Math.round(sbWidth))) : 248,
    sidebarCollapsed: Boolean(raw?.sidebarCollapsed),
    subWindowSize:
      subWin === 'compact' || subWin === 'standard' || subWin === 'wide' || subWin === 'fullscreen'
        ? subWin
        : 'standard',
    workspaceWidth:
      wsWidth === 'narrow' || wsWidth === 'standard' || wsWidth === 'wide' || wsWidth === 'full'
        ? wsWidth
        : 'standard',
  };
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

