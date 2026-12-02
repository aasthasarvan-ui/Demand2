export type AppThemeId =
  | 'classic_slate'
  | 'sap_horizon'
  | 'excel_office'
  | 'tally_ledger'
  | 'midnight_dark'
  | 'graphite_dark';

export type TableDensityMode = 'comfortable' | 'compact';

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
};

const VALID_THEME_IDS = new Set<AppThemeId>(APP_THEMES.map((t) => t.id));

export function isValidThemeId(val: unknown): val is AppThemeId {
  return typeof val === 'string' && VALID_THEME_IDS.has(val as AppThemeId);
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

export function applyThemeToDocument(themeId: AppThemeId, density: TableDensityMode): void {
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
}
