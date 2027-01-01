import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  AppWindow,
  Archive,
  ArrowLeft,
  BarChart3,
  Battery,
  BatteryCharging,
  BatteryLow,
  Bell,
  BellOff,
  BookOpen,
  Bot,
  Calculator,
  CheckCircle2,
  ChevronDown,
  ClipboardCheck,
  ClipboardList,
  ClipboardPaste,
  Clock,
  Cloud,
  Code2,
  Command,
  Copy,
  CornerDownRight,
  DatabaseBackup,
  Eye,
  FileCode2,
  FileSpreadsheet,
  FileText,
  Flame,
  Focus,
  FolderSync,
  Grid3X3,
  History,
  KeyRound,
  Laptop,
  Layers,
  Lock,
  Maximize2,
  MessageCircle,
  Minimize2,
  Monitor,
  Minus,
  Package,
  Palette,
  PanelLeft,
  PanelRight,
  Pin,
  PinOff,
  Plus,
  Power,
  Printer,
  QrCode,
  Receipt,
  RefreshCw,
  RotateCcw,
  Save,
  ScanLine,
  Search,
  Settings,
  ShieldAlert,
  ShieldCheck,
  SlidersHorizontal,
  Smartphone,
  Square,
  Stamp,
  Star,
  StickyNote,
  Table2,
  Upload,
  UserCheck,
  Volume2,
  Wifi,
  WifiOff,
  X,
  Zap,
  ZoomIn,
  ZoomOut,
} from 'lucide-react';
import {
  useOsNetworkOnline,
  useOsSystemBattery,
  useOsSystemClock,
} from '../utils/osSystemTelemetry';
import {
  CloudWorkspaceInfo,
  DeskMode,
  PersistedSapBillingRecoSnapshot,
  SheetTabId,
  UndoActionSnapshot,
  UserRolePreset,
} from '../types/demand';
import { TableDensityMode } from '../utils/appThemes';
import { SHEET_TAB_COLORS } from '../utils/colorEngine';
import { OfflineIndicator, PWAInstallButton } from './PWAInstallControls';
import { SoundControlsPopover } from './VisualEffects';
import {
  ExcelSheetLayoutPrefs,
  ExcelSheetNavItem,
  ExcelTableColWidthMap,
} from './ExcelWorkbookChrome';
import { TableBoxHeightMap, UniversalGridFlexSurface } from './GridFlexSurface';
import type { AutoLockMinutes, OsAdvanceSettings } from './OsSystemExperience';

export type OsEditionId = 'apple_os' | 'color_os' | 'windows_os';

export interface OsEditionPreset {
  id: OsEditionId;
  label: string;
  shortLabel: string;
  tagline: string;
  badge: string;
  defaultWallpaper: OsWallpaperId;
  accentHex: string;
}

export type OsWallpaperId =
  | 'macos_sequoia'
  | 'arctic_glass'
  | 'coloros_coral_wave'
  | 'coloros_aqua_light'
  | 'coloros_cosmos_dark'
  | 'nordic_slate'
  | 'carbon_pro';

const OS_EDITION_STORAGE_KEY = 'gaadidispatch_v28_os_edition';
const OS_WALLPAPER_STORAGE_KEY = 'gaadidispatch_v27_os_wallpaper';

export interface OsWallpaperPreset {
  id: OsWallpaperId;
  label: string;
  isLight: boolean;
  swatch: string;
}

export const OS_WALLPAPERS: OsWallpaperPreset[] = [
  { id: 'macos_sequoia', label: 'macOS Sequoia (Dark)', isLight: false, swatch: '#132a4a' },
  { id: 'arctic_glass', label: 'Apple Frost (Light)', isLight: true, swatch: '#dfe7f1' },
  { id: 'coloros_coral_wave', label: 'ColorOS 17 Coral (Light)', isLight: true, swatch: '#ef5a42' },
  { id: 'coloros_aqua_light', label: 'ColorOS Aqua (Light)', isLight: true, swatch: '#d6f3ee' },
  { id: 'coloros_cosmos_dark', label: 'ColorOS Cosmos (Dark)', isLight: false, swatch: '#0a232b' },
  { id: 'nordic_slate', label: 'Nordic Slate (Dark)', isLight: false, swatch: '#131d2e' },
  { id: 'carbon_pro', label: 'Carbon Studio (Dark)', isLight: false, swatch: '#181a1f' },
];

export const OS_EDITIONS: OsEditionPreset[] = [
  {
    id: 'apple_os',
    label: 'Apple macOS Sequoia',
    shortLabel: 'macOS',
    tagline: 'Traffic lights, frosted menu bar, SF squircle icons & floating Dock',
    badge: 'macOS',
    defaultWallpaper: 'macos_sequoia',
    accentHex: '#007aff',
  },
  {
    id: 'color_os',
    label: 'ColorOS 17.0 Mobile',
    shortLabel: 'ColorOS',
    tagline: 'Fluid Cloud capsule, 2x2 smart widget, frosted folders & AMOLED AOD',
    badge: 'ColorOS 17.0',
    defaultWallpaper: 'coloros_coral_wave',
    accentHex: '#ef5a42',
  },
  {
    id: 'windows_os',
    label: 'Windows 11 Pro',
    shortLabel: 'Win 11',
    tagline: 'Fluent Mica frames, centered Start taskbar, Snap controls & Acrylic flyouts',
    badge: 'Win 11',
    defaultWallpaper: 'nordic_slate',
    accentHex: '#0078d4',
  },
];

export const OsEditionMark: React.FC<{ edition: OsEditionId; className?: string }> = ({
  edition,
  className = 'w-4 h-4',
}) => {
  if (edition === 'apple_os') {
    return (
      <svg viewBox="0 0 24 24" fill="currentColor" className={className} aria-hidden="true">
        <path d="M15.1 3.2c.1 1.3-.5 2.6-1.4 3.4-.9.9-2.2 1.4-3.4 1.3-.1-1.3.5-2.6 1.4-3.4.9-.8 2.2-1.4 3.4-1.3z" />
        <path d="M18.7 16.9c-.6 1.3-1.3 2.5-2.3 3.4-.9.8-1.8 1.2-2.9 1.2-.9 0-1.6-.4-2.5-.4-.9 0-1.7.4-2.6.4-1 0-2-.5-2.8-1.3-1.9-1.9-3.1-5.1-2.5-8.1.4-2.2 2-3.9 4-4.1 1.1-.1 2.1.4 2.8.7.6.2 1.1.3 1.5.2.5-.1 1.1-.4 1.8-.6 1-.3 2.2-.3 3.2.2 1 .4 1.7 1.1 2.2 1.9-1.7 1-2.4 2.8-2.1 4.6.3 1.5 1.2 2.7 2.5 3.4-.1.5-.2.9-.4 1.5z" />
      </svg>
    );
  }
  if (edition === 'color_os') {
    return (
      <svg viewBox="0 0 24 24" fill="none" className={className} aria-hidden="true">
        <defs>
          <linearGradient id="gdColorOsOrb" x1="2" y1="2" x2="22" y2="22" gradientUnits="userSpaceOnUse">
            <stop offset="0%" stopColor="#14d4b0" />
            <stop offset="100%" stopColor="#0ea5e9" />
          </linearGradient>
        </defs>
        <circle cx="12" cy="12" r="9.2" stroke="url(#gdColorOsOrb)" strokeWidth="2.4" />
        <path
          d="M7.8 12.2c1.1-2.3 3.2-2.3 4.2 0 1 2.3 3.1 2.3 4.2 0"
          stroke="currentColor"
          strokeWidth="2.1"
          strokeLinecap="round"
        />
      </svg>
    );
  }
  return (
    <svg viewBox="0 0 24 24" fill="none" className={className} aria-hidden="true">
      <rect x="2.5" y="2.5" width="8.7" height="8.7" rx="1.2" fill="#0078d4" />
      <rect x="12.8" y="2.5" width="8.7" height="8.7" rx="1.2" fill="#2899f5" />
      <rect x="2.5" y="12.8" width="8.7" height="8.7" rx="1.2" fill="#2899f5" />
      <rect x="12.8" y="12.8" width="8.7" height="8.7" rx="1.2" fill="#60cdff" />
    </svg>
  );
};

export const OsFinderFaceGlyph: React.FC<{ edition: OsEditionId; className?: string }> = ({
  edition,
  className = 'w-5 h-5',
}) => {
  if (edition === 'apple_os') {
    return (
      <svg viewBox="0 0 24 24" fill="none" className={className} aria-hidden="true">
        <rect x="2.5" y="2.5" width="19" height="19" rx="5" fill="#1d8cff" />
        <path d="M12.2 2.5H16.5A5 5 0 0 1 21.5 7.5v9a5 5 0 0 1-5 5H11c.2-3.5.7-6.6 1.5-9H10c.5-3.4 1.3-6.7 2.2-10z" fill="#b8e2ff" />
        <path d="M8.5 8.5v1.8M15.5 8.5v1.8" stroke="#0f172a" strokeWidth="1.7" strokeLinecap="round" />
        <path d="M7.6 15.1c2.4 1.9 6.4 1.9 8.8 0" stroke="#0f172a" strokeWidth="1.6" strokeLinecap="round" />
      </svg>
    );
  }
  if (edition === 'color_os') {
    return <OsEditionMark edition="color_os" className={className} />;
  }
  return <OsEditionMark edition="windows_os" className={className} />;
};

export const OsControlCenterGlyph: React.FC<{ edition: OsEditionId; className?: string }> = ({
  edition,
  className = 'w-3.5 h-3.5',
}) => {
  if (edition === 'apple_os') {
    return (
      <svg viewBox="0 0 24 24" fill="none" className={className} aria-hidden="true">
        <rect x="3" y="4" width="18" height="7" rx="3.5" stroke="currentColor" strokeWidth="1.8" />
        <circle cx="8" cy="7.5" r="2.2" fill="currentColor" />
        <rect x="3" y="13.5" width="18" height="7" rx="3.5" stroke="currentColor" strokeWidth="1.8" />
        <circle cx="16" cy="17" r="2.2" fill="currentColor" />
      </svg>
    );
  }
  if (edition === 'color_os') {
    return (
      <svg viewBox="0 0 24 24" fill="none" className={className} aria-hidden="true">
        <rect x="3.5" y="3.5" width="7.2" height="7.2" rx="3.6" fill="currentColor" opacity="0.9" />
        <rect x="13.3" y="3.5" width="7.2" height="7.2" rx="3.6" stroke="currentColor" strokeWidth="1.8" />
        <rect x="3.5" y="13.3" width="7.2" height="7.2" rx="3.6" stroke="currentColor" strokeWidth="1.8" />
        <rect x="13.3" y="13.3" width="7.2" height="7.2" rx="3.6" fill="currentColor" opacity="0.9" />
      </svg>
    );
  }
  return <SlidersHorizontal className={className} />;
};

export const OsNativeAppIcon: React.FC<{
  edition: OsEditionId;
  color: string;
  sizeClass?: string;
  children: React.ReactNode;
}> = ({ edition, color, sizeClass = 'w-7 h-7', children }) => (
  <span
    className={`gd-os-app-icon ${sizeClass}`}
    data-edition={edition}
    style={{ ['--os-icon-color' as string]: color } as React.CSSProperties}
  >
    {children}
  </span>
);

export const OsNativeSwitch: React.FC<{
  edition: OsEditionId;
  checked: boolean;
  onToggle: () => void;
  label: string;
}> = ({ edition, checked, onToggle, label }) => (
  <button
    type="button"
    role="switch"
    aria-checked={checked}
    aria-label={label}
    data-edition={edition}
    onClick={onToggle}
    className="gd-os-switch"
  >
    <span className="gd-os-switch-thumb" />
  </button>
);

export function getOsEditionPreset(id: OsEditionId): OsEditionPreset {
  return OS_EDITIONS.find((e) => e.id === id) || OS_EDITIONS[0];
}

export function loadOsEdition(): OsEditionId {
  try {
    const raw = localStorage.getItem(OS_EDITION_STORAGE_KEY);
    if (raw === 'apple_os' || raw === 'color_os' || raw === 'windows_os') {
      return raw;
    }
  } catch {
    // ignore storage errors
  }
  return 'apple_os';
}

export function saveOsEdition(id: OsEditionId): void {
  try {
    localStorage.setItem(OS_EDITION_STORAGE_KEY, id);
  } catch {
    // ignore storage errors
  }
}

export function getOsWallpaperPreset(id: OsWallpaperId): OsWallpaperPreset {
  return OS_WALLPAPERS.find((w) => w.id === id) || OS_WALLPAPERS[0];
}

export function loadOsWallpaper(): OsWallpaperId {
  try {
    const raw = localStorage.getItem(OS_WALLPAPER_STORAGE_KEY);
    if (raw === 'deep_ocean') return 'coloros_cosmos_dark';
    if (
      raw === 'macos_sequoia' ||
      raw === 'arctic_glass' ||
      raw === 'coloros_coral_wave' ||
      raw === 'coloros_aqua_light' ||
      raw === 'coloros_cosmos_dark' ||
      raw === 'nordic_slate' ||
      raw === 'carbon_pro'
    ) {
      return raw;
    }
  } catch {
    // ignore storage errors
  }
  return 'macos_sequoia';
}

export function saveOsWallpaper(id: OsWallpaperId): void {
  try {
    localStorage.setItem(OS_WALLPAPER_STORAGE_KEY, id);
  } catch {
    // ignore storage errors
  }
}

export interface OsTopMenuBarProps {
  appBrandTitle: string;
  activeTab: SheetTabId;
  activeSheetMeta: ExcelSheetNavItem;
  navItems: ExcelSheetNavItem[];
  onSelectTab: (tabId: SheetTabId) => void;
  getTabCountLabel: (id: SheetTabId) => string;
  deskMode: DeskMode;
  onSelectDeskMode: (mode: DeskMode) => void;
  userRolePreset: UserRolePreset;
  onSelectRolePreset: (preset: UserRolePreset) => void;
  rolePresetLabels: Array<{ id: UserRolePreset; label: string }>;
  showAllDeskTabs: boolean;
  onToggleShowAllDeskTabs: () => void;
  distinctDemandCount: number;
  pendingRowCount: number;
  archiveRowCount: number;
  backupsCount: number;
  auditIssueCount: number;
  hasAuditError: boolean;
  hasActiveDemand: boolean;
  hasSingleDemand: boolean;
  userDisplayName: string | null;
  userRoleLabel: string;
  isCurrentUserAdmin: boolean;
  cloudWorkspace: CloudWorkspaceInfo | null;
  watchActive: boolean;
  watchNeedsResume: boolean;
  watchFolderLabel: string;
  hasActiveSupervisorPin: boolean;
  lastSapRecoSnapshot: PersistedSapBillingRecoSnapshot | null;
  undoSnapshots: UndoActionSnapshot[];
  tableDensity: TableDensityMode;
  uiScalePct: number;
  showSapStrip: boolean;
  showCalcWidget: boolean;
  isDemoData: boolean;
  colorCounter: number;
  flexToolbarOpen: boolean;
  onToggleFlexToolbar: () => void;
  osEdition: OsEditionId;
  onChangeOsEdition: (id: OsEditionId) => void;
  wallpaperId: OsWallpaperId;
  onChangeWallpaper: (id: OsWallpaperId) => void;
  desktopMinimized: boolean;
  onToggleDesktopMinimized: () => void;
  windowMaximized: boolean;
  onToggleWindowMaximized: () => void;
  startMenuOpen: boolean;
  onToggleStartMenu: () => void;
  onCloseStartMenu: () => void;
  onExitOsMode: () => void;
  onSwitchToSapMode: () => void;
  onSwitchToExcelMode: () => void;
  onApplyLaptopComfort: () => void;
  onOpenQuickPopup: () => void;
  onImportPending: () => void;
  onSaveDemand: () => void;
  onApplyAllAndSync: () => void;
  onExportWorkbook: () => void;
  onExportCurrentSheet: () => void;
  onExportWorkspaceJson: () => void;
  onOpenSpotlight: () => void;
  onOpenGlobalSearch: () => void;
  onOpenAuthModal: () => void;
  onOpenMultiSapDrop: () => void;
  onOpenDailyAudit: () => void;
  onOpenVl06oSnapshot: () => void;
  onOpenBulkObd: () => void;
  onOpenWatchFolder: () => void;
  onResumeWatchPermission: () => void;
  onOpenDeliveryBilling: () => void;
  onOpenBrandStamp: () => void;
  onOpenEodWizard: () => void;
  onOpenExcelMacro: () => void;
  onOpenSkippedOrders: () => void;
  onOpenQrScanner: () => void;
  onOpenBackupModal: () => void;
  onOpenCloudModal: () => void;
  onOpenSupervisorPin: () => void;
  onOpenAdminModal: () => void;
  onOpenUserGuide: () => void;
  onOpenOfflinePortable: () => void;
  onOpenShortcuts: () => void;
  onOpenThemeModal: () => void;
  onToggleSapStrip: () => void;
  onToggleCalcWidget: () => void;
  onToggleFocusMode: () => void;
  onToggleDensity: () => void;
  onAdjustZoom: (delta: number) => void;
  onResetZoom100: () => void;
  onUndoSnapshot: (id: string) => void;
  onPrintCurrent: () => void;
  onRemoveDemoOrReset: () => void;
  onHardReset: () => void;
  onQuickSendAndCopyQueue: () => void;
  quickQueueCopied: boolean;
  onOpenVl01nDemo: () => void;
  onOpenOsSettings: () => void;
  onOpenPowerMenu: () => void;
  onLockOsScreen: () => void;
  advanceSettings?: OsAdvanceSettings;
  onChangeAdvanceSettings?: (next: OsAdvanceSettings) => void;
  clipboardCount?: number;
  onOpenClipboardHistory?: () => void;
  shiftNotesCount?: number;
  onOpenShiftNotes?: () => void;
  onCopyShiftBrief?: () => void;
  canGoBack?: boolean;
  onGoBack?: () => void;
  onOpenRemoteBot?: () => void;
  remoteBotRunning?: boolean;
  remotePcOnline?: boolean;
}

type OsMenuKey = 'file' | 'dispatch' | 'tools' | 'view';

export const OsTopMenuBar: React.FC<OsTopMenuBarProps> = ({
  appBrandTitle,
  activeTab,
  activeSheetMeta,
  navItems,
  onSelectTab,
  getTabCountLabel,
  deskMode,
  onSelectDeskMode,
  userRolePreset,
  onSelectRolePreset,
  rolePresetLabels,
  showAllDeskTabs,
  onToggleShowAllDeskTabs,
  distinctDemandCount,
  pendingRowCount,
  archiveRowCount,
  backupsCount,
  auditIssueCount,
  hasAuditError,
  hasActiveDemand,
  hasSingleDemand,
  userDisplayName,
  userRoleLabel,
  isCurrentUserAdmin,
  cloudWorkspace,
  watchActive,
  watchNeedsResume,
  watchFolderLabel,
  hasActiveSupervisorPin,
  lastSapRecoSnapshot,
  undoSnapshots,
  tableDensity,
  uiScalePct,
  showSapStrip,
  showCalcWidget,
  isDemoData,
  colorCounter,
  flexToolbarOpen,
  onToggleFlexToolbar,
  osEdition,
  onChangeOsEdition,
  wallpaperId,
  onChangeWallpaper,
  desktopMinimized,
  onToggleDesktopMinimized,
  windowMaximized,
  onToggleWindowMaximized,
  startMenuOpen,
  onToggleStartMenu,
  onCloseStartMenu,
  onExitOsMode,
  onSwitchToSapMode,
  onSwitchToExcelMode,
  onApplyLaptopComfort,
  onOpenQuickPopup,
  onImportPending,
  onSaveDemand,
  onApplyAllAndSync,
  onExportWorkbook,
  onExportCurrentSheet,
  onExportWorkspaceJson,
  onOpenSpotlight,
  onOpenGlobalSearch,
  onOpenAuthModal,
  onOpenMultiSapDrop,
  onOpenDailyAudit,
  onOpenVl06oSnapshot,
  onOpenBulkObd,
  onOpenWatchFolder,
  onResumeWatchPermission,
  onOpenDeliveryBilling,
  onOpenBrandStamp,
  onOpenEodWizard,
  onOpenExcelMacro,
  onOpenSkippedOrders,
  onOpenQrScanner,
  onOpenBackupModal,
  onOpenCloudModal,
  onOpenSupervisorPin,
  onOpenAdminModal,
  onOpenUserGuide,
  onOpenOfflinePortable,
  onOpenShortcuts,
  onOpenThemeModal,
  onToggleSapStrip,
  onToggleCalcWidget,
  onToggleFocusMode,
  onToggleDensity,
  onAdjustZoom,
  onResetZoom100,
  onUndoSnapshot,
  onPrintCurrent,
  onRemoveDemoOrReset,
  onHardReset,
  onQuickSendAndCopyQueue,
  quickQueueCopied,
  onOpenVl01nDemo,
  onOpenOsSettings,
  onOpenPowerMenu,
  onLockOsScreen,
  advanceSettings,
  onChangeAdvanceSettings,
  clipboardCount = 0,
  onOpenClipboardHistory,
  shiftNotesCount = 0,
  onOpenShiftNotes,
  onCopyShiftBrief,
  canGoBack = false,
  onGoBack,
  onOpenRemoteBot,
  remoteBotRunning = false,
  remotePcOnline = false,
}) => {
  const [openMenu, setOpenMenu] = useState<OsMenuKey | null>(null);
  const [controlCenterOpen, setControlCenterOpen] = useState(false);
  const [notificationsOpen, setNotificationsOpen] = useState(false);
  const [briefCopied, setBriefCopied] = useState(false);
  const nowClock = useOsSystemClock(true);
  const battery = useOsSystemBattery(true);
  const isOnline = useOsNetworkOnline();
  const menuBarRef = useRef<HTMLDivElement | null>(null);
  const wallpaper = getOsWallpaperPreset(wallpaperId);
  const editionMeta = getOsEditionPreset(osEdition);
  const isAppleOs = osEdition === 'apple_os';
  const isColorOs = osEdition === 'color_os';
  const isLightShell = wallpaper.isLight;
  const menuRound = isColorOs ? 'rounded-[22px]' : isAppleOs ? 'rounded-xl' : 'rounded-[6px]';
  const notificationCount = auditIssueCount + (watchNeedsResume ? 1 : 0);
  const isDndActive = Boolean(advanceSettings?.doNotDisturb);
  const handleTriggerCopyShiftBrief = () => {
    if (!onCopyShiftBrief) return;
    onCopyShiftBrief();
    setBriefCopied(true);
    window.setTimeout(() => setBriefCopied(false), 1600);
  };
  const isLowBattery = battery.supported && battery.level !== null && battery.level <= 20;
  const BatteryIcon = battery.charging ? BatteryCharging : isLowBattery ? BatteryLow : Battery;
  const batteryIconColor = battery.charging
    ? 'text-[#00a884]'
    : isLowBattery
    ? 'text-rose-500'
    : 'opacity-85';

  useEffect(() => {
    if (!openMenu && !controlCenterOpen && !notificationsOpen) return;
    const onDown = (ev: MouseEvent) => {
      if (menuBarRef.current && !menuBarRef.current.contains(ev.target as Node)) {
        setOpenMenu(null);
        setControlCenterOpen(false);
        setNotificationsOpen(false);
      }
    };
    const onKey = (ev: KeyboardEvent) => {
      if (ev.key === 'Escape') {
        setOpenMenu(null);
        setControlCenterOpen(false);
        setNotificationsOpen(false);
      }
    };
    document.addEventListener('mousedown', onDown);
    document.addEventListener('keydown', onKey);
    return () => {
      document.removeEventListener('mousedown', onDown);
      document.removeEventListener('keydown', onKey);
    };
  }, [openMenu, controlCenterOpen, notificationsOpen]);

  const timeLabel = nowClock.toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' });
  const dateLabel = nowClock.toLocaleDateString([], { day: '2-digit', month: 'short' });
  const winDateLabel = nowClock.toLocaleDateString([], { day: '2-digit', month: '2-digit', year: 'numeric' });
  const isWindowsOs = osEdition === 'windows_os';

  const barSurface = isColorOs
    ? isLightShell
      ? 'bg-gradient-to-r from-[#e6fbf5]/95 via-white/95 to-[#e4f7fc]/95 text-slate-900 border-teal-200/80'
      : 'bg-gradient-to-r from-[#061c22]/95 via-[#0a232b]/95 to-[#071c25]/95 text-slate-100 border-teal-500/25'
    : isAppleOs
    ? isLightShell
      ? 'bg-white/72 text-slate-900 border-slate-300/60'
      : 'bg-slate-950/62 text-slate-100 border-white/12'
    : isLightShell
    ? 'bg-[#f3f3f3]/95 text-slate-900 border-slate-300/90'
    : 'bg-[#1a1d26]/96 text-slate-100 border-white/10';
  const menuHover = isLightShell
    ? 'hover:bg-slate-900/10 text-slate-800'
    : 'hover:bg-white/12 text-slate-100';
  const menuActive = isLightShell ? 'bg-slate-900/12 text-slate-950' : 'bg-white/18 text-white';
  const dropdownClass = isLightShell
    ? 'bg-white/95 border-slate-200 text-slate-900 shadow-2xl'
    : 'bg-slate-900/95 border-slate-700/80 text-slate-100 shadow-2xl';
  const itemHoverClass = isLightShell ? 'hover:bg-slate-100' : 'hover:bg-slate-800';
  const dividerClass = isLightShell ? 'border-slate-200' : 'border-slate-700/80';

  const runMenuAction = (fn: () => void) => {
    setOpenMenu(null);
    fn();
  };

  return (
    <header
      ref={menuBarRef}
      className={`no-print gd-os-topbar sticky top-0 z-40 w-full backdrop-blur-2xl border-b px-2 sm:px-2.5 lg:px-3.5 ${
        isAppleOs ? 'h-7' : isColorOs ? 'h-10' : 'h-9'
      } flex items-center justify-between gap-1.5 sm:gap-2 text-xs select-none ${barSurface}`}
    >
      {/* Zone 1: Edition Status/Brand + Menu Strip (shrink-0 prevents overlap bleed into Zone 2/3) */}
      <div className="flex items-center gap-1 sm:gap-1.5 shrink-0">
        {isColorOs && (
          <span className="inline font-mono-num text-[11px] font-bold px-1 opacity-90 shrink-0">
            {timeLabel}
          </span>
        )}
        <button
          type="button"
          onClick={() => {
            setOpenMenu(null);
            onToggleStartMenu();
          }}
          title={`Open ${editionMeta.label} Launcher & Apps`}
          className={`inline-flex items-center gap-1 sm:gap-1.5 ${
            isColorOs
              ? 'px-2 sm:px-2.5 py-1 rounded-full bg-gradient-to-r from-[#00a884] to-[#0ea5e9] text-white shadow-xs hover:brightness-105'
              : isAppleOs
              ? `px-1.5 sm:px-2 py-0.5 rounded ${startMenuOpen ? menuActive : menuHover}`
              : `px-1.5 sm:px-2 py-1 rounded-[4px] ${
                  startMenuOpen
                    ? 'bg-[#0078d4] text-white'
                    : isLightShell
                    ? 'hover:bg-slate-200/80 text-slate-900'
                    : 'hover:bg-white/10 text-white'
                }`
          } text-[11px] sm:text-xs font-bold whitespace-nowrap shrink-0 transition-colors`}
        >
          <OsEditionMark edition={osEdition} className="w-3.5 h-3.5 shrink-0" />
          <span className={`hidden sm:inline ${isAppleOs ? 'font-display font-bold tracking-tight' : 'font-display font-semibold'}`}>
            {isColorOs ? 'ColorOS' : isWindowsOs ? 'Win 11' : appBrandTitle}
          </span>
        </button>

        {canGoBack && onGoBack && (
          <button
            type="button"
            onClick={onGoBack}
            title="Wapas pichhli screen par jayein"
            aria-label="Go Back"
            className={`inline-flex items-center gap-0.5 px-1.5 sm:px-2 py-1 ${
              isColorOs ? 'rounded-full' : 'rounded'
            } text-[11px] font-bold whitespace-nowrap shrink-0 transition-colors ${menuHover}`}
          >
            <ArrowLeft className="w-3.5 h-3.5 shrink-0" />
            <span className="hidden xs:inline sm:inline">Back</span>
          </button>
        )}

        {isAppleOs && (
          <span className="hidden xl:inline font-medium truncate max-w-[130px] px-1 opacity-70">
            {desktopMinimized ? 'Finder' : activeSheetMeta.label}
          </span>
        )}

        {/* Responsive OS Top Menu Dropdowns: Compact 1-button switcher <xl, full 4-menu strip xl+ */}
        <nav className="relative flex items-center gap-0.5 ml-0.5">
          <button
            type="button"
            onClick={() => {
              onCloseStartMenu();
              setControlCenterOpen(false);
              setNotificationsOpen(false);
              setOpenMenu((prev) => (prev ? null : 'file'));
            }}
            title="Open OS Menu (File / Dispatch / Tools / View)"
            className={`xl:hidden inline-flex items-center gap-1 px-1.5 sm:px-2 py-1 rounded text-[11px] font-semibold whitespace-nowrap transition-colors ${
              openMenu ? menuActive : menuHover
            }`}
          >
            <span>Menu</span>
            <ChevronDown className="w-3 h-3 opacity-80" />
          </button>

          {(
            [
              ['file', 'File'],
              ['dispatch', 'Dispatch'],
              ['tools', 'Tools'],
              ['view', 'View'],
            ] as Array<[OsMenuKey, string]>
          ).map(([key, label]) => (
            <button
              key={key}
              type="button"
              onClick={() => {
                onCloseStartMenu();
                setControlCenterOpen(false);
                setNotificationsOpen(false);
                setOpenMenu((prev) => (prev === key ? null : key));
              }}
              className={`hidden xl:inline-flex px-2 py-1 rounded text-[11.5px] font-medium whitespace-nowrap transition-colors ${
                openMenu === key ? menuActive : menuHover
              }`}
            >
              {label}
            </button>
          ))}

          {openMenu === 'file' && (
            <div
              className={`gd-os-popover-enter absolute top-8 left-0 z-50 w-64 max-w-[calc(100vw-16px)] max-h-[calc(100vh-4rem)] overflow-y-auto ${menuRound} border backdrop-blur-xl py-1.5 text-xs ${dropdownClass}`}
            >
              <div className={`xl:hidden px-2.5 pb-1.5 mb-1 border-b ${dividerClass} grid grid-cols-4 gap-1`}>
                {([
                  ['file', 'File'],
                  ['dispatch', 'Dispatch'],
                  ['tools', 'Tools'],
                  ['view', 'View'],
                ] as Array<[OsMenuKey, string]>).map(([mk, ml]) => (
                  <button
                    key={mk}
                    type="button"
                    onClick={() => setOpenMenu(mk)}
                    className={`py-1 rounded text-[10.5px] font-bold transition-colors ${
                      openMenu === mk ? 'bg-sky-600 text-white' : itemHoverClass
                    }`}
                  >
                    {ml}
                  </button>
                ))}
              </div>
              <button
                type="button"
                onClick={() => runMenuAction(onImportPending)}
                className={`w-full px-3 py-1.5 flex items-center justify-between gap-2 ${itemHoverClass}`}
              >
                <span className="flex items-center gap-2">
                  <Upload className="w-3.5 h-3.5 text-sky-500" /> Import Pending Excel
                </span>
                <kbd className="text-[10px] opacity-60 font-mono-num">Alt+I</kbd>
              </button>
              <button
                type="button"
                onClick={() => runMenuAction(onOpenMultiSapDrop)}
                className={`w-full px-3 py-1.5 flex items-center justify-between gap-2 ${itemHoverClass}`}
              >
                <span className="flex items-center gap-2">
                  <Layers className="w-3.5 h-3.5 text-indigo-400" /> Multi-Drop SAP Files
                </span>
              </button>
              <button
                type="button"
                onClick={() => runMenuAction(onSaveDemand)}
                disabled={!hasActiveDemand}
                className={`w-full px-3 py-1.5 flex items-center justify-between gap-2 disabled:opacity-40 ${itemHoverClass}`}
              >
                <span className="flex items-center gap-2">
                  <Save className="w-3.5 h-3.5 text-emerald-500" /> Save Current Demand
                </span>
                <kbd className="text-[10px] opacity-60 font-mono-num">Ctrl+S</kbd>
              </button>
              <button
                type="button"
                onClick={() => runMenuAction(onApplyAllAndSync)}
                disabled={!hasActiveDemand}
                className={`w-full px-3 py-1.5 flex items-center justify-between gap-2 disabled:opacity-40 ${itemHoverClass}`}
              >
                <span className="flex items-center gap-2">
                  <RefreshCw className="w-3.5 h-3.5 text-teal-500" /> Apply All &amp; Sync
                </span>
              </button>
              <div className={`my-1 border-t ${dividerClass}`} />
              <button
                type="button"
                onClick={() => runMenuAction(onExportWorkbook)}
                className={`w-full px-3 py-1.5 flex items-center justify-between gap-2 ${itemHoverClass}`}
              >
                <span className="flex items-center gap-2">
                  <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-500" /> Export Workbook (.xlsx)
                </span>
                <kbd className="text-[10px] opacity-60 font-mono-num">Alt+E</kbd>
              </button>
              {hasSingleDemand && (
                <button
                  type="button"
                  onClick={() => runMenuAction(onExportCurrentSheet)}
                  className={`w-full px-3 py-1.5 flex items-center justify-between gap-2 ${itemHoverClass}`}
                >
                  <span className="flex items-center gap-2">
                    <Table2 className="w-3.5 h-3.5 text-sky-500" /> Export Current Sheet
                  </span>
                </button>
              )}
              <button
                type="button"
                onClick={() => runMenuAction(onExportWorkspaceJson)}
                className={`w-full px-3 py-1.5 flex items-center justify-between gap-2 ${itemHoverClass}`}
              >
                <span className="flex items-center gap-2">
                  <FileCode2 className="w-3.5 h-3.5 text-amber-500" /> Export Workspace JSON
                </span>
              </button>
              <button
                type="button"
                onClick={() => runMenuAction(onPrintCurrent)}
                className={`w-full px-3 py-1.5 flex items-center justify-between gap-2 ${itemHoverClass}`}
              >
                <span className="flex items-center gap-2">
                  <Printer className="w-3.5 h-3.5 opacity-75" /> Print Current View
                </span>
                <kbd className="text-[10px] opacity-60 font-mono-num">Ctrl+P</kbd>
              </button>
              <div className={`my-1 border-t ${dividerClass}`} />
              <button
                type="button"
                onClick={() => runMenuAction(onOpenOfflinePortable)}
                className={`w-full px-3 py-1.5 flex items-center justify-between gap-2 ${itemHoverClass}`}
              >
                <span className="flex items-center gap-2">
                  <Laptop className="w-3.5 h-3.5 text-sky-400" /> Offline HTML / EXE / APK Kit
                </span>
              </button>
              <button
                type="button"
                onClick={() => runMenuAction(onRemoveDemoOrReset)}
                className={`w-full px-3 py-1.5 flex items-center justify-between gap-2 text-rose-500 ${itemHoverClass}`}
              >
                <span className="flex items-center gap-2">
                  <RotateCcw className="w-3.5 h-3.5" /> {isDemoData ? 'Remove Demo Data' : 'Clear Workspace Data'}
                </span>
              </button>
              <button
                type="button"
                onClick={() => runMenuAction(onHardReset)}
                className={`w-full px-3 py-1.5 flex items-center justify-between gap-2 text-rose-500 font-semibold ${itemHoverClass}`}
              >
                <span className="flex items-center gap-2">
                  <AlertTriangle className="w-3.5 h-3.5" /> Hard Reset (#{colorCounter})
                </span>
                <kbd className="text-[10px] opacity-60 font-mono-num">Ctrl+Alt+H</kbd>
              </button>
            </div>
          )}

          {openMenu === 'dispatch' && (
            <div
              className={`gd-os-popover-enter absolute top-8 left-0 xl:left-10 z-50 w-72 max-w-[calc(100vw-16px)] max-h-[calc(100vh-4rem)] overflow-y-auto ${menuRound} border backdrop-blur-xl py-1.5 text-xs ${dropdownClass}`}
            >
              <div className={`xl:hidden px-2.5 pb-1.5 mb-1 border-b ${dividerClass} grid grid-cols-4 gap-1`}>
                {([
                  ['file', 'File'],
                  ['dispatch', 'Dispatch'],
                  ['tools', 'Tools'],
                  ['view', 'View'],
                ] as Array<[OsMenuKey, string]>).map(([mk, ml]) => (
                  <button
                    key={mk}
                    type="button"
                    onClick={() => setOpenMenu(mk)}
                    className={`py-1 rounded text-[10.5px] font-bold transition-colors ${
                      openMenu === mk ? 'bg-sky-600 text-white' : itemHoverClass
                    }`}
                  >
                    {ml}
                  </button>
                ))}
              </div>
              <div className="px-3 py-1 text-[10.5px] font-semibold opacity-65">Role Desk Mode</div>
              <div className="px-3 pb-1.5 grid grid-cols-3 gap-1">
                {(['BILLING', 'GODOWN', 'GATE'] as DeskMode[]).map((modeId) => (
                  <button
                    key={modeId}
                    type="button"
                    onClick={() => runMenuAction(() => onSelectDeskMode(modeId))}
                    className={`py-1 rounded text-[11px] font-semibold border transition-colors ${
                      deskMode === modeId
                        ? 'bg-sky-600 text-white border-sky-600'
                        : `${dividerClass} ${itemHoverClass}`
                    }`}
                  >
                    {modeId}
                  </button>
                ))}
              </div>
              <div className="px-3 py-1 text-[10.5px] font-semibold opacity-65 flex items-center justify-between">
                <span>Staff Role Preset</span>
                <button
                  type="button"
                  onClick={onToggleShowAllDeskTabs}
                  className="text-sky-500 hover:underline font-medium"
                >
                  {showAllDeskTabs ? 'Focused Tabs' : 'All Tabs'}
                </button>
              </div>
              <div className="px-3 pb-1.5 flex flex-wrap gap-1">
                {rolePresetLabels.map((rp) => (
                  <button
                    key={rp.id}
                    type="button"
                    onClick={() => runMenuAction(() => onSelectRolePreset(rp.id))}
                    className={`px-2 py-0.5 rounded text-[10.5px] font-semibold border ${
                      userRolePreset === rp.id
                        ? 'bg-sky-600 text-white border-sky-600'
                        : `${dividerClass} ${itemHoverClass}`
                    }`}
                  >
                    {rp.label}
                  </button>
                ))}
              </div>
              <div className={`my-1 border-t ${dividerClass}`} />
              <button
                type="button"
                onClick={() => runMenuAction(onOpenQuickPopup)}
                className={`w-full px-3 py-1.5 flex items-center justify-between gap-2 ${itemHoverClass}`}
              >
                <span className="flex items-center gap-2">
                  <Layers className="w-3.5 h-3.5 text-indigo-400" /> Quick Input Popup Window
                </span>
                <kbd className="text-[10px] opacity-60 font-mono-num">F4</kbd>
              </button>
              <button
                type="button"
                onClick={() => runMenuAction(onQuickSendAndCopyQueue)}
                className={`w-full px-3 py-1.5 flex items-center justify-between gap-2 ${itemHoverClass}`}
              >
                <span className="flex items-center gap-2">
                  <Copy className="w-3.5 h-3.5 text-teal-500" /> Send &amp; Copy VL01N Queue
                </span>
              </button>
              <button
                type="button"
                onClick={() => runMenuAction(onOpenVl01nDemo)}
                className={`w-full px-3 py-1.5 flex items-center justify-between gap-2 ${itemHoverClass}`}
              >
                <span className="flex items-center gap-2">
                  <Command className="w-3.5 h-3.5 text-amber-500" /> Interactive VL01N Demo Sandbox
                </span>
              </button>
              <button
                type="button"
                onClick={() => runMenuAction(onOpenBulkObd)}
                className={`w-full px-3 py-1.5 flex items-center justify-between gap-2 ${itemHoverClass}`}
              >
                <span className="flex items-center gap-2">
                  <ClipboardList className="w-3.5 h-3.5 text-sky-500" /> Bulk OBD Entry / Paste
                </span>
              </button>
              <button
                type="button"
                onClick={() => runMenuAction(onOpenSkippedOrders)}
                className={`w-full px-3 py-1.5 flex items-center justify-between gap-2 ${itemHoverClass}`}
              >
                <span className="flex items-center gap-2">
                  <Archive className="w-3.5 h-3.5 text-amber-500" /> Skipped Orders Drawer
                </span>
                <kbd className="text-[10px] opacity-60 font-mono-num">Ctrl+Alt+S</kbd>
              </button>
              {lastSapRecoSnapshot && (
                <button
                  type="button"
                  onClick={() => runMenuAction(onOpenVl06oSnapshot)}
                  className={`w-full px-3 py-1.5 flex items-center justify-between gap-2 ${itemHoverClass}`}
                >
                  <span className="flex items-center gap-2">
                    <BarChart3 className="w-3.5 h-3.5 text-emerald-500" /> Last VL06O Snapshot
                  </span>
                </button>
              )}
              {undoSnapshots.length > 0 && (
                <>
                  <div className={`my-1 border-t ${dividerClass}`} />
                  <div className="px-3 py-1 text-[10.5px] font-semibold opacity-65">Recent Undo Snapshots</div>
                  {undoSnapshots.slice(0, 3).map((snap) => (
                    <button
                      key={snap.id}
                      type="button"
                      onClick={() => runMenuAction(() => onUndoSnapshot(snap.id))}
                      className={`w-full px-3 py-1 flex items-center justify-between gap-2 text-[11px] ${itemHoverClass}`}
                    >
                      <span className="flex items-center gap-1.5 truncate">
                        <History className="w-3 h-3 text-amber-500 shrink-0" />
                        <span className="truncate">{snap.label}</span>
                      </span>
                      <span className="font-mono-num text-[10px] opacity-60 shrink-0">
                        {new Date(snap.createdAtIso).toLocaleTimeString([], {
                          hour: '2-digit',
                          minute: '2-digit',
                        })}
                      </span>
                    </button>
                  ))}
                </>
              )}
            </div>
          )}

          {openMenu === 'tools' && (
            <div
              className={`gd-os-popover-enter absolute top-8 left-0 xl:left-24 z-50 w-68 max-w-[calc(100vw-16px)] max-h-[calc(100vh-4rem)] overflow-y-auto ${menuRound} border backdrop-blur-xl py-1.5 text-xs ${dropdownClass}`}
            >
              <div className={`xl:hidden px-2.5 pb-1.5 mb-1 border-b ${dividerClass} grid grid-cols-4 gap-1`}>
                {([
                  ['file', 'File'],
                  ['dispatch', 'Dispatch'],
                  ['tools', 'Tools'],
                  ['view', 'View'],
                ] as Array<[OsMenuKey, string]>).map(([mk, ml]) => (
                  <button
                    key={mk}
                    type="button"
                    onClick={() => setOpenMenu(mk)}
                    className={`py-1 rounded text-[10.5px] font-bold transition-colors ${
                      openMenu === mk ? 'bg-sky-600 text-white' : itemHoverClass
                    }`}
                  >
                    {ml}
                  </button>
                ))}
              </div>
              {onOpenRemoteBot && (
                <button
                  type="button"
                  onClick={() => runMenuAction(onOpenRemoteBot)}
                  className={`w-full px-3 py-1.5 flex items-center justify-between gap-2 font-bold ${
                    remoteBotRunning ? 'text-emerald-600' : 'text-indigo-500'
                  } ${itemHoverClass}`}
                >
                  <span className="flex items-center gap-2">
                    <Bot className="w-3.5 h-3.5" /> Remote SAP Bot (Phone ↔ PC)
                  </span>
                  <span className="font-mono-num text-[10px] opacity-80">
                    {remoteBotRunning ? 'RUN' : remotePcOnline ? 'PC ON' : 'OPEN'}
                  </span>
                </button>
              )}
              <button
                type="button"
                onClick={() => runMenuAction(onOpenDailyAudit)}
                className={`w-full px-3 py-1.5 flex items-center justify-between gap-2 ${itemHoverClass}`}
              >
                <span className="flex items-center gap-2">
                  <ShieldCheck className={`w-3.5 h-3.5 ${hasAuditError ? 'text-rose-500' : 'text-emerald-500'}`} />
                  Daily Dispatch Audit
                </span>
                <span className="font-mono-num text-[10.5px] opacity-75">{auditIssueCount}</span>
              </button>
              <button
                type="button"
                onClick={() =>
                  runMenuAction(watchNeedsResume ? onResumeWatchPermission : onOpenWatchFolder)
                }
                className={`w-full px-3 py-1.5 flex items-center justify-between gap-2 ${itemHoverClass}`}
              >
                <span className="flex items-center gap-2">
                  <FolderSync className={`w-3.5 h-3.5 ${watchActive ? 'text-emerald-500' : 'text-sky-500'}`} />
                  {watchNeedsResume ? `Resume Watch (${watchFolderLabel})` : 'Watch Folder Sync'}
                </span>
              </button>
              <button
                type="button"
                onClick={() => runMenuAction(onOpenCloudModal)}
                className={`w-full px-3 py-1.5 flex items-center justify-between gap-2 ${itemHoverClass}`}
              >
                <span className="flex items-center gap-2">
                  <Cloud className="w-3.5 h-3.5 text-sky-500" /> Cloud Workspace Sync
                </span>
                {cloudWorkspace && (
                  <span className="font-mono-num text-[10px] opacity-70">{cloudWorkspace.joinCode}</span>
                )}
              </button>
              <button
                type="button"
                onClick={() => runMenuAction(onOpenBackupModal)}
                className={`w-full px-3 py-1.5 flex items-center justify-between gap-2 ${itemHoverClass}`}
              >
                <span className="flex items-center gap-2">
                  <DatabaseBackup className="w-3.5 h-3.5 text-indigo-400" /> Backup / Archive Trim
                </span>
                <span className="font-mono-num text-[10.5px] opacity-75">{backupsCount}</span>
              </button>
              <div className={`my-1 border-t ${dividerClass}`} />
              <button
                type="button"
                onClick={() => runMenuAction(onOpenDeliveryBilling)}
                className={`w-full px-3 py-1.5 flex items-center justify-between gap-2 ${itemHoverClass}`}
              >
                <span className="flex items-center gap-2">
                  <Receipt className="w-3.5 h-3.5 text-sky-500" /> Challan / Billing Docs
                </span>
              </button>
              <button
                type="button"
                onClick={() => runMenuAction(onOpenBrandStamp)}
                className={`w-full px-3 py-1.5 flex items-center justify-between gap-2 ${itemHoverClass}`}
              >
                <span className="flex items-center gap-2">
                  <Stamp className="w-3.5 h-3.5 text-amber-500" /> Company Stamp &amp; Brand
                </span>
              </button>
              <button
                type="button"
                onClick={() => runMenuAction(onOpenEodWizard)}
                className={`w-full px-3 py-1.5 flex items-center justify-between gap-2 ${itemHoverClass}`}
              >
                <span className="flex items-center gap-2">
                  <CheckCircle2 className="w-3.5 h-3.5 text-emerald-500" /> End-of-Day Close Wizard
                </span>
              </button>
              <button
                type="button"
                onClick={() => runMenuAction(onOpenExcelMacro)}
                className={`w-full px-3 py-1.5 flex items-center justify-between gap-2 ${itemHoverClass}`}
              >
                <span className="flex items-center gap-2">
                  <Code2 className="w-3.5 h-3.5 text-emerald-500" /> Excel VBA Macro Kit
                </span>
              </button>
              <button
                type="button"
                onClick={() => runMenuAction(onOpenQrScanner)}
                className={`w-full px-3 py-1.5 flex items-center justify-between gap-2 ${itemHoverClass}`}
              >
                <span className="flex items-center gap-2">
                  <QrCode className="w-3.5 h-3.5 text-sky-500" /> Scan Vehicle / Gate QR
                </span>
              </button>
              <div className={`my-1 border-t ${dividerClass}`} />
              <button
                type="button"
                onClick={() => runMenuAction(onOpenSupervisorPin)}
                className={`w-full px-3 py-1.5 flex items-center justify-between gap-2 ${itemHoverClass}`}
              >
                <span className="flex items-center gap-2">
                  <KeyRound className="w-3.5 h-3.5 text-emerald-500" /> Supervisor PIN Guard
                </span>
                <span className="text-[10px] font-mono-num opacity-75">
                  {hasActiveSupervisorPin ? 'ON' : 'OFF'}
                </span>
              </button>
              <button
                type="button"
                onClick={() => runMenuAction(onOpenAdminModal)}
                className={`w-full px-3 py-1.5 flex items-center justify-between gap-2 ${itemHoverClass}`}
              >
                <span className="flex items-center gap-2">
                  <ShieldAlert className="w-3.5 h-3.5 text-amber-500" /> Admin Console &amp; Health
                </span>
              </button>
              <button
                type="button"
                onClick={() => runMenuAction(onOpenUserGuide)}
                className={`w-full px-3 py-1.5 flex items-center justify-between gap-2 ${itemHoverClass}`}
              >
                <span className="flex items-center gap-2">
                  <BookOpen className="w-3.5 h-3.5 text-sky-500" /> Complete User Guide PDF
                </span>
              </button>
              {onOpenShiftNotes && (
                <button
                  type="button"
                  onClick={() => runMenuAction(onOpenShiftNotes)}
                  className={`w-full px-3 py-1.5 flex items-center justify-between gap-2 ${itemHoverClass}`}
                >
                  <span className="flex items-center gap-2">
                    <StickyNote className="w-3.5 h-3.5 text-amber-500" /> Shift Sticky Notes
                  </span>
                  <span className="flex items-center gap-1.5">
                    {shiftNotesCount > 0 && (
                      <span className="text-[10px] font-mono-num opacity-75">{shiftNotesCount}</span>
                    )}
                    <kbd className="text-[10px] opacity-60 font-mono-num">Alt+N</kbd>
                  </span>
                </button>
              )}
              {onCopyShiftBrief && (
                <button
                  type="button"
                  onClick={() => runMenuAction(handleTriggerCopyShiftBrief)}
                  className={`w-full px-3 py-1.5 flex items-center justify-between gap-2 ${itemHoverClass}`}
                >
                  <span className="flex items-center gap-2">
                    <ClipboardCheck className="w-3.5 h-3.5 text-emerald-500" /> Copy WhatsApp Shift Brief
                  </span>
                </button>
              )}
              <button
                type="button"
                onClick={() => runMenuAction(onOpenShortcuts)}
                className={`w-full px-3 py-1.5 flex items-center justify-between gap-2 ${itemHoverClass}`}
              >
                <span className="flex items-center gap-2">
                  <Command className="w-3.5 h-3.5 opacity-80" /> Keyboard Shortcuts
                </span>
                <kbd className="text-[10px] opacity-60 font-mono-num">F1</kbd>
              </button>
            </div>
          )}

          {openMenu === 'view' && (
            <div
              className={`gd-os-popover-enter absolute top-8 left-0 xl:left-36 z-50 w-72 max-w-[calc(100vw-16px)] max-h-[calc(100vh-4rem)] overflow-y-auto ${menuRound} border backdrop-blur-xl py-1.5 text-xs ${dropdownClass}`}
            >
              <div className={`xl:hidden px-2.5 pb-1.5 mb-1 border-b ${dividerClass} grid grid-cols-4 gap-1`}>
                {([
                  ['file', 'File'],
                  ['dispatch', 'Dispatch'],
                  ['tools', 'Tools'],
                  ['view', 'View'],
                ] as Array<[OsMenuKey, string]>).map(([mk, ml]) => (
                  <button
                    key={mk}
                    type="button"
                    onClick={() => setOpenMenu(mk)}
                    className={`py-1 rounded text-[10.5px] font-bold transition-colors ${
                      openMenu === mk ? 'bg-sky-600 text-white' : itemHoverClass
                    }`}
                  >
                    {ml}
                  </button>
                ))}
              </div>
              <div className="px-3 py-1 text-[10.5px] font-semibold opacity-65">OS Desktop Wallpaper</div>
              <div className="px-3 pb-1.5 grid grid-cols-2 gap-1.5">
                {OS_WALLPAPERS.map((wp) => (
                  <button
                    key={wp.id}
                    type="button"
                    onClick={() => onChangeWallpaper(wp.id)}
                    className={`px-2 py-1.5 rounded border text-left flex items-center gap-2 text-[11px] font-medium ${
                      wallpaperId === wp.id
                        ? 'border-sky-500 bg-sky-500/15 font-semibold'
                        : `${dividerClass} ${itemHoverClass}`
                    }`}
                  >
                    <span
                      className="w-3 h-3 rounded-sm border border-white/30 shrink-0"
                      style={{ backgroundColor: wp.swatch }}
                    />
                    <span className="truncate">{wp.label.split(' (')[0]}</span>
                  </button>
                ))}
              </div>
              <div className={`my-1 border-t ${dividerClass}`} />
              <button
                type="button"
                onClick={() => runMenuAction(onToggleDesktopMinimized)}
                className={`w-full px-3 py-1.5 flex items-center justify-between gap-2 ${itemHoverClass}`}
              >
                <span className="flex items-center gap-2">
                  <Monitor className="w-3.5 h-3.5 text-sky-500" />
                  {desktopMinimized ? 'Restore Active Window' : 'Show OS Desktop Icons'}
                </span>
              </button>
              <button
                type="button"
                onClick={() => runMenuAction(onToggleWindowMaximized)}
                className={`w-full px-3 py-1.5 flex items-center justify-between gap-2 ${itemHoverClass}`}
              >
                <span className="flex items-center gap-2">
                  {windowMaximized ? <Minimize2 className="w-3.5 h-3.5" /> : <Maximize2 className="w-3.5 h-3.5" />}
                  {windowMaximized ? 'Floating OS Window' : 'Maximize OS Window'}
                </span>
              </button>
              <button
                type="button"
                onClick={() => runMenuAction(onToggleFlexToolbar)}
                className={`w-full px-3 py-1.5 flex items-center justify-between gap-2 ${itemHoverClass}`}
              >
                <span className="flex items-center gap-2">
                  <SlidersHorizontal className="w-3.5 h-3.5 text-emerald-500" /> Table Flex Adjuster
                </span>
                <span className="text-[10px] font-mono-num opacity-75">{flexToolbarOpen ? 'ON' : 'OFF'}</span>
              </button>
              <button
                type="button"
                onClick={() => runMenuAction(onToggleSapStrip)}
                className={`w-full px-3 py-1.5 flex items-center justify-between gap-2 ${itemHoverClass}`}
              >
                <span className="flex items-center gap-2">
                  <ClipboardList className="w-3.5 h-3.5 text-sky-500" /> SAP Quick Strip
                </span>
                <span className="text-[10px] font-mono-num opacity-75">{showSapStrip ? 'ON' : 'OFF'}</span>
              </button>
              <button
                type="button"
                onClick={() => runMenuAction(onToggleCalcWidget)}
                className={`w-full px-3 py-1.5 flex items-center justify-between gap-2 ${itemHoverClass}`}
              >
                <span className="flex items-center gap-2">
                  <Calculator className="w-3.5 h-3.5 text-amber-500" /> Freight Calc Widget
                </span>
                <span className="text-[10px] font-mono-num opacity-75">{showCalcWidget ? 'ON' : 'OFF'}</span>
              </button>
              <button
                type="button"
                onClick={() => runMenuAction(onToggleDensity)}
                className={`w-full px-3 py-1.5 flex items-center justify-between gap-2 ${itemHoverClass}`}
              >
                <span className="flex items-center gap-2">
                  <Grid3X3 className="w-3.5 h-3.5 opacity-80" /> Grid Density
                </span>
                <span className="text-[10px] font-mono-num opacity-75">
                  {tableDensity === 'compact' ? 'Compact' : 'Comfort'}
                </span>
              </button>
              <div className="px-3 py-1.5 flex items-center justify-between gap-2">
                <span className="flex items-center gap-2">
                  <Search className="w-3.5 h-3.5 opacity-80" /> Scale ({uiScalePct}%)
                </span>
                <div className="inline-flex items-center gap-1">
                  <button
                    type="button"
                    onClick={() => onAdjustZoom(-5)}
                    className={`p-1 rounded border ${dividerClass} ${itemHoverClass}`}
                  >
                    <ZoomOut className="w-3 h-3" />
                  </button>
                  <button
                    type="button"
                    onClick={onResetZoom100}
                    className={`px-1.5 py-0.5 rounded border text-[10px] font-mono-num ${dividerClass} ${itemHoverClass}`}
                  >
                    100%
                  </button>
                  <button
                    type="button"
                    onClick={() => onAdjustZoom(5)}
                    className={`p-1 rounded border ${dividerClass} ${itemHoverClass}`}
                  >
                    <ZoomIn className="w-3 h-3" />
                  </button>
                </div>
              </div>
              <button
                type="button"
                onClick={() => runMenuAction(onApplyLaptopComfort)}
                className={`w-full px-3 py-1.5 flex items-center justify-between gap-2 ${itemHoverClass}`}
              >
                <span className="flex items-center gap-2">
                  <Laptop className="w-3.5 h-3.5 text-sky-500" /> Laptop Comfort Fit
                </span>
                <kbd className="text-[10px] opacity-60 font-mono-num">Ctrl+Alt+7</kbd>
              </button>
              <button
                type="button"
                onClick={() => runMenuAction(onOpenThemeModal)}
                className={`w-full px-3 py-1.5 flex items-center justify-between gap-2 ${itemHoverClass}`}
              >
                <span className="flex items-center gap-2">
                  <Palette className="w-3.5 h-3.5 text-indigo-400" /> Themes &amp; Display Size
                </span>
              </button>
              <button
                type="button"
                onClick={() => runMenuAction(onToggleFocusMode)}
                className={`w-full px-3 py-1.5 flex items-center justify-between gap-2 ${itemHoverClass}`}
              >
                <span className="flex items-center gap-2">
                  <Focus className="w-3.5 h-3.5 opacity-80" /> Focus / Zen Mode
                </span>
              </button>
              <div className={`my-1 border-t ${dividerClass}`} />
              <div className="px-3 py-1 text-[10.5px] font-semibold opacity-65">Switch Interface Mode</div>
              <div className="px-3 pb-1 grid grid-cols-3 gap-1">
                <button
                  type="button"
                  onClick={() => runMenuAction(onSwitchToSapMode)}
                  className="py-1 rounded text-[11px] font-bold bg-[#0070f2] text-white hover:bg-[#0057c2]"
                >
                  SAP
                </button>
                <button
                  type="button"
                  onClick={() => runMenuAction(onSwitchToExcelMode)}
                  className="py-1 rounded text-[11px] font-bold bg-[#217346] text-white hover:bg-[#185c37]"
                >
                  Excel
                </button>
                <button
                  type="button"
                  onClick={() => runMenuAction(onExitOsMode)}
                  className={`py-1 rounded text-[11px] font-bold border ${dividerClass} ${itemHoverClass}`}
                >
                  Normal
                </button>
              </div>
            </div>
          )}
        </nav>
      </div>

      {/* Zone 2: Per-OS Signature Centerpieces (shrink-0 & responsive so zero collision at any width) */}
      {isColorOs ? (
        <button
          type="button"
          onClick={onOpenQuickPopup}
          title="ColorOS 17.0 Fluid Cloud — Tap for Quick Input Popup [F4]"
          className="gd-coloros-capsule-live flex shrink-0 items-center gap-1.5 px-2.5 sm:px-3 py-1 rounded-full bg-slate-950 text-white border border-white/15 font-mono-num text-[10px] sm:text-[11px] whitespace-nowrap shadow-md transition-transform active:scale-95"
        >
          <OsEditionMark edition="color_os" className="w-3 h-3 shrink-0" />
          <span className="font-bold text-white">{distinctDemandCount}D · {pendingRowCount}P</span>
          <span className="hidden xl:inline text-white/55" aria-hidden="true">·</span>
          <span className="hidden xl:inline text-emerald-300">{deskMode}</span>
        </button>
      ) : isWindowsOs ? (
        <button
          type="button"
          onClick={onOpenSpotlight}
          title="Windows 11 Search — Demands, Sheets & SAP T-Codes [Ctrl+K]"
          className={`hidden lg:flex shrink-0 items-center gap-2 px-3 py-1 w-44 xl:w-56 rounded-full border text-[11px] whitespace-nowrap transition-colors ${
            isLightShell
              ? 'bg-white border-slate-300 text-slate-600 hover:border-[#0078d4]'
              : 'bg-white/8 border-white/15 text-slate-300 hover:border-[#4cc2ff]/60'
          }`}
        >
          <Search className="w-3.5 h-3.5 text-[#4cc2ff] shrink-0" />
          <span className="truncate">Search apps &amp; T-codes…</span>
          <span className="hidden xl:inline ml-auto font-mono-num text-[9.5px] opacity-60">Ctrl+K</span>
        </button>
      ) : (
        <div className="hidden xl:flex shrink-0 items-center gap-2 text-[11px] opacity-70 font-mono-num whitespace-nowrap">
          <span>{deskMode}</span>
          <span aria-hidden="true">·</span>
          <span>{distinctDemandCount} Demands</span>
          <span aria-hidden="true">·</span>
          <span>{pendingRowCount} Pending</span>
          <span aria-hidden="true">·</span>
          <span>{archiveRowCount} Archive</span>
        </div>
      )}

      {/* Zone 3: Edition System Tray, Mode Switchers & Clock */}
      <div className="flex items-center gap-1 shrink-0">
        {isColorOs && (
          <div
            className="hidden md:inline-flex items-center gap-1.5 px-2 py-0.5 rounded-full bg-current/8 text-[10px] font-mono-num font-bold opacity-90"
            title={
              battery.supported && battery.level !== null
                ? `${isOnline ? 'Online' : 'Offline'} · Battery ${battery.level}%${battery.charging ? ' (Charging)' : ''}`
                : isOnline
                ? 'Online'
                : 'Offline'
            }
          >
            {isOnline ? (
              <Wifi className="w-3 h-3 text-[#00a884]" />
            ) : (
              <WifiOff className="w-3 h-3 text-rose-500" />
            )}
            {battery.supported && battery.level !== null && (
              <span className={`inline-flex items-center gap-0.5 px-1 rounded bg-current/10 ${isLowBattery && !battery.charging ? 'text-rose-500' : ''}`}>
                <BatteryIcon className={`w-3 h-3 ${batteryIconColor}`} />
                <span>{battery.level}%</span>
              </span>
            )}
          </div>
        )}

        <button
          type="button"
          onClick={onOpenQuickPopup}
          title="Quick Input Popup Window [F4]"
          className={`hidden sm:inline-flex items-center gap-1 px-1.5 xl:px-2 py-0.5 ${
            isColorOs
              ? 'rounded-full bg-[#00a884] hover:bg-[#0d9488]'
              : isAppleOs
              ? 'rounded-md bg-[#007aff] hover:bg-[#0062cc]'
              : 'rounded-[4px] bg-[#0078d4] hover:bg-[#005a9e]'
          } text-white text-[11px] font-semibold whitespace-nowrap transition-colors`}
        >
          <Plus className="w-3 h-3" />
          <span className="hidden xl:inline">Quick</span>
        </button>

        {onOpenRemoteBot && (
          <button
            type="button"
            onClick={onOpenRemoteBot}
            title="Phone ↔ PC Remote SAP Bot Control"
            className={`relative inline-flex items-center gap-1 px-2 py-0.5 ${
              isColorOs
                ? 'rounded-full'
                : isAppleOs
                ? 'rounded-md'
                : 'rounded-[4px]'
            } ${
              remoteBotRunning
                ? 'bg-emerald-600 hover:bg-emerald-500 text-white'
                : remotePcOnline
                ? 'bg-emerald-500/90 hover:bg-emerald-600 text-white'
                : 'bg-indigo-600 hover:bg-indigo-500 text-white'
            } text-[11px] font-bold whitespace-nowrap transition-colors shadow-xs`}
          >
            <Bot className="w-3.5 h-3.5 shrink-0" />
            <span>Bot</span>
            {remoteBotRunning && (
              <span className="w-1.5 h-1.5 rounded-full bg-white animate-ping" />
            )}
          </button>
        )}

        {!isWindowsOs && (
          <button
            type="button"
            onClick={onOpenSpotlight}
            title="Spotlight Search & T-Codes [Ctrl+K]"
            className={`hidden xl:inline-flex items-center gap-1 px-1.5 2xl:px-2 py-1 ${isColorOs ? 'rounded-full' : 'rounded-md'} text-[11px] font-medium whitespace-nowrap transition-colors ${menuHover}`}
          >
            <Search className="w-3.5 h-3.5" />
            <span className="hidden 2xl:inline">{isAppleOs ? 'Spotlight' : 'Find'}</span>
          </button>
        )}

        <div className="hidden lg:inline-flex items-center">
          <PWAInstallButton brandName={appBrandTitle} compactOs />
        </div>

        <div className="hidden xl:flex items-center">
          <OfflineIndicator />
        </div>
        <div className="hidden xl:flex items-center">
          <SoundControlsPopover />
        </div>

        <button
          type="button"
          onClick={onOpenAuthModal}
          title="User Account & Role"
          className={`hidden 2xl:inline-flex items-center gap-1 px-2 py-1 ${
            isColorOs ? 'rounded-full' : isWindowsOs ? 'rounded-[4px]' : 'rounded-md'
          } text-[11px] font-medium whitespace-nowrap transition-colors ${menuHover}`}
        >
          {userDisplayName ? <UserCheck className="w-3.5 h-3.5 text-sky-400" /> : <KeyRound className="w-3.5 h-3.5" />}
          <span className="truncate max-w-[85px]">{userDisplayName || 'Account'}</span>
          {userDisplayName && (
            <span className="text-[9.5px] font-mono-num opacity-70">
              {isCurrentUserAdmin ? 'ADMIN' : userRoleLabel}
            </span>
          )}
        </button>

        {/* Quick 1-click Switchers: Apple macOS / ColorOS 15 / Win 11 (+ SAP/Excel/Normal xl+) */}
        <div className="flex items-center gap-1 pl-1 border-l border-current/15">
          <div
            className={`hidden sm:inline-flex items-center p-0.5 ${
              isWindowsOs ? 'rounded-[4px]' : 'rounded-full'
            } border ${
              isLightShell ? 'bg-slate-200/75 border-slate-300' : 'bg-white/10 border-white/15'
            }`}
            title="Switch OS Edition: macOS / ColorOS 17 / Windows 11"
          >
            {OS_EDITIONS.map((ed) => {
              const active = osEdition === ed.id;
              return (
                <button
                  key={ed.id}
                  type="button"
                  onClick={() => onChangeOsEdition(ed.id)}
                  title={`Switch to ${ed.label}`}
                  className={`inline-flex items-center gap-1 px-1.5 py-0.5 ${
                    isWindowsOs ? 'rounded-[3px]' : 'rounded-full'
                  } text-[10px] font-bold whitespace-nowrap transition-all ${
                    active ? 'text-white shadow-xs' : 'opacity-75 hover:opacity-100'
                  }`}
                  style={active ? { backgroundColor: ed.accentHex } : undefined}
                >
                  <OsEditionMark edition={ed.id} className="w-2.5 h-2.5 shrink-0" />
                  <span className="hidden lg:inline">{ed.shortLabel}</span>
                </button>
              );
            })}
          </div>
          <div className="hidden xl:inline-flex items-center gap-1">
            <button
              type="button"
              onClick={onSwitchToSapMode}
              title="Switch to SAP Latest Mode [F8]"
              className={`px-2 py-0.5 ${isColorOs ? 'rounded-full' : 'rounded-[4px]'} text-[11px] font-bold bg-[#0070f2] hover:bg-[#0057c2] text-white whitespace-nowrap transition-colors`}
            >
              SAP
            </button>
            <button
              type="button"
              onClick={onSwitchToExcelMode}
              title="Switch to Excel View Mode [Ctrl+Alt+X]"
              className={`px-2 py-0.5 ${isColorOs ? 'rounded-full' : 'rounded-[4px]'} text-[11px] font-bold bg-[#217346] hover:bg-[#185c37] text-white whitespace-nowrap transition-colors`}
            >
              Excel
            </button>
            <button
              type="button"
              onClick={onExitOsMode}
              title="Switch to Normal Standard View [Ctrl+Alt+O]"
              className={`px-2 py-0.5 ${isColorOs ? 'rounded-full' : 'rounded-[4px]'} text-[11px] font-semibold border whitespace-nowrap transition-colors ${
                isLightShell
                  ? 'bg-white border-slate-300 text-slate-800 hover:bg-slate-100'
                  : 'bg-white/10 border-white/20 text-white hover:bg-white/20'
              }`}
            >
              Normal
            </button>
          </div>
        </div>

        {/* OS Notification Center Trigger */}
        <button
          type="button"
          onClick={() => {
            setOpenMenu(null);
            setControlCenterOpen(false);
            onCloseStartMenu();
            setNotificationsOpen((v) => !v);
          }}
          title={
            isDndActive
              ? 'OS Notifications (Do Not Disturb ON)'
              : 'OS Notifications & Dispatch Alerts'
          }
          aria-label="OS Notification Center"
          className={`relative inline-flex items-center gap-1 px-1.5 py-1 ${
            isColorOs ? 'rounded-full' : isWindowsOs ? 'rounded-[4px]' : 'rounded-md'
          } text-[11px] font-medium whitespace-nowrap transition-colors ${
            notificationsOpen ? menuActive : menuHover
          }`}
        >
          {isDndActive ? (
            <BellOff className="w-3.5 h-3.5 text-indigo-400" />
          ) : (
            <Bell className="w-3.5 h-3.5" />
          )}
          {notificationCount > 0 && !isDndActive && (
            <span
              className={`px-1 rounded-full text-[9px] font-mono-num font-bold leading-4 ${
                hasAuditError ? 'bg-rose-600 text-white' : 'bg-amber-500 text-slate-950'
              }`}
            >
              {notificationCount}
            </span>
          )}
        </button>

        {/* Native Edition Control Center Trigger */}
        <button
          type="button"
          onClick={() => {
            setOpenMenu(null);
            setNotificationsOpen(false);
            onCloseStartMenu();
            setControlCenterOpen((v) => !v);
          }}
          title={
            isAppleOs
              ? 'Open macOS Control Center'
              : isColorOs
              ? 'Open ColorOS Quick Settings'
              : 'Open Windows 11 Quick Settings'
          }
          className={`relative inline-flex items-center gap-1 px-1.5 sm:px-2 py-1 ${
            isColorOs ? 'rounded-full' : isWindowsOs ? 'rounded-[4px]' : 'rounded-md'
          } text-[11px] font-medium whitespace-nowrap transition-colors ${
            controlCenterOpen ? menuActive : menuHover
          }`}
        >
          {isWindowsOs ? (
            <span className="inline-flex items-center gap-1">
              <Wifi className="w-3 h-3" />
              <Volume2 className="w-3 h-3" />
            </span>
          ) : (
            <OsControlCenterGlyph edition={osEdition} className="w-3.5 h-3.5" />
          )}
        </button>

        {/* OS Settings, Lock & Power (Lock always visible even on mobile!) */}
        <button
          type="button"
          onClick={() => {
            setOpenMenu(null);
            setControlCenterOpen(false);
            onCloseStartMenu();
            onOpenOsSettings();
          }}
          title={`Open ${editionMeta.shortLabel} Settings`}
          aria-label="OS Settings"
          className={`hidden sm:inline-flex p-1.5 ${isColorOs ? 'rounded-full' : isWindowsOs ? 'rounded-[4px]' : 'rounded-md'} transition-colors ${menuHover}`}
        >
          <Settings className="w-3.5 h-3.5" />
        </button>

        <button
          type="button"
          onClick={() => {
            setOpenMenu(null);
            setControlCenterOpen(false);
            onCloseStartMenu();
            onLockOsScreen();
          }}
          title="Quick Lock OS Screen [Alt+L / Ctrl+Shift+L]"
          aria-label="Lock Screen"
          className={`inline-flex p-1.5 ${isColorOs ? 'rounded-full' : isWindowsOs ? 'rounded-[4px]' : 'rounded-md'} transition-colors ${menuHover}`}
        >
          <Lock className="w-3.5 h-3.5 text-sky-400" />
        </button>

        <button
          type="button"
          onClick={() => {
            setOpenMenu(null);
            setControlCenterOpen(false);
            onCloseStartMenu();
            onOpenPowerMenu();
          }}
          title="Power Off / Restart / Lock Menu"
          aria-label="Power Menu"
          className={`p-1.5 ${isColorOs ? 'rounded-full' : isWindowsOs ? 'rounded-[4px]' : 'rounded-md'} bg-rose-500/15 hover:bg-rose-600 text-rose-400 hover:text-white transition-colors`}
        >
          <Power className="w-3.5 h-3.5" />
        </button>

        {/* Native OS Clock + Live Battery */}
        {isAppleOs && (
          <div className="hidden lg:flex items-center gap-1.5 pl-1 font-mono-num text-[11px] opacity-90 whitespace-nowrap">
            {battery.supported && battery.level !== null && (
              <span
                className="inline-flex items-center gap-0.5 pr-1 border-r border-current/15"
                title={`Battery ${battery.level}%${battery.charging ? ' (Charging)' : ''}`}
              >
                <BatteryIcon className={`w-3.5 h-3.5 ${batteryIconColor}`} />
                <span className="text-[10px]">{battery.level}%</span>
              </span>
            )}
            <span>{dateLabel}</span>
            <span className="font-semibold">{timeLabel}</span>
          </div>
        )}
        {isWindowsOs && (
          <div className="hidden lg:flex items-center gap-1.5 pl-1 font-mono-num text-[10px] opacity-90 whitespace-nowrap">
            {battery.supported && battery.level !== null && (
              <span
                className="inline-flex items-center gap-0.5"
                title={`Battery ${battery.level}%${battery.charging ? ' (Charging)' : ''}`}
              >
                <BatteryIcon className={`w-3.5 h-3.5 ${batteryIconColor}`} />
                <span>{battery.level}%</span>
              </span>
            )}
            <div className="flex flex-col items-end leading-tight">
              <span className="font-semibold">{timeLabel}</span>
              <span className="opacity-70 text-[9px]">{winDateLabel}</span>
            </div>
          </div>
        )}
      </div>

      {/* Native OS Notification Center Drawer */}
      {notificationsOpen && (
        <div
          className={`gd-os-popover-enter fixed top-10 right-2.5 z-50 w-[332px] max-w-[calc(100vw-20px)] max-h-[calc(100vh-3.5rem)] overflow-y-auto ${
            isColorOs ? 'rounded-[26px]' : isAppleOs ? 'rounded-[20px]' : 'rounded-lg'
          } border backdrop-blur-2xl p-3 space-y-2 text-xs ${dropdownClass}`}
        >
          <div className="flex items-center justify-between gap-2 pb-1.5 border-b border-current/10">
            <div className="flex items-center gap-2 min-w-0">
              {isDndActive ? (
                <BellOff className="w-3.5 h-3.5 text-indigo-400 shrink-0" />
              ) : (
                <Bell className="w-3.5 h-3.5 shrink-0" style={{ color: editionMeta.accentHex }} />
              )}
              <span className="font-display font-bold text-xs truncate">
                {isAppleOs
                  ? 'macOS Notification Center'
                  : isColorOs
                  ? 'ColorOS Alerts & Feed'
                  : 'Windows 11 Action Center'}
              </span>
            </div>
            <div className="flex items-center gap-1 shrink-0">
              {advanceSettings && onChangeAdvanceSettings && (
                <button
                  type="button"
                  onClick={() =>
                    onChangeAdvanceSettings({
                      ...advanceSettings,
                      doNotDisturb: !advanceSettings.doNotDisturb,
                    })
                  }
                  className={`px-2 py-0.5 rounded-full text-[10px] font-bold border transition-colors ${
                    isDndActive
                      ? 'bg-indigo-500 text-white border-indigo-500'
                      : `${dividerClass} ${itemHoverClass}`
                  }`}
                >
                  {isDndActive ? 'DND ON' : 'DND'}
                </button>
              )}
              <button
                type="button"
                onClick={() => setNotificationsOpen(false)}
                className="p-1 rounded-full hover:bg-current/10"
                aria-label="Close notifications"
              >
                <X className="w-3.5 h-3.5" />
              </button>
            </div>
          </div>

          <div className="space-y-1.5">
            <button
              type="button"
              onClick={() => {
                setNotificationsOpen(false);
                onOpenDailyAudit();
              }}
              className={`w-full p-2.5 ${isColorOs ? 'rounded-2xl' : 'rounded-xl'} border text-left flex items-center justify-between gap-2 ${
                hasAuditError
                  ? 'border-rose-500/35 bg-rose-500/10'
                  : auditIssueCount > 0
                  ? 'border-amber-500/35 bg-amber-500/10'
                  : 'border-emerald-500/30 bg-emerald-500/10'
              }`}
            >
              <div className="flex items-center gap-2 min-w-0">
                <ShieldCheck
                  className={`w-4 h-4 shrink-0 ${
                    hasAuditError ? 'text-rose-500' : auditIssueCount > 0 ? 'text-amber-500' : 'text-emerald-500'
                  }`}
                />
                <div className="min-w-0">
                  <div className="font-semibold truncate">Daily Dispatch Audit</div>
                  <div className="text-[10.5px] opacity-75 truncate">
                    {auditIssueCount === 0
                      ? 'All dispatch checks clear'
                      : `${auditIssueCount} item(s) need verification`}
                  </div>
                </div>
              </div>
              <span className="font-mono-num font-bold text-[11px]">{auditIssueCount}</span>
            </button>

            <button
              type="button"
              onClick={() => {
                setNotificationsOpen(false);
                onSelectTab('cleaned_data');
              }}
              className={`w-full p-2.5 ${isColorOs ? 'rounded-2xl' : 'rounded-xl'} border ${dividerClass} ${itemHoverClass} text-left flex items-center justify-between gap-2`}
            >
              <div className="flex items-center gap-2 min-w-0">
                <Package className="w-4 h-4 text-sky-500 shrink-0" />
                <div className="min-w-0">
                  <div className="font-semibold truncate">Pending SAP Orders Queue</div>
                  <div className="text-[10.5px] opacity-70 truncate">
                    {distinctDemandCount} Active Demands · {archiveRowCount} Archive
                  </div>
                </div>
              </div>
              <span className="font-mono-num font-bold text-[11px]">{pendingRowCount}</span>
            </button>

            {watchNeedsResume && (
              <button
                type="button"
                onClick={() => {
                  setNotificationsOpen(false);
                  onResumeWatchPermission();
                }}
                className={`w-full p-2.5 ${isColorOs ? 'rounded-2xl' : 'rounded-xl'} border border-amber-500/35 bg-amber-500/10 text-left flex items-center justify-between gap-2`}
              >
                <div className="flex items-center gap-2 min-w-0">
                  <FolderSync className="w-4 h-4 text-amber-500 shrink-0" />
                  <div className="min-w-0">
                    <div className="font-semibold truncate">Watch Folder Permission Paused</div>
                    <div className="text-[10.5px] opacity-75 truncate">{watchFolderLabel || 'Tap to resume auto-sync'}</div>
                  </div>
                </div>
                <span className="text-[10px] font-bold text-amber-400">Resume</span>
              </button>
            )}

            <div className="grid grid-cols-2 gap-1.5 pt-0.5">
              <button
                type="button"
                onClick={() => {
                  setNotificationsOpen(false);
                  onOpenSkippedOrders();
                }}
                className={`py-1.5 px-2 ${isColorOs ? 'rounded-full' : 'rounded-lg'} border ${dividerClass} ${itemHoverClass} font-semibold flex items-center justify-center gap-1`}
              >
                <Archive className="w-3.5 h-3.5 text-amber-500" /> Skipped Orders
              </button>
              <button
                type="button"
                onClick={() => {
                  setNotificationsOpen(false);
                  onOpenEodWizard();
                }}
                className={`py-1.5 px-2 ${isColorOs ? 'rounded-full' : 'rounded-lg'} border ${dividerClass} ${itemHoverClass} font-semibold flex items-center justify-center gap-1`}
              >
                <CheckCircle2 className="w-3.5 h-3.5 text-emerald-500" /> EOD Wizard
              </button>
              {onOpenShiftNotes && (
                <button
                  type="button"
                  onClick={() => {
                    setNotificationsOpen(false);
                    onOpenShiftNotes();
                  }}
                  className={`py-1.5 px-2 ${isColorOs ? 'rounded-full' : 'rounded-lg'} border ${dividerClass} ${itemHoverClass} font-semibold flex items-center justify-center gap-1`}
                >
                  <StickyNote className="w-3.5 h-3.5 text-amber-400" />
                  <span>Notes ({shiftNotesCount})</span>
                </button>
              )}
              {onCopyShiftBrief && (
                <button
                  type="button"
                  onClick={handleTriggerCopyShiftBrief}
                  className={`py-1.5 px-2 ${isColorOs ? 'rounded-full' : 'rounded-lg'} border font-semibold flex items-center justify-center gap-1 transition-colors ${
                    briefCopied
                      ? 'bg-emerald-500 text-white border-emerald-500'
                      : `${dividerClass} ${itemHoverClass}`
                  }`}
                >
                  <ClipboardCheck className="w-3.5 h-3.5" />
                  <span>{briefCopied ? 'Copied!' : 'Shift Brief'}</span>
                </button>
              )}
            </div>
          </div>
        </div>
      )}

      {/* Native Per-Edition Control Center Flyout */}
      {controlCenterOpen && (
        <div
          className={`gd-os-popover-enter fixed top-10 right-2.5 z-50 w-[348px] max-w-[calc(100vw-20px)] max-h-[calc(100vh-3.5rem)] overflow-y-auto ${
            isColorOs ? 'rounded-[26px]' : isAppleOs ? 'rounded-[22px]' : 'rounded-xl'
          } border backdrop-blur-2xl p-3 space-y-2.5 text-xs ${dropdownClass}`}
        >
          {/* Control Center Header */}
          <div className="flex items-center justify-between gap-2 pb-2 border-b border-current/10">
            <div className="flex items-center gap-2 min-w-0">
              <OsNativeAppIcon edition={osEdition} color={editionMeta.accentHex} sizeClass="w-7 h-7">
                <OsEditionMark edition={osEdition} className="w-4 h-4" />
              </OsNativeAppIcon>
              <div className="min-w-0">
                <div className="font-display font-bold text-xs truncate">
                  {isAppleOs
                    ? 'macOS Control Center'
                    : isColorOs
                    ? 'ColorOS Quick Settings'
                    : 'Windows 11 Quick Settings'}
                </div>
                <div className="text-[10px] opacity-65 font-mono-num truncate">
                  {deskMode} · {uiScalePct}% · {tableDensity === 'compact' ? 'Compact' : 'Comfort'}
                </div>
              </div>
            </div>
            <button
              type="button"
              onClick={() => setControlCenterOpen(false)}
              className="p-1 rounded-full hover:bg-current/10"
              aria-label="Close control center"
            >
              <X className="w-3.5 h-3.5" />
            </button>
          </div>

          {/* OS Edition Switcher */}
          <div className={`p-2 ${isColorOs ? 'rounded-2xl' : 'rounded-xl'} border border-current/10 bg-current/5 space-y-1.5`}>
            <div className="text-[10.5px] font-semibold opacity-70">Switch OS Look &amp; Feel</div>
            <div className="grid grid-cols-3 gap-1">
              {OS_EDITIONS.map((ed) => {
                const active = osEdition === ed.id;
                return (
                  <button
                    key={ed.id}
                    type="button"
                    onClick={() => onChangeOsEdition(ed.id)}
                    className={`py-1.5 px-1.5 ${
                      isColorOs ? 'rounded-full' : 'rounded-lg'
                    } text-[10.5px] font-bold border inline-flex items-center justify-center gap-1 transition-all ${
                      active ? 'text-white shadow-xs' : `${dividerClass} ${itemHoverClass}`
                    }`}
                    style={
                      active
                        ? { backgroundColor: ed.accentHex, borderColor: ed.accentHex }
                        : undefined
                    }
                  >
                    <OsEditionMark edition={ed.id} className="w-3 h-3 shrink-0" />
                    <span>{ed.shortLabel}</span>
                  </button>
                );
              })}
            </div>
          </div>

          {/* Bento Quick Toggles (macOS Bento vs ColorOS Circular Tiles vs Win11 Rectangles) */}
          {isAppleOs ? (
            <div className="grid grid-cols-2 gap-2">
              <div className="p-2 rounded-2xl border border-current/10 bg-current/5 space-y-1.5">
                <div className="text-[10px] font-semibold opacity-65">Active Desk</div>
                <div className="grid grid-cols-3 gap-1">
                  {(['BILLING', 'GODOWN', 'GATE'] as DeskMode[]).map((modeId) => (
                    <button
                      key={modeId}
                      type="button"
                      onClick={() => onSelectDeskMode(modeId)}
                      className={`py-1 rounded-lg text-[9.5px] font-bold transition-colors ${
                        deskMode === modeId
                          ? 'bg-[#007aff] text-white'
                          : 'bg-current/10 opacity-75 hover:opacity-100'
                      }`}
                    >
                      {modeId.slice(0, 4)}
                    </button>
                  ))}
                </div>
                <button
                  type="button"
                  onClick={() => {
                    setControlCenterOpen(false);
                    onOpenCloudModal();
                  }}
                  className="w-full px-2 py-1 rounded-xl bg-current/10 hover:bg-current/15 flex items-center justify-between text-[10.5px] font-semibold"
                >
                  <span className="flex items-center gap-1">
                    <Cloud className="w-3 h-3 text-sky-400" /> Cloud
                  </span>
                  <span className="font-mono-num opacity-75">
                    {cloudWorkspace ? cloudWorkspace.joinCode : 'Setup'}
                  </span>
                </button>
              </div>

              <div className="grid grid-cols-2 gap-1.5">
                {[
                  { label: 'Flex Bar', icon: SlidersHorizontal, on: flexToolbarOpen, run: onToggleFlexToolbar },
                  { label: 'SAP Strip', icon: ClipboardList, on: showSapStrip, run: onToggleSapStrip },
                  { label: 'Calc', icon: Calculator, on: showCalcWidget, run: onToggleCalcWidget },
                  { label: tableDensity === 'compact' ? 'Compact' : 'Comfort', icon: Grid3X3, on: tableDensity === 'compact', run: onToggleDensity },
                ].map((tile) => {
                  const TileIcon = tile.icon;
                  return (
                    <button
                      key={tile.label}
                      type="button"
                      onClick={tile.run}
                      className={`p-2 rounded-2xl border flex flex-col items-start justify-between transition-all ${
                        tile.on
                          ? 'bg-[#007aff] border-[#007aff] text-white'
                          : 'border-current/10 bg-current/5 hover:bg-current/10'
                      }`}
                    >
                      <TileIcon className="w-3.5 h-3.5" />
                      <span className="text-[10px] font-bold truncate w-full text-left mt-1">
                        {tile.label}
                      </span>
                    </button>
                  );
                })}
              </div>
            </div>
          ) : isColorOs ? (
            <div className="space-y-2">
              <div className="grid grid-cols-3 gap-1.5">
                {(['BILLING', 'GODOWN', 'GATE'] as DeskMode[]).map((modeId) => (
                  <button
                    key={modeId}
                    type="button"
                    onClick={() => onSelectDeskMode(modeId)}
                    className={`py-1.5 rounded-full text-[11px] font-bold border transition-all ${
                      deskMode === modeId
                        ? 'bg-[#00a884] text-white border-[#00a884] shadow-xs'
                        : `${dividerClass} ${itemHoverClass}`
                    }`}
                  >
                    {modeId}
                  </button>
                ))}
              </div>
              <div className="grid grid-cols-4 gap-2 pt-0.5">
                {[
                  { label: 'Density', icon: Grid3X3, on: tableDensity === 'compact', run: onToggleDensity },
                  { label: 'Flex Bar', icon: SlidersHorizontal, on: flexToolbarOpen, run: onToggleFlexToolbar },
                  { label: 'SAP Bar', icon: ClipboardList, on: showSapStrip, run: onToggleSapStrip },
                  { label: 'Calc', icon: Calculator, on: showCalcWidget, run: onToggleCalcWidget },
                ].map((tile) => {
                  const TileIcon = tile.icon;
                  return (
                    <button
                      key={tile.label}
                      type="button"
                      onClick={tile.run}
                      className="flex flex-col items-center gap-1 group"
                    >
                      <span
                        className={`w-10 h-10 rounded-full flex items-center justify-center transition-all ${
                          tile.on
                            ? 'bg-gradient-to-br from-[#00a884] to-[#0ea5e9] text-white shadow-md'
                            : 'bg-current/10 hover:bg-current/20'
                        }`}
                      >
                        <TileIcon className="w-4 h-4" />
                      </span>
                      <span className="text-[10px] font-semibold opacity-85 truncate max-w-full">
                        {tile.label}
                      </span>
                    </button>
                  );
                })}
              </div>
            </div>
          ) : (
            <div className="space-y-2">
              <div className="grid grid-cols-3 gap-1">
                {(['BILLING', 'GODOWN', 'GATE'] as DeskMode[]).map((modeId) => (
                  <button
                    key={modeId}
                    type="button"
                    onClick={() => onSelectDeskMode(modeId)}
                    className={`py-1.5 rounded-md text-[11px] font-bold border transition-colors ${
                      deskMode === modeId
                        ? 'bg-[#0078d4] text-white border-[#0078d4]'
                        : `${dividerClass} ${itemHoverClass}`
                    }`}
                  >
                    {modeId}
                  </button>
                ))}
              </div>
              <div className="grid grid-cols-3 gap-1.5 text-[10.5px]">
                {[
                  { label: tableDensity === 'compact' ? 'Compact' : 'Comfort', icon: Grid3X3, on: tableDensity === 'compact', run: onToggleDensity },
                  { label: 'Flex Bar', icon: SlidersHorizontal, on: flexToolbarOpen, run: onToggleFlexToolbar },
                  { label: 'SAP Strip', icon: ClipboardList, on: showSapStrip, run: onToggleSapStrip },
                  { label: 'Freight Calc', icon: Calculator, on: showCalcWidget, run: onToggleCalcWidget },
                  {
                    label: `Audit (${auditIssueCount})`,
                    icon: ShieldCheck,
                    on: auditIssueCount === 0,
                    run: () => {
                      setControlCenterOpen(false);
                      onOpenDailyAudit();
                    },
                  },
                  {
                    label: cloudWorkspace ? cloudWorkspace.joinCode : 'Cloud',
                    icon: Cloud,
                    on: Boolean(cloudWorkspace),
                    run: () => {
                      setControlCenterOpen(false);
                      onOpenCloudModal();
                    },
                  },
                ].map((tile) => {
                  const TileIcon = tile.icon;
                  return (
                    <button
                      key={tile.label}
                      type="button"
                      onClick={tile.run}
                      className={`p-2 rounded-lg border flex flex-col items-start gap-1.5 font-semibold transition-colors ${
                        tile.on
                          ? 'bg-[#0078d4] border-[#0078d4] text-white'
                          : `${dividerClass} ${itemHoverClass}`
                      }`}
                    >
                      <TileIcon className="w-3.5 h-3.5" />
                      <span className="truncate w-full text-left">{tile.label}</span>
                    </button>
                  );
                })}
              </div>
            </div>
          )}

          {/* Display Scale Bar */}
          <div className={`px-2.5 py-2 ${isColorOs ? 'rounded-2xl' : 'rounded-xl'} border border-current/12 bg-current/5 flex items-center justify-between gap-2`}>
            <span className="text-[11px] font-semibold">Display ({uiScalePct}%)</span>
            <div className="flex items-center gap-1">
              <button
                type="button"
                onClick={() => onAdjustZoom(-5)}
                className={`p-1 ${isColorOs ? 'rounded-full' : 'rounded-md'} border ${dividerClass} ${itemHoverClass}`}
                aria-label="Zoom out"
              >
                <ZoomOut className="w-3 h-3" />
              </button>
              <button
                type="button"
                onClick={onResetZoom100}
                className={`px-2 py-0.5 ${isColorOs ? 'rounded-full' : 'rounded-md'} border text-[10px] font-mono-num ${dividerClass} ${itemHoverClass}`}
              >
                100%
              </button>
              <button
                type="button"
                onClick={() => onAdjustZoom(5)}
                className={`p-1 ${isColorOs ? 'rounded-full' : 'rounded-md'} border ${dividerClass} ${itemHoverClass}`}
                aria-label="Zoom in"
              >
                <ZoomIn className="w-3 h-3" />
              </button>
              <button
                type="button"
                onClick={() => {
                  setControlCenterOpen(false);
                  onApplyLaptopComfort();
                }}
                className={`px-2 py-0.5 ${isColorOs ? 'rounded-full' : 'rounded-md'} border text-[10px] font-semibold ${dividerClass} ${itemHoverClass}`}
              >
                Fit
              </button>
            </div>
          </div>

          {/* Advance OS Quick Controls (Auto-Lock, Night Light & Edition-Specific Action) */}
          {advanceSettings && onChangeAdvanceSettings && (
            <div className={`p-2 ${isColorOs ? 'rounded-2xl' : 'rounded-xl'} border border-current/10 bg-current/5 space-y-1.5`}>
              <div className="flex items-center justify-between text-[10.5px] font-semibold opacity-75">
                <span>{editionMeta.shortLabel} Advance</span>
                <button
                  type="button"
                  onClick={() => {
                    const order: AutoLockMinutes[] = [0, 1, 2, 5, 15];
                    const idx = order.indexOf(advanceSettings.autoLockMinutes);
                    const nextMins = order[(idx + 1) % order.length];
                    onChangeAdvanceSettings({ ...advanceSettings, autoLockMinutes: nextMins });
                  }}
                  className="inline-flex items-center gap-1 font-mono-num hover:underline"
                  style={{ color: editionMeta.accentHex }}
                  title="Tap to cycle Auto-Lock idle timer"
                >
                  <Clock className="w-3 h-3" />
                  <span>
                    {advanceSettings.autoLockMinutes === 0
                      ? 'Auto-Lock Off'
                      : `Auto ${advanceSettings.autoLockMinutes}m`}
                  </span>
                </button>
              </div>
              <div className="grid grid-cols-2 gap-1.5">
                <button
                  type="button"
                  onClick={() =>
                    onChangeAdvanceSettings({
                      ...advanceSettings,
                      nightLight: !advanceSettings.nightLight,
                    })
                  }
                  className={`py-1.5 px-2 ${
                    isColorOs ? 'rounded-full' : 'rounded-lg'
                  } border text-[10.5px] font-semibold flex items-center justify-center gap-1.5 transition-colors ${
                    advanceSettings.nightLight
                      ? 'bg-amber-500 text-slate-950 border-amber-500'
                      : `${dividerClass} ${itemHoverClass}`
                  }`}
                >
                  <Eye className="w-3 h-3" />
                  <span>Night Light</span>
                </button>

                {isAppleOs ? (
                  <button
                    type="button"
                    onClick={() =>
                      onChangeAdvanceSettings({
                        ...advanceSettings,
                        macStageManager: !advanceSettings.macStageManager,
                      })
                    }
                    className={`py-1.5 px-2 rounded-lg border text-[10.5px] font-semibold flex items-center justify-center gap-1.5 transition-colors ${
                      advanceSettings.macStageManager
                        ? 'bg-[#007aff] text-white border-[#007aff]'
                        : `${dividerClass} ${itemHoverClass}`
                    }`}
                  >
                    <PanelLeft className="w-3 h-3" />
                    <span>Stage Manager</span>
                  </button>
                ) : isColorOs ? (
                  <button
                    type="button"
                    onClick={() =>
                      onChangeAdvanceSettings({
                        ...advanceSettings,
                        colorOsPerformanceMode:
                          advanceSettings.colorOsPerformanceMode === 'gt_boost'
                            ? 'power_saver'
                            : advanceSettings.colorOsPerformanceMode === 'power_saver'
                            ? 'balanced'
                            : 'gt_boost',
                      })
                    }
                    className={`py-1.5 px-2 rounded-full border text-[10.5px] font-semibold flex items-center justify-center gap-1.5 transition-colors ${
                      advanceSettings.colorOsPerformanceMode === 'gt_boost'
                        ? 'bg-[#00a884] text-white border-[#00a884]'
                        : advanceSettings.colorOsPerformanceMode === 'power_saver'
                        ? 'bg-amber-500 text-slate-950 border-amber-500'
                        : `${dividerClass} ${itemHoverClass}`
                    }`}
                  >
                    <Flame className="w-3 h-3" />
                    <span>
                      {advanceSettings.colorOsPerformanceMode === 'gt_boost'
                        ? 'GT Boost'
                        : advanceSettings.colorOsPerformanceMode === 'power_saver'
                        ? 'Power Saver'
                        : 'Balanced'}
                    </span>
                  </button>
                ) : (
                  <button
                    type="button"
                    onClick={() => {
                      setControlCenterOpen(false);
                      onOpenClipboardHistory?.();
                    }}
                    className={`py-1.5 px-2 rounded-lg border text-[10.5px] font-semibold flex items-center justify-center gap-1.5 transition-colors ${dividerClass} ${itemHoverClass}`}
                  >
                    <ClipboardPaste className="w-3 h-3 text-[#4cc2ff]" />
                    <span>Clipboard ({clipboardCount})</span>
                  </button>
                )}
              </div>
              <div className="grid grid-cols-3 gap-1.5">
                <button
                  type="button"
                  onClick={() =>
                    onChangeAdvanceSettings({
                      ...advanceSettings,
                      doNotDisturb: !advanceSettings.doNotDisturb,
                    })
                  }
                  className={`py-1.5 px-1.5 ${
                    isColorOs ? 'rounded-full' : 'rounded-lg'
                  } border text-[10px] font-semibold flex items-center justify-center gap-1 transition-colors ${
                    isDndActive
                      ? 'bg-indigo-500 text-white border-indigo-500'
                      : `${dividerClass} ${itemHoverClass}`
                  }`}
                >
                  <BellOff className="w-3 h-3 shrink-0" />
                  <span>{isDndActive ? 'DND On' : 'DND'}</span>
                </button>
                {onOpenShiftNotes && (
                  <button
                    type="button"
                    onClick={() => {
                      setControlCenterOpen(false);
                      onOpenShiftNotes();
                    }}
                    className={`py-1.5 px-1.5 ${
                      isColorOs ? 'rounded-full' : 'rounded-lg'
                    } border text-[10px] font-semibold flex items-center justify-center gap-1 transition-colors ${dividerClass} ${itemHoverClass}`}
                  >
                    <StickyNote className="w-3 h-3 text-amber-400 shrink-0" />
                    <span>Notes ({shiftNotesCount})</span>
                  </button>
                )}
                {onCopyShiftBrief && (
                  <button
                    type="button"
                    onClick={handleTriggerCopyShiftBrief}
                    className={`py-1.5 px-1.5 ${
                      isColorOs ? 'rounded-full' : 'rounded-lg'
                    } border text-[10px] font-semibold flex items-center justify-center gap-1 transition-colors ${
                      briefCopied
                        ? 'bg-emerald-500 text-white border-emerald-500'
                        : `${dividerClass} ${itemHoverClass}`
                    }`}
                  >
                    <ClipboardCheck className="w-3 h-3 shrink-0" />
                    <span>{briefCopied ? 'Copied!' : 'Brief'}</span>
                  </button>
                )}
              </div>
            </div>
          )}

          {/* Wallpaper Cards */}
          <div>
            <div className="text-[10.5px] font-semibold opacity-65 mb-1">Wallpaper Theme</div>
            <div className="grid grid-cols-3 gap-1">
              {OS_WALLPAPERS.map((wp) => (
                <button
                  key={wp.id}
                  type="button"
                  onClick={() => onChangeWallpaper(wp.id)}
                  className={`px-2 py-1 ${isColorOs ? 'rounded-full' : 'rounded-lg'} border text-left flex items-center gap-1.5 text-[10px] font-semibold transition-all ${
                    wallpaperId === wp.id
                      ? 'border-sky-500 bg-sky-500/15 ring-1 ring-sky-500/40'
                      : `${dividerClass} ${itemHoverClass}`
                  }`}
                >
                  <span
                    className={`w-3 h-3 ${isColorOs ? 'rounded-full' : 'rounded-sm'} border border-white/30 shrink-0`}
                    style={{ backgroundColor: wp.swatch }}
                  />
                  <span className="truncate">{wp.label.split(' (')[0]}</span>
                </button>
              ))}
            </div>
          </div>

          {/* Footer Bar: Undo + Settings / Lock / Power */}
          <div className="pt-1 border-t border-current/10 space-y-1.5">
            {undoSnapshots.length > 0 && (
              <button
                type="button"
                onClick={() => {
                  setControlCenterOpen(false);
                  onUndoSnapshot(undoSnapshots[0].id);
                }}
                className={`w-full px-2.5 py-1.5 ${isColorOs ? 'rounded-full' : 'rounded-lg'} border flex items-center justify-between text-[11px] ${dividerClass} ${itemHoverClass}`}
              >
                <span className="flex items-center gap-1.5 truncate">
                  <History className="w-3.5 h-3.5 text-amber-500 shrink-0" />
                  <span className="truncate">Undo: {undoSnapshots[0].label}</span>
                </span>
                <span className="font-mono-num text-[10px] opacity-65 shrink-0">Restore</span>
              </button>
            )}
            <div className="grid grid-cols-3 gap-1.5 pt-0.5">
              <button
                type="button"
                onClick={() => {
                  setControlCenterOpen(false);
                  onOpenOsSettings();
                }}
                className={`py-1.5 ${isColorOs ? 'rounded-full' : 'rounded-lg'} border flex items-center justify-center gap-1 text-[11px] font-semibold ${dividerClass} ${itemHoverClass}`}
              >
                <Settings className="w-3.5 h-3.5 text-sky-400" /> Settings
              </button>
              <button
                type="button"
                onClick={() => {
                  setControlCenterOpen(false);
                  onLockOsScreen();
                }}
                className={`py-1.5 ${isColorOs ? 'rounded-full' : 'rounded-lg'} border flex items-center justify-center gap-1 text-[11px] font-semibold ${dividerClass} ${itemHoverClass}`}
                title="Lock Screen [Alt+L / Ctrl+Shift+L]"
              >
                <Lock className="w-3.5 h-3.5 text-indigo-400" /> Lock
              </button>
              <button
                type="button"
                onClick={() => {
                  setControlCenterOpen(false);
                  onOpenPowerMenu();
                }}
                className={`py-1.5 ${isColorOs ? 'rounded-full' : 'rounded-lg'} border border-rose-500/35 bg-rose-500/10 hover:bg-rose-600 text-rose-400 hover:text-white flex items-center justify-center gap-1 text-[11px] font-semibold transition-colors`}
              >
                <Power className="w-3.5 h-3.5" /> Power
              </button>
            </div>
          </div>
        </div>
      )}

      {/* All-Apps OS Start Launcher Popover */}
      {startMenuOpen && (
        <OsStartLauncher
          navItems={navItems}
          activeTab={activeTab}
          getTabCountLabel={getTabCountLabel}
          onSelectTab={(id) => {
            onSelectTab(id);
            onCloseStartMenu();
          }}
          onClose={onCloseStartMenu}
          isLightShell={isLightShell}
          deskMode={deskMode}
          onSelectDeskMode={onSelectDeskMode}
          osEdition={osEdition}
          onChangeOsEdition={onChangeOsEdition}
          wallpaperId={wallpaperId}
          onChangeWallpaper={onChangeWallpaper}
          onOpenQuickPopup={onOpenQuickPopup}
          onImportPending={onImportPending}
          onOpenMultiSapDrop={onOpenMultiSapDrop}
          onOpenDailyAudit={onOpenDailyAudit}
          onOpenWatchFolder={watchNeedsResume ? onResumeWatchPermission : onOpenWatchFolder}
          onOpenCloudModal={onOpenCloudModal}
          onOpenBackupModal={onOpenBackupModal}
          onOpenOfflinePortable={onOpenOfflinePortable}
          onOpenThemeModal={onOpenThemeModal}
          onOpenOsSettings={onOpenOsSettings}
          onOpenPowerMenu={onOpenPowerMenu}
          onOpenRemoteBot={onOpenRemoteBot}
          remoteBotRunning={remoteBotRunning}
          onSwitchToSapMode={onSwitchToSapMode}
          onSwitchToExcelMode={onSwitchToExcelMode}
          onExitOsMode={onExitOsMode}
        />
      )}
    </header>
  );
};

interface OsStartLauncherProps {
  navItems: ExcelSheetNavItem[];
  activeTab: SheetTabId;
  getTabCountLabel: (id: SheetTabId) => string;
  onSelectTab: (id: SheetTabId) => void;
  onClose: () => void;
  isLightShell: boolean;
  deskMode: DeskMode;
  onSelectDeskMode: (mode: DeskMode) => void;
  osEdition: OsEditionId;
  onChangeOsEdition: (id: OsEditionId) => void;
  wallpaperId: OsWallpaperId;
  onChangeWallpaper: (id: OsWallpaperId) => void;
  onOpenQuickPopup: () => void;
  onImportPending: () => void;
  onOpenMultiSapDrop: () => void;
  onOpenDailyAudit: () => void;
  onOpenWatchFolder: () => void;
  onOpenCloudModal: () => void;
  onOpenBackupModal: () => void;
  onOpenOfflinePortable: () => void;
  onOpenThemeModal: () => void;
  onOpenOsSettings: () => void;
  onOpenPowerMenu: () => void;
  onOpenRemoteBot?: () => void;
  remoteBotRunning?: boolean;
  onSwitchToSapMode: () => void;
  onSwitchToExcelMode: () => void;
  onExitOsMode: () => void;
}

const OsStartLauncher: React.FC<OsStartLauncherProps> = ({
  navItems,
  activeTab,
  getTabCountLabel,
  onSelectTab,
  onClose,
  isLightShell,
  deskMode,
  onSelectDeskMode,
  osEdition,
  onChangeOsEdition,
  wallpaperId,
  onChangeWallpaper,
  onOpenQuickPopup,
  onImportPending,
  onOpenMultiSapDrop,
  onOpenDailyAudit,
  onOpenWatchFolder,
  onOpenCloudModal,
  onOpenBackupModal,
  onOpenOfflinePortable,
  onOpenThemeModal,
  onOpenOsSettings,
  onOpenPowerMenu,
  onOpenRemoteBot,
  remoteBotRunning = false,
  onSwitchToSapMode,
  onSwitchToExcelMode,
  onExitOsMode,
}) => {
  const [query, setQuery] = useState('');
  const boxRef = useRef<HTMLDivElement | null>(null);

  useEffect(() => {
    const onDown = (ev: MouseEvent) => {
      if (boxRef.current && !boxRef.current.contains(ev.target as Node)) {
        onClose();
      }
    };
    const onKey = (ev: KeyboardEvent) => {
      if (ev.key === 'Escape') onClose();
    };
    document.addEventListener('mousedown', onDown);
    document.addEventListener('keydown', onKey);
    return () => {
      document.removeEventListener('mousedown', onDown);
      document.removeEventListener('keydown', onKey);
    };
  }, [onClose]);

  const filteredItems = useMemo(() => {
    const q = query.trim().toLowerCase();
    if (!q) return navItems;
    return navItems.filter(
      (item) =>
        item.label.toLowerCase().includes(q) ||
        item.sheetCode.toLowerCase().includes(q) ||
        item.shortcut.toLowerCase().includes(q)
    );
  }, [navItems, query]);

  const isAppleOs = osEdition === 'apple_os';
  const isColorOs = osEdition === 'color_os';
  const isWindowsOs = osEdition === 'windows_os';
  const editionMeta = getOsEditionPreset(osEdition);

  const panelBg = isColorOs
    ? isLightShell
      ? 'bg-gradient-to-b from-white/96 to-[#eefaf7]/96 border-teal-200 text-slate-900 rounded-[30px]'
      : 'bg-gradient-to-b from-[#0b232a]/96 to-[#071920]/96 border-teal-400/25 text-slate-100 rounded-[30px]'
    : isAppleOs
    ? isLightShell
      ? 'bg-white/88 border-slate-300/80 text-slate-900 rounded-[24px]'
      : 'bg-slate-900/88 border-white/15 text-slate-100 rounded-[24px]'
    : isLightShell
    ? 'bg-[#f3f5f8]/97 border-slate-300 text-slate-900 rounded-lg'
    : 'bg-[#1b1f2a]/97 border-white/15 text-slate-100 rounded-lg';
  const tileBg = isLightShell
    ? 'bg-slate-50/90 hover:bg-sky-50 border-slate-200 text-slate-800'
    : 'bg-slate-800/65 hover:bg-slate-800 border-white/10 text-slate-100';

  const positionClass = isWindowsOs
    ? 'fixed bottom-14 left-1/2 -translate-x-1/2 w-[580px] max-w-[calc(100vw-20px)]'
    : isAppleOs
    ? 'fixed top-10 left-1/2 -translate-x-1/2 w-[580px] max-w-[calc(100vw-20px)]'
    : 'fixed top-12 left-2.5 right-2.5 sm:right-auto sm:w-[540px]';

  return (
    <div
      ref={boxRef}
      className={`gd-os-popover-enter ${positionClass} max-h-[82vh] flex flex-col border backdrop-blur-2xl shadow-2xl z-50 overflow-hidden ${panelBg}`}
    >
      {/* Edition Search Bar */}
      <div className="p-3 border-b border-current/10 flex items-center gap-2">
        <OsEditionMark edition={osEdition} className="w-4 h-4 shrink-0" />
        <div
          className={`flex-1 flex items-center gap-2 px-3 py-1.5 border ${
            isColorOs
              ? 'rounded-full border-teal-400/30 bg-current/5'
              : isAppleOs
              ? 'rounded-xl border-current/15 bg-current/5'
              : 'rounded-lg border-current/15 bg-current/5'
          }`}
        >
          <Search className="w-3.5 h-3.5 opacity-60 shrink-0" />
          <input
            type="text"
            value={query}
            onChange={(e) => setQuery(e.target.value)}
            placeholder={
              isAppleOs
                ? 'Launchpad — Search apps & sheets...'
                : isColorOs
                ? 'App Drawer — Search ColorOS modules...'
                : 'Type here to search Start apps & tools...'
            }
            autoFocus
            className="flex-1 bg-transparent text-xs outline-none placeholder:opacity-55"
          />
        </div>
        <button
          type="button"
          onClick={onClose}
          className="p-1.5 rounded-full hover:bg-current/10"
          aria-label="Close launcher"
        >
          <X className="w-3.5 h-3.5" />
        </button>
      </div>

      <div className="p-3 overflow-y-auto space-y-3">
        {/* Edition + Desk + Wallpaper Quick Bar */}
        <div className="flex flex-wrap items-center justify-between gap-2 text-[11px]">
          <div className="flex items-center gap-1">
            {OS_EDITIONS.map((ed) => (
              <button
                key={ed.id}
                type="button"
                onClick={() => onChangeOsEdition(ed.id)}
                className={`inline-flex items-center gap-1 px-2 py-0.5 rounded-full font-bold transition-colors ${
                  osEdition === ed.id ? 'text-white shadow-xs' : 'bg-current/10 opacity-80 hover:opacity-100'
                }`}
                style={osEdition === ed.id ? { backgroundColor: ed.accentHex } : undefined}
              >
                <OsEditionMark edition={ed.id} className="w-2.5 h-2.5" />
                <span>{ed.shortLabel}</span>
              </button>
            ))}
          </div>
          <div className="flex items-center gap-1">
            {(['BILLING', 'GODOWN', 'GATE'] as DeskMode[]).map((m) => (
              <button
                key={m}
                type="button"
                onClick={() => onSelectDeskMode(m)}
                className={`px-2 py-0.5 ${isColorOs ? 'rounded-full' : 'rounded-md'} font-semibold transition-colors ${
                  deskMode === m
                    ? 'text-white'
                    : 'bg-current/10 opacity-80 hover:opacity-100'
                }`}
                style={deskMode === m ? { backgroundColor: editionMeta.accentHex } : undefined}
              >
                {m}
              </button>
            ))}
          </div>
          <div className="flex items-center gap-1">
            {OS_WALLPAPERS.map((wp) => (
              <button
                key={wp.id}
                type="button"
                title={`Wallpaper: ${wp.label}`}
                onClick={() => onChangeWallpaper(wp.id)}
                className={`w-5 h-5 ${isColorOs ? 'rounded-full' : 'rounded-md'} border transition-transform ${
                  wallpaperId === wp.id ? 'border-sky-400 scale-110' : 'border-white/25 opacity-80'
                }`}
                style={{ backgroundColor: wp.swatch }}
              />
            ))}
          </div>
        </div>

        {/* Pinned Applications Grid (Squircle Launchpad vs ColorOS Grid vs Win11 Pinned) */}
        <div>
          <div className="text-[11px] font-semibold opacity-65 mb-2 flex items-center justify-between">
            <span>
              {isAppleOs
                ? 'Launchpad Applications'
                : isColorOs
                ? 'ColorOS App Drawer'
                : 'Pinned Applications'}
            </span>
            <span className="font-mono-num text-[10px] opacity-70">{filteredItems.length} apps</span>
          </div>
          <div
            className={
              isAppleOs || isColorOs
                ? 'grid grid-cols-3 sm:grid-cols-4 gap-2'
                : 'grid grid-cols-2 sm:grid-cols-3 gap-1.5'
            }
          >
            {filteredItems.map((item) => {
              const Icon = item.icon;
              const isActive = activeTab === item.id;
              const count = getTabCountLabel(item.id);
              const color = SHEET_TAB_COLORS[item.id] || editionMeta.accentHex;

              if (isAppleOs || isColorOs) {
                return (
                  <button
                    key={item.id}
                    type="button"
                    onClick={() => onSelectTab(item.id)}
                    className={`group p-2.5 ${
                      isColorOs ? 'rounded-2xl' : 'rounded-xl'
                    } border text-center flex flex-col items-center gap-1.5 transition-all ${
                      isActive
                        ? 'ring-2 bg-current/10'
                        : 'border-transparent hover:border-current/15 hover:bg-current/5'
                    }`}
                    style={
                      isActive
                        ? { borderColor: editionMeta.accentHex, boxShadow: `0 0 0 1px ${editionMeta.accentHex}` }
                        : undefined
                    }
                  >
                    <OsNativeAppIcon
                      edition={osEdition}
                      color={color}
                      sizeClass="w-11 h-11 group-hover:scale-105 transition-transform"
                    >
                      <Icon className="w-5 h-5" />
                    </OsNativeAppIcon>
                    <div className="w-full min-w-0">
                      <div className="text-[11px] font-semibold truncate">{item.label}</div>
                      <div className="text-[9.5px] opacity-65 font-mono-num truncate">
                        {count || item.shortcut}
                      </div>
                    </div>
                  </button>
                );
              }

              return (
                <button
                  key={item.id}
                  type="button"
                  onClick={() => onSelectTab(item.id)}
                  className={`p-2 rounded-lg border text-left flex items-center gap-2 transition-colors ${
                    isActive
                      ? 'bg-[#0078d4] text-white border-[#0078d4]'
                      : tileBg
                  }`}
                >
                  <OsNativeAppIcon edition={osEdition} color={color} sizeClass="w-7 h-7">
                    <Icon className="w-3.5 h-3.5" />
                  </OsNativeAppIcon>
                  <div className="min-w-0 flex-1">
                    <div className="text-[11.5px] font-semibold truncate">{item.label}</div>
                    <div className="text-[10px] opacity-70 font-mono-num truncate">
                      {count || item.shortcut}
                    </div>
                  </div>
                </button>
              );
            })}
          </div>
        </div>

        {/* Recommended / System Utilities */}
        <div>
          <div className="text-[11px] font-semibold opacity-65 mb-1.5">
            {isWindowsOs ? 'Recommended Utilities' : 'System Utilities'}
          </div>
          <div className="grid grid-cols-2 sm:grid-cols-4 gap-1.5 text-[11px]">
            {[
              ...(onOpenRemoteBot
                ? [{ label: remoteBotRunning ? 'Bot Running' : 'Remote Bot', icon: Bot, run: onOpenRemoteBot }]
                : []),
              { label: 'Quick Popup', icon: Layers, run: onOpenQuickPopup },
              { label: 'Import Excel', icon: Upload, run: onImportPending },
              { label: 'Multi-Drop', icon: Package, run: onOpenMultiSapDrop },
              { label: 'Daily Audit', icon: ShieldCheck, run: onOpenDailyAudit },
              { label: 'Watch Folder', icon: FolderSync, run: onOpenWatchFolder },
              { label: 'Cloud Sync', icon: Cloud, run: onOpenCloudModal },
              { label: 'Backups', icon: DatabaseBackup, run: onOpenBackupModal },
              { label: 'APK / Offline', icon: Laptop, run: onOpenOfflinePortable },
            ].map((u) => {
              const Icon = u.icon;
              return (
                <button
                  key={u.label}
                  type="button"
                  onClick={() => {
                    onClose();
                    u.run();
                  }}
                  className={`px-2 py-1.5 ${
                    isColorOs ? 'rounded-full' : 'rounded-lg'
                  } border flex items-center gap-1.5 font-medium truncate ${tileBg}`}
                >
                  <Icon className="w-3.5 h-3.5 shrink-0" style={{ color: editionMeta.accentHex }} />
                  <span className="truncate">{u.label}</span>
                </button>
              );
            })}
          </div>
        </div>
      </div>

      <div className="px-3 py-2 border-t border-current/10 bg-current/5 flex flex-wrap items-center justify-between gap-2 text-[11px]">
        <div className="flex items-center gap-2">
          <button
            type="button"
            onClick={() => {
              onClose();
              onOpenOsSettings();
            }}
            className="inline-flex items-center gap-1 font-semibold opacity-90 hover:opacity-100"
          >
            <Settings className="w-3.5 h-3.5 text-sky-400" /> Settings
          </button>
          <button
            type="button"
            onClick={() => {
              onClose();
              onOpenPowerMenu();
            }}
            className="inline-flex items-center gap-1 font-semibold text-rose-400 hover:text-rose-300"
          >
            <Power className="w-3.5 h-3.5" /> Power
          </button>
          <button
            type="button"
            onClick={() => {
              onClose();
              onOpenThemeModal();
            }}
            className="inline-flex items-center gap-1 font-medium opacity-75 hover:opacity-100"
          >
            <Palette className="w-3.5 h-3.5" /> Themes
          </button>
        </div>
        <div className="flex items-center gap-1.5">
          <button
            type="button"
            onClick={() => {
              onClose();
              onSwitchToSapMode();
            }}
            className="px-2 py-0.5 rounded bg-[#0070f2] text-white font-bold"
          >
            SAP
          </button>
          <button
            type="button"
            onClick={() => {
              onClose();
              onSwitchToExcelMode();
            }}
            className="px-2 py-0.5 rounded bg-[#217346] text-white font-bold"
          >
            Excel
          </button>
          <button
            type="button"
            onClick={() => {
              onClose();
              onExitOsMode();
            }}
            className="px-2 py-0.5 rounded bg-current/15 font-semibold"
          >
            Normal
          </button>
        </div>
      </div>
    </div>
  );
};

export interface OsDesktopCanvasFrameProps {
  activeTab: SheetTabId;
  activeSheetMeta: ExcelSheetNavItem;
  navItems: ExcelSheetNavItem[];
  pinnedTabs: SheetTabId[];
  onTogglePinTab: (tabId: SheetTabId) => void;
  onSelectTab: (tabId: SheetTabId) => void;
  getTabCountLabel: (id: SheetTabId) => string;
  osEdition: OsEditionId;
  onChangeOsEdition: (id: OsEditionId) => void;
  wallpaperId: OsWallpaperId;
  desktopMinimized: boolean;
  onSetDesktopMinimized: (minimized: boolean) => void;
  windowMaximized: boolean;
  onToggleWindowMaximized: () => void;
  flexToolbarOpen: boolean;
  onToggleFlexToolbar: () => void;
  onOpenQuickPopup: () => void;
  onOpenSpotlight: () => void;
  onOpenStartMenu: () => void;
  onImportPending: () => void;
  onOpenDailyAudit: () => void;
  onOpenCloudModal: () => void;
  onQuickSendAndCopyQueue: () => void;
  quickQueueCopied?: boolean;
  onOpenVl01nDemo?: () => void;
  onOpenMultiSapDrop?: () => void;
  onOpenAuthModal?: () => void;
  userDisplayName?: string | null;
  userRoleLabel?: string;
  isCurrentUserAdmin?: boolean;
  onOpenDeliveryBilling?: () => void;
  onOpenSkippedOrders?: () => void;
  onOpenWatchFolder?: () => void;
  onOpenBackupModal?: () => void;
  onOpenBrandStamp?: () => void;
  onOpenThemeModal?: () => void;
  onOpenAdminModal?: () => void;
  onOpenQrScanner: () => void;
  onOpenEodWizard: () => void;
  hasActiveDemand: boolean;
  onSaveDemand: () => void;
  layoutPrefs: ExcelSheetLayoutPrefs;
  onChangeLayoutPrefs: (next: ExcelSheetLayoutPrefs) => void;
  tableColWidths: ExcelTableColWidthMap;
  onUpdateTableColWidths: (next: ExcelTableColWidthMap) => void;
  tableBoxHeights: TableBoxHeightMap;
  onUpdateTableBoxHeights: (next: TableBoxHeightMap) => void;
  defaultBoxMaxHeightPx: number;
  distinctDemandCount: number;
  pendingRowCount: number;
  archiveRowCount: number;
  auditIssueCount: number;
  hasAuditError: boolean;
  onLockOsScreen?: () => void;
  advanceSettings?: OsAdvanceSettings;
  onChangeAdvanceSettings?: (next: OsAdvanceSettings) => void;
  onOpenClipboardHistory?: () => void;
  onOpenShiftNotes?: () => void;
  shiftNotesCount?: number;
  onCopyShiftBrief?: () => void;
  onOpenOsSettings?: () => void;
  canGoBack?: boolean;
  onGoBack?: () => void;
  onOpenRemoteBot?: () => void;
  remoteBotRunning?: boolean;
  remotePcOnline?: boolean;
  companionPendingRows?: Array<{
    id: string;
    partyName: string;
    productDescription: string;
    openQuantity: number;
    salesOrder: string;
  }>;
  children: React.ReactNode;
}

export const OsDesktopCanvasFrame: React.FC<OsDesktopCanvasFrameProps> = ({
  activeTab,
  activeSheetMeta,
  navItems,
  pinnedTabs,
  onTogglePinTab,
  onSelectTab,
  getTabCountLabel,
  osEdition,
  onChangeOsEdition,
  wallpaperId,
  desktopMinimized,
  onSetDesktopMinimized,
  windowMaximized,
  onToggleWindowMaximized,
  flexToolbarOpen,
  onToggleFlexToolbar,
  onOpenQuickPopup,
  onOpenSpotlight,
  onOpenStartMenu,
  onImportPending,
  onOpenDailyAudit,
  onOpenCloudModal,
  onQuickSendAndCopyQueue,
  quickQueueCopied = false,
  onOpenVl01nDemo,
  onOpenMultiSapDrop,
  onOpenAuthModal,
  userDisplayName = null,
  userRoleLabel = 'USER',
  isCurrentUserAdmin = false,
  onOpenDeliveryBilling,
  onOpenSkippedOrders,
  onOpenWatchFolder,
  onOpenBackupModal,
  onOpenBrandStamp,
  onOpenThemeModal,
  onOpenAdminModal,
  onOpenQrScanner,
  onOpenEodWizard,
  hasActiveDemand,
  onSaveDemand,
  layoutPrefs,
  onChangeLayoutPrefs,
  tableColWidths,
  onUpdateTableColWidths,
  tableBoxHeights,
  onUpdateTableBoxHeights,
  defaultBoxMaxHeightPx,
  distinctDemandCount,
  pendingRowCount,
  archiveRowCount,
  auditIssueCount,
  hasAuditError,
  onLockOsScreen,
  advanceSettings,
  onChangeAdvanceSettings,
  onOpenClipboardHistory,
  onOpenShiftNotes,
  shiftNotesCount = 0,
  onCopyShiftBrief,
  onOpenOsSettings,
  canGoBack = false,
  onGoBack,
  onOpenRemoteBot,
  remoteBotRunning = false,
  remotePcOnline = false,
  companionPendingRows = [],
  children,
}) => {
  const [splitOpen, setSplitOpen] = useState(false);
  const [splitQuery, setSplitQuery] = useState('');
  const [edgeBarOpen, setEdgeBarOpen] = useState(false);
  const [openFolderId, setOpenFolderId] = useState<'sheets' | 'ops' | 'notes' | null>(null);
  const [mobileBriefCopied, setMobileBriefCopied] = useState(false);
  const [hotCornerHover, setHotCornerHover] = useState(false);
  const hotCornerTimerRef = useRef<number | null>(null);
  const ActiveIcon = activeSheetMeta.icon;
  const wallpaper = getOsWallpaperPreset(wallpaperId);
  const editionMeta = getOsEditionPreset(osEdition);
  const isAppleOs = osEdition === 'apple_os';
  const isColorOs = osEdition === 'color_os';
  const isLightShell = wallpaper.isLight;
  const stageManagerItems = useMemo(() => {
    const byId = new Map(navItems.map((n) => [n.id, n]));
    const list: ExcelSheetNavItem[] = [];
    const seen = new Set<SheetTabId>();
    for (const id of [activeTab, ...pinnedTabs]) {
      const item = byId.get(id);
      if (item && !seen.has(id)) {
        seen.add(id);
        list.push(item);
      }
    }
    return list.slice(0, 6);
  }, [navItems, pinnedTabs, activeTab]);
  const triggerHotCorner = () => {
    const act = advanceSettings?.macHotCornerAction || 'none';
    if (act === 'lock') onLockOsScreen?.();
    else if (act === 'desktop') onSetDesktopMinimized(!desktopMinimized);
    else if (act === 'spotlight') onOpenSpotlight();
    else if (act === 'split') setSplitOpen((v) => !v);
  };
  const filteredCompanionRows = useMemo(() => {
    const q = splitQuery.trim().toLowerCase();
    const rows = q
      ? companionPendingRows.filter(
          (r) =>
            r.partyName.toLowerCase().includes(q) ||
            r.productDescription.toLowerCase().includes(q) ||
            r.salesOrder.toLowerCase().includes(q)
        )
      : companionPendingRows;
    return rows.slice(0, 30);
  }, [companionPendingRows, splitQuery]);
  const isActiveTabPinned = pinnedTabs.includes(activeTab);
  const hasCustomGrid =
    layoutPrefs.rowHeightPx !== 26 ||
    layoutPrefs.colPaddingPx !== 7 ||
    Math.abs(layoutPrefs.colFontPx - 11.5) > 0.1;

  if (desktopMinimized && isColorOs) {
    const mobileApps = [
      ...(onOpenRemoteBot
        ? [
            {
              label: 'Remote Bot',
              color: remoteBotRunning ? '#059669' : '#4f46e5',
              badge: remoteBotRunning ? 'ON' : remotePcOnline ? 'PC' : '',
              icon: Bot,
              run: onOpenRemoteBot,
            },
          ]
        : []),
      {
        label: 'Quick Input',
        color: '#ef5a42',
        badge: distinctDemandCount > 0 ? String(distinctDemandCount) : '',
        icon: Plus,
        run: onOpenQuickPopup,
      },
      {
        label: 'My Files',
        color: '#0ea5e9',
        badge: '',
        icon: Archive,
        run: () => {
          onSelectTab('demand_archive');
          onSetDesktopMinimized(false);
        },
      },
      {
        label: 'Import XLS',
        color: '#10b981',
        badge: '',
        icon: Upload,
        run: onImportPending,
      },
      {
        label: 'Settings',
        color: '#475569',
        badge: '',
        icon: Settings,
        run: () => (onOpenOsSettings ? onOpenOsSettings() : onOpenStartMenu()),
      },
      {
        label: 'Cloud Sync',
        color: '#0284c7',
        badge: '',
        icon: Cloud,
        run: onOpenCloudModal,
      },
      {
        label: 'EOD Close',
        color: '#059669',
        badge: '',
        icon: CheckCircle2,
        run: onOpenEodWizard,
      },
      {
        label: 'Search App',
        color: '#6366f1',
        badge: '',
        icon: Search,
        run: onOpenSpotlight,
      },
      {
        label: 'Lock Screen',
        color: '#e11d48',
        badge: '',
        icon: Lock,
        run: () => onLockOsScreen?.(),
      },
    ];

    const sheetFolderApps = navItems.slice(0, 8);
    const opsFolderApps = [
      ...(onOpenRemoteBot
        ? [{ label: 'Remote Bot', color: '#4f46e5', icon: Bot, run: onOpenRemoteBot }]
        : []),
      { label: 'Daily Audit', color: '#10b981', icon: ShieldCheck, run: onOpenDailyAudit },
      { label: 'VL01N Queue', color: '#0ea5e9', icon: Zap, run: onQuickSendAndCopyQueue },
      { label: 'Gate QR', color: '#6366f1', icon: QrCode, run: onOpenQrScanner },
      { label: 'EOD Close', color: '#059669', icon: CheckCircle2, run: onOpenEodWizard },
      { label: 'Cloud Sync', color: '#0284c7', icon: Cloud, run: onOpenCloudModal },
      { label: 'Import Excel', color: '#16a34a', icon: Upload, run: onImportPending },
    ];
    const notesFolderApps = [
      ...(onOpenShiftNotes
        ? [{ label: 'Shift Notes', color: '#f59e0b', icon: StickyNote, run: onOpenShiftNotes }]
        : []),
      ...(onOpenClipboardHistory
        ? [{ label: 'Clipboard', color: '#0284c7', icon: ClipboardPaste, run: onOpenClipboardHistory }]
        : []),
      ...(onCopyShiftBrief
        ? [{ label: 'WhatsApp Brief', color: '#25d366', icon: MessageCircle, run: onCopyShiftBrief }]
        : []),
      {
        label: 'All Apps',
        color: '#475569',
        icon: Smartphone,
        run: onOpenStartMenu,
      },
    ];

    const labelTextClass = isLightShell
      ? 'text-slate-950 font-semibold drop-shadow-[0_1px_2px_rgba(255,255,255,0.75)]'
      : 'text-white font-semibold drop-shadow-[0_1px_3px_rgba(0,0,0,0.8)]';

    return (
      <div className="gd-os-desktop-stage w-full flex-1 p-3 sm:p-5 pb-24">
        <div className="max-w-4xl mx-auto space-y-4">
          {/* Top Compact Mobile Search + Resume Strip */}
          <div className="flex flex-wrap items-center justify-between gap-2">
            <button
              type="button"
              onClick={onOpenSpotlight}
              className="flex-1 min-w-[200px] px-3.5 py-2 rounded-full bg-slate-950/55 hover:bg-slate-950/70 backdrop-blur-xl border border-white/20 text-white/90 text-xs flex items-center gap-2 shadow-sm transition-all"
            >
              <Search className="w-3.5 h-3.5 shrink-0 opacity-85" />
              <span className="truncate">Search Gaadi, Party, SO ya T-code…</span>
            </button>
            <button
              type="button"
              onClick={() => onSetDesktopMinimized(false)}
              className="px-3.5 py-2 rounded-full bg-slate-950/75 hover:bg-slate-950 text-white text-xs font-semibold inline-flex items-center gap-1.5 border border-white/20 shadow-md backdrop-blur-xl shrink-0"
            >
              <AppWindow className="w-3.5 h-3.5 text-amber-300" />
              <span>Resume {activeSheetMeta.label}</span>
            </button>
          </div>

          {/* Row 1 (Matches ColorOS 17 Mobile Screen): 2x2 Dark Status Widget + 2x2 Primary Apps */}
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-3.5 items-stretch">
            {/* 2x2 Translucent Dark Widget ("Clean up" style Live Dispatch Card) */}
            <div className="p-4 rounded-[28px] bg-slate-950/75 backdrop-blur-2xl border border-white/15 text-white shadow-xl flex flex-col justify-between gap-3">
              <div className="flex items-center justify-between gap-3">
                <button
                  type="button"
                  onClick={() => {
                    onSelectTab('demand_view');
                    onSetDesktopMinimized(false);
                  }}
                  className="text-left min-w-0"
                >
                  <div className="font-display font-bold text-2xl font-mono-num leading-tight">
                    {distinctDemandCount} Demands
                  </div>
                  <div className="text-[11.5px] text-white/65">Active Dispatch Queue</div>
                </button>
                <button
                  type="button"
                  onClick={onQuickSendAndCopyQueue}
                  title="Copy & Sync VL01N Queue"
                  className="w-10 h-10 rounded-full bg-[#0ea5e9] hover:bg-[#0284c7] text-white flex items-center justify-center shadow-lg shrink-0 active:scale-95 transition-transform"
                >
                  <RefreshCw className="w-4 h-4" />
                </button>
              </div>

              <div className="h-px bg-white/10" />

              <div className="flex items-center justify-between gap-3">
                <button
                  type="button"
                  onClick={() => {
                    onSelectTab('cleaned_data');
                    onSetDesktopMinimized(false);
                  }}
                  className="text-left min-w-0"
                >
                  <div className="font-display font-bold text-2xl font-mono-num leading-tight">
                    {pendingRowCount} SAP
                  </div>
                  <div className="text-[11.5px] text-white/65">
                    Pending Lines · {auditIssueCount} Audit
                  </div>
                </button>
                <button
                  type="button"
                  onClick={onOpenDailyAudit}
                  title="Run Daily Dispatch Audit"
                  className={`w-10 h-10 rounded-full ${
                    hasAuditError ? 'bg-rose-500 hover:bg-rose-600' : 'bg-[#10b981] hover:bg-[#059669]'
                  } text-white flex items-center justify-center shadow-lg shrink-0 active:scale-95 transition-transform`}
                >
                  <CheckCircle2 className="w-4 h-4" />
                </button>
              </div>
            </div>

            {/* Right 2x2 Primary Squircle App Grid (with Red Notification Badges) */}
            <div className="grid grid-cols-2 gap-3 p-1">
              <button
                type="button"
                onClick={onQuickSendAndCopyQueue}
                className="relative flex flex-col items-center justify-center gap-1.5 p-2 rounded-3xl hover:bg-white/15 active:scale-95 transition-all"
              >
                <div className="relative">
                  <OsNativeAppIcon edition="color_os" color="#1877f2" sizeClass="w-14 h-14">
                    <Zap className="w-7 h-7" />
                  </OsNativeAppIcon>
                  {pendingRowCount > 0 && (
                    <span className="absolute -top-1.5 -right-1.5 min-w-[20px] h-5 px-1.5 rounded-full bg-rose-500 text-white font-mono-num text-[10px] font-bold flex items-center justify-center shadow-md ring-2 ring-white/80">
                      {pendingRowCount > 99 ? '99+' : pendingRowCount}
                    </span>
                  )}
                </div>
                <span className={`text-[11.5px] truncate max-w-full ${labelTextClass}`}>
                  VL01N Queue
                </span>
              </button>

              <button
                type="button"
                onClick={onOpenQrScanner}
                className="relative flex flex-col items-center justify-center gap-1.5 p-2 rounded-3xl hover:bg-white/15 active:scale-95 transition-all"
              >
                <OsNativeAppIcon edition="color_os" color="#1f2937" sizeClass="w-14 h-14">
                  <QrCode className="w-7 h-7 text-emerald-400" />
                </OsNativeAppIcon>
                <span className={`text-[11.5px] truncate max-w-full ${labelTextClass}`}>
                  Gate QR
                </span>
              </button>

              <button
                type="button"
                onClick={() => onOpenShiftNotes?.()}
                className="relative flex flex-col items-center justify-center gap-1.5 p-2 rounded-3xl hover:bg-white/15 active:scale-95 transition-all"
              >
                <div className="relative">
                  <OsNativeAppIcon edition="color_os" color="#f59e0b" sizeClass="w-14 h-14">
                    <StickyNote className="w-7 h-7" />
                  </OsNativeAppIcon>
                  {shiftNotesCount > 0 && (
                    <span className="absolute -top-1.5 -right-1.5 min-w-[20px] h-5 px-1.5 rounded-full bg-rose-500 text-white font-mono-num text-[10px] font-bold flex items-center justify-center shadow-md ring-2 ring-white/80">
                      {shiftNotesCount}
                    </span>
                  )}
                </div>
                <span className={`text-[11.5px] truncate max-w-full ${labelTextClass}`}>
                  Shift Notes
                </span>
              </button>

              <button
                type="button"
                onClick={() => {
                  onCopyShiftBrief?.();
                  setMobileBriefCopied(true);
                  window.setTimeout(() => setMobileBriefCopied(false), 1500);
                }}
                className="relative flex flex-col items-center justify-center gap-1.5 p-2 rounded-3xl hover:bg-white/15 active:scale-95 transition-all"
              >
                <div className="relative">
                  <OsNativeAppIcon edition="color_os" color="#25d366" sizeClass="w-14 h-14">
                    <MessageCircle className="w-7 h-7" />
                  </OsNativeAppIcon>
                  {auditIssueCount > 0 && (
                    <span className="absolute -top-1.5 -right-1.5 min-w-[20px] h-5 px-1.5 rounded-full bg-rose-500 text-white font-mono-num text-[10px] font-bold flex items-center justify-center shadow-md ring-2 ring-white/80">
                      {auditIssueCount}
                    </span>
                  )}
                </div>
                <span className={`text-[11.5px] truncate max-w-full ${labelTextClass}`}>
                  {mobileBriefCopied ? 'Brief Copied!' : 'WhatsApp Brief'}
                </span>
              </button>
            </div>
          </div>

          {/* Row 2: ColorOS Frosted 2x2 Folders + Quick System Apps (Matches Photo 2 Middle Grid) */}
          <div className="grid grid-cols-4 sm:grid-cols-6 gap-3 pt-1">
            {/* Folder 1: Dispatch Sheets */}
            <button
              type="button"
              onClick={() => setOpenFolderId('sheets')}
              className="flex flex-col items-center gap-1.5 active:scale-95 transition-transform"
            >
              <div className="w-14 h-14 p-1.5 rounded-[18px] bg-white/38 backdrop-blur-xl border border-white/45 grid grid-cols-2 gap-1 shadow-md">
                {sheetFolderApps.slice(0, 4).map((it) => {
                  const MiniIcon = it.icon;
                  return (
                    <span
                      key={it.id}
                      className="rounded-md flex items-center justify-center text-white"
                      style={{ backgroundColor: SHEET_TAB_COLORS[it.id] || '#ef5a42' }}
                    >
                      <MiniIcon className="w-3 h-3" />
                    </span>
                  );
                })}
              </div>
              <span className={`text-[11px] truncate max-w-full ${labelTextClass}`}>
                Sheets ({navItems.length})
              </span>
            </button>

            {/* Folder 2: SAP & Audit Tools */}
            <button
              type="button"
              onClick={() => setOpenFolderId('ops')}
              className="relative flex flex-col items-center gap-1.5 active:scale-95 transition-transform"
            >
              <div className="relative w-14 h-14 p-1.5 rounded-[18px] bg-white/38 backdrop-blur-xl border border-white/45 grid grid-cols-2 gap-1 shadow-md">
                {opsFolderApps.slice(0, 4).map((op) => {
                  const OpIcon = op.icon;
                  return (
                    <span
                      key={op.label}
                      className="rounded-md flex items-center justify-center text-white"
                      style={{ backgroundColor: op.color }}
                    >
                      <OpIcon className="w-3 h-3" />
                    </span>
                  );
                })}
                {auditIssueCount > 0 && (
                  <span className="absolute -top-1.5 -right-1.5 min-w-[20px] h-5 px-1 rounded-full bg-rose-500 text-white font-mono-num text-[10px] font-bold flex items-center justify-center shadow-md ring-2 ring-white/80">
                    {auditIssueCount}
                  </span>
                )}
              </div>
              <span className={`text-[11px] truncate max-w-full ${labelTextClass}`}>
                SAP &amp; Audit
              </span>
            </button>

            {/* Folder 3: Shift Tools & Notes */}
            <button
              type="button"
              onClick={() => setOpenFolderId('notes')}
              className="flex flex-col items-center gap-1.5 active:scale-95 transition-transform"
            >
              <div className="w-14 h-14 p-1.5 rounded-[18px] bg-white/38 backdrop-blur-xl border border-white/45 grid grid-cols-2 gap-1 shadow-md">
                {notesFolderApps.slice(0, 4).map((nf) => {
                  const NfIcon = nf.icon;
                  return (
                    <span
                      key={nf.label}
                      className="rounded-md flex items-center justify-center text-white"
                      style={{ backgroundColor: nf.color }}
                    >
                      <NfIcon className="w-3 h-3" />
                    </span>
                  );
                })}
              </div>
              <span className={`text-[11px] truncate max-w-full ${labelTextClass}`}>
                Shift Tools
              </span>
            </button>

            {/* Direct App Icons */}
            {mobileApps.map((app) => {
              const AppIcon = app.icon;
              return (
                <button
                  key={app.label}
                  type="button"
                  onClick={app.run}
                  className="flex flex-col items-center gap-1.5 active:scale-95 transition-transform"
                >
                  <div className="relative">
                    <OsNativeAppIcon edition="color_os" color={app.color} sizeClass="w-14 h-14">
                      <AppIcon className="w-7 h-7" />
                    </OsNativeAppIcon>
                    {app.badge && (
                      <span className="absolute -top-1.5 -right-1.5 min-w-[20px] h-5 px-1 rounded-full bg-rose-500 text-white font-mono-num text-[10px] font-bold flex items-center justify-center shadow-md ring-2 ring-white/80">
                        {app.badge}
                      </span>
                    )}
                  </div>
                  <span className={`text-[11px] truncate max-w-full ${labelTextClass}`}>
                    {app.label}
                  </span>
                </button>
              );
            })}
          </div>
        </div>

        {/* Interactive Frosted Folder Modal (When tapping Sheets / SAP & Audit / Shift Tools folder) */}
        {openFolderId && (
          <div
            className="no-print fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-950/45 backdrop-blur-md"
            onMouseDown={(e) => {
              if (e.target === e.currentTarget) setOpenFolderId(null);
            }}
          >
            <div className="gd-os-modal-enter w-full max-w-sm rounded-[30px] bg-white/88 backdrop-blur-2xl border border-white/60 p-5 shadow-2xl text-slate-900 space-y-4">
              <div className="flex items-center justify-between">
                <h3 className="font-display font-bold text-base">
                  {openFolderId === 'sheets'
                    ? 'Dispatch Sheets'
                    : openFolderId === 'ops'
                    ? 'SAP & Dispatch Tools'
                    : 'Shift Notes & Utilities'}
                </h3>
                <button
                  type="button"
                  onClick={() => setOpenFolderId(null)}
                  className="p-1.5 rounded-full hover:bg-slate-900/10"
                  aria-label="Close folder"
                >
                  <X className="w-4 h-4" />
                </button>
              </div>
              <div className="grid grid-cols-3 gap-3">
                {openFolderId === 'sheets' &&
                  navItems.map((item) => {
                    const TabIcon = item.icon;
                    return (
                      <button
                        key={item.id}
                        type="button"
                        onClick={() => {
                          setOpenFolderId(null);
                          onSelectTab(item.id);
                          onSetDesktopMinimized(false);
                        }}
                        className="flex flex-col items-center gap-1.5 p-2 rounded-2xl hover:bg-slate-900/5 active:scale-95 transition-all"
                      >
                        <OsNativeAppIcon
                          edition="color_os"
                          color={SHEET_TAB_COLORS[item.id] || '#ef5a42'}
                          sizeClass="w-12 h-12"
                        >
                          <TabIcon className="w-5 h-5" />
                        </OsNativeAppIcon>
                        <span className="text-[11px] font-semibold text-center leading-tight line-clamp-2">
                          {item.label}
                        </span>
                      </button>
                    );
                  })}
                {openFolderId === 'ops' &&
                  opsFolderApps.map((op) => {
                    const OpIcon = op.icon;
                    return (
                      <button
                        key={op.label}
                        type="button"
                        onClick={() => {
                          setOpenFolderId(null);
                          op.run();
                        }}
                        className="flex flex-col items-center gap-1.5 p-2 rounded-2xl hover:bg-slate-900/5 active:scale-95 transition-all"
                      >
                        <OsNativeAppIcon edition="color_os" color={op.color} sizeClass="w-12 h-12">
                          <OpIcon className="w-5 h-5" />
                        </OsNativeAppIcon>
                        <span className="text-[11px] font-semibold text-center leading-tight">
                          {op.label}
                        </span>
                      </button>
                    );
                  })}
                {openFolderId === 'notes' &&
                  notesFolderApps.map((nf) => {
                    const NfIcon = nf.icon;
                    return (
                      <button
                        key={nf.label}
                        type="button"
                        onClick={() => {
                          setOpenFolderId(null);
                          nf.run();
                        }}
                        className="flex flex-col items-center gap-1.5 p-2 rounded-2xl hover:bg-slate-900/5 active:scale-95 transition-all"
                      >
                        <OsNativeAppIcon edition="color_os" color={nf.color} sizeClass="w-12 h-12">
                          <NfIcon className="w-5 h-5" />
                        </OsNativeAppIcon>
                        <span className="text-[11px] font-semibold text-center leading-tight">
                          {nf.label}
                        </span>
                      </button>
                    );
                  })}
              </div>
            </div>
          </div>
        )}
      </div>
    );
  }

  if (desktopMinimized) {
    const widgetCardClass = isColorOs
      ? isLightShell
        ? 'bg-white/90 hover:bg-white border-teal-200/80 text-slate-900 shadow-sm rounded-[22px]'
        : 'bg-[#0d262e]/80 hover:bg-[#11313c]/90 border-teal-400/20 text-slate-100 rounded-[22px]'
      : isLightShell
      ? 'bg-white/85 hover:bg-white border-slate-300/80 text-slate-900 shadow-xs rounded-2xl'
      : 'bg-slate-900/75 hover:bg-slate-800/85 border-white/10 text-slate-100 rounded-2xl';

    return (
      <div className="gd-os-desktop-stage w-full flex-1 p-3 sm:p-5 pb-20">
        <div className="max-w-6xl mx-auto space-y-4">
          {/* Desktop Workspace Header Strip */}
          <div
            className={`${isColorOs ? 'rounded-[24px]' : 'rounded-2xl'} border px-4 py-3 flex flex-wrap items-center justify-between gap-3 backdrop-blur-md ${
              isLightShell
                ? 'bg-white/85 border-slate-300/80 text-slate-900'
                : 'bg-slate-900/75 border-white/10 text-slate-100'
            }`}
          >
            <div>
              <div className="flex items-center gap-2">
                <h2 className="text-base font-bold font-display">{editionMeta.label} Desktop</h2>
                <span
                  className="px-2 py-0.5 rounded-full text-[10px] font-bold text-white"
                  style={{ backgroundColor: editionMeta.accentHex }}
                >
                  {editionMeta.badge}
                </span>
              </div>
              <p className="text-xs opacity-70 font-mono-num">
                {distinctDemandCount} Demands · {pendingRowCount} Pending · {archiveRowCount} Archive
              </p>
            </div>
            <div className="flex flex-wrap items-center gap-2">
              <div className="inline-flex items-center p-0.5 rounded-full border border-current/15 bg-current/5">
                {OS_EDITIONS.map((ed) => (
                  <button
                    key={ed.id}
                    type="button"
                    onClick={() => onChangeOsEdition(ed.id)}
                    className={`px-2.5 py-1 rounded-full text-[11px] font-bold transition-all ${
                      osEdition === ed.id
                        ? 'text-white shadow-xs'
                        : 'opacity-75 hover:opacity-100'
                    }`}
                    style={osEdition === ed.id ? { backgroundColor: ed.accentHex } : undefined}
                  >
                    {ed.shortLabel}
                  </button>
                ))}
              </div>
              <button
                type="button"
                onClick={() => onSetDesktopMinimized(false)}
                className={`px-3 py-1.5 ${isColorOs ? 'rounded-full bg-[#00a884] hover:bg-[#0d9488]' : 'rounded-xl bg-sky-600 hover:bg-sky-700'} text-white text-xs font-semibold inline-flex items-center gap-1.5 shadow-sm`}
              >
                <AppWindow className="w-3.5 h-3.5" />
                <span>Resume {activeSheetMeta.label}</span>
              </button>
              <button
                type="button"
                onClick={onOpenQuickPopup}
                className={`px-3 py-1.5 ${isColorOs ? 'rounded-full' : 'rounded-xl'} bg-indigo-600 hover:bg-indigo-700 text-white text-xs font-semibold inline-flex items-center gap-1.5 shadow-sm`}
              >
                <Plus className="w-3.5 h-3.5" />
                <span>Quick Input</span>
              </button>
            </div>
          </div>

          {/* Real Live Telemetry Desktop Widgets */}
          <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
            <button
              type="button"
              onClick={() => {
                onSelectTab('demand_view');
                onSetDesktopMinimized(false);
              }}
              className={`p-3.5 rounded-2xl border backdrop-blur-md text-left transition-all ${widgetCardClass}`}
            >
              <div className="flex items-center justify-between gap-2 text-[11px] font-semibold opacity-70">
                <span>Active Demands</span>
                <Layers className="w-4 h-4 text-sky-500" />
              </div>
              <div className="mt-1 text-2xl font-bold font-display font-mono-num">{distinctDemandCount}</div>
              <div className="mt-0.5 text-[11px] opacity-65">Open Demand Allocation</div>
            </button>

            <button
              type="button"
              onClick={() => {
                onSelectTab('cleaned_data');
                onSetDesktopMinimized(false);
              }}
              className={`p-3.5 rounded-2xl border backdrop-blur-md text-left transition-all ${widgetCardClass}`}
            >
              <div className="flex items-center justify-between gap-2 text-[11px] font-semibold opacity-70">
                <span>Pending SAP Lines</span>
                <Package className="w-4 h-4 text-amber-500" />
              </div>
              <div className="mt-1 text-2xl font-bold font-display font-mono-num">{pendingRowCount}</div>
              <div className="mt-0.5 text-[11px] opacity-65">Open Pending Orders Sheet</div>
            </button>

            <button
              type="button"
              onClick={onOpenDailyAudit}
              className={`p-3.5 rounded-2xl border backdrop-blur-md text-left transition-all ${widgetCardClass}`}
            >
              <div className="flex items-center justify-between gap-2 text-[11px] font-semibold opacity-70">
                <span>Daily Dispatch Audit</span>
                <ShieldCheck
                  className={`w-4 h-4 ${hasAuditError ? 'text-rose-500' : 'text-emerald-500'}`}
                />
              </div>
              <div className="mt-1 text-2xl font-bold font-display font-mono-num">{auditIssueCount}</div>
              <div className="mt-0.5 text-[11px] opacity-65">
                {auditIssueCount === 0 ? 'All checks clear' : 'Review audit items'}
              </div>
            </button>

            <button
              type="button"
              onClick={() => {
                onSelectTab('demand_archive');
                onSetDesktopMinimized(false);
              }}
              className={`p-3.5 rounded-2xl border backdrop-blur-md text-left transition-all ${widgetCardClass}`}
            >
              <div className="flex items-center justify-between gap-2 text-[11px] font-semibold opacity-70">
                <span>Dispatch Archive</span>
                <Archive className="w-4 h-4 text-teal-500" />
              </div>
              <div className="mt-1 text-2xl font-bold font-display font-mono-num">{archiveRowCount}</div>
              <div className="mt-0.5 text-[11px] opacity-65">View Dispatched Records</div>
            </button>
          </div>

          {/* 1-Click OS Action Bar */}
          <div className="grid grid-cols-2 sm:grid-cols-5 gap-2">
            {[
              { label: 'Import Excel', sub: 'Alt+I', icon: Upload, color: 'text-sky-500', run: onImportPending },
              { label: 'VL01N Queue', sub: 'Copy Queue', icon: Zap, color: 'text-teal-500', run: onQuickSendAndCopyQueue },
              { label: 'Scan Gate QR', sub: 'Camera / QR', icon: QrCode, color: 'text-indigo-400', run: onOpenQrScanner },
              { label: 'EOD Close', sub: 'Wizard', icon: CheckCircle2, color: 'text-emerald-500', run: onOpenEodWizard },
              { label: 'Cloud Sync', sub: 'Workspace', icon: Cloud, color: 'text-sky-400', run: onOpenCloudModal },
            ].map((act) => {
              const Icon = act.icon;
              return (
                <button
                  key={act.label}
                  type="button"
                  onClick={act.run}
                  className={`px-3 py-2 rounded-xl border backdrop-blur-md flex items-center gap-2.5 text-left transition-all ${widgetCardClass}`}
                >
                  <Icon className={`w-4 h-4 shrink-0 ${act.color}`} />
                  <div className="min-w-0">
                    <div className="text-xs font-semibold truncate">{act.label}</div>
                    <div className="text-[10px] opacity-60 font-mono-num truncate">{act.sub}</div>
                  </div>
                </button>
              );
            })}
          </div>

          {/* Desktop Application Icon Grid */}
          <div className="grid grid-cols-2 sm:grid-cols-4 md:grid-cols-5 lg:grid-cols-6 gap-3">
            {navItems.map((item) => {
              const Icon = item.icon;
              const isActive = activeTab === item.id;
              const isPinned = pinnedTabs.includes(item.id);
              const count = getTabCountLabel(item.id);
              return (
                <div
                  key={item.id}
                  className={`group relative rounded-2xl border backdrop-blur-md transition-all ${
                    isLightShell
                      ? 'bg-white/75 hover:bg-white border-slate-300/80 text-slate-900 shadow-xs'
                      : 'bg-slate-900/65 hover:bg-slate-800/85 border-white/10 text-slate-100'
                  } ${isActive ? 'ring-2 ring-sky-500' : ''}`}
                >
                  <button
                    type="button"
                    onClick={() => onTogglePinTab(item.id)}
                    title={isPinned ? 'Unpin from OS Dock' : 'Pin to OS Dock'}
                    className={`absolute top-2 right-2 p-1 rounded-lg transition-opacity ${
                      isPinned
                        ? 'opacity-100 text-amber-400 bg-amber-500/15'
                        : 'opacity-0 group-hover:opacity-80 hover:bg-current/10'
                    }`}
                  >
                    <Star className={`w-3 h-3 ${isPinned ? 'fill-amber-400' : ''}`} />
                  </button>

                  <button
                    type="button"
                    onClick={() => {
                      onSelectTab(item.id);
                      onSetDesktopMinimized(false);
                    }}
                    className="w-full p-3.5 flex flex-col items-center text-center gap-2"
                  >
                    <OsNativeAppIcon
                      edition={osEdition}
                      color={SHEET_TAB_COLORS[item.id] || editionMeta.accentHex}
                      sizeClass="w-12 h-12 group-hover:scale-105 transition-transform"
                    >
                      <Icon className="w-5 h-5" />
                    </OsNativeAppIcon>
                    <div className="w-full min-w-0">
                      <div className="text-xs font-semibold truncate">{item.label}</div>
                      <div className="text-[10px] opacity-65 font-mono-num truncate">
                        {count || item.shortcut}
                      </div>
                    </div>
                  </button>
                </div>
              );
            })}
          </div>
        </div>
      </div>
    );
  }

  const isWindowsOs = osEdition === 'windows_os';
  const showMacStageManager =
    isAppleOs && Boolean(advanceSettings?.macStageManager) && !windowMaximized;
  const winEqualSplit = advanceSettings?.winSnapRatio === '50_50';

  return (
    <div
      className={`gd-os-desktop-stage w-full flex-1 flex flex-col ${
        windowMaximized ? 'p-0 pb-14' : isWindowsOs ? 'p-1.5 sm:p-2 lg:p-2.5 pb-14' : 'p-1.5 sm:p-2.5 lg:p-3 pb-20'
      }`}
    >
      <div className={showMacStageManager ? 'flex items-stretch gap-2.5 flex-1 min-w-0' : 'flex-1 flex flex-col min-w-0'}>
        {showMacStageManager && (
          <aside
            aria-label="macOS Stage Manager"
            className="no-print hidden xl:flex flex-col gap-1.5 w-36 shrink-0 pt-1 select-none"
          >
            <div className="px-2 text-[10px] font-semibold uppercase tracking-wider text-white/70 drop-shadow-xs">
              Stage Apps
            </div>
            {stageManagerItems.map((item) => {
              const StageIcon = item.icon;
              const isCurrent = item.id === activeTab;
              const count = getTabCountLabel(item.id);
              return (
                <button
                  key={item.id}
                  type="button"
                  onClick={() => onSelectTab(item.id)}
                  title={`Switch to ${item.label}`}
                  className={`p-2 rounded-2xl border backdrop-blur-xl text-left transition-all flex items-center gap-2 ${
                    isCurrent
                      ? 'bg-white/92 text-slate-900 border-white shadow-lg scale-[1.02]'
                      : isLightShell
                      ? 'bg-white/60 hover:bg-white/85 text-slate-800 border-white/50'
                      : 'bg-slate-900/65 hover:bg-slate-800/85 text-slate-100 border-white/15'
                  }`}
                >
                  <OsNativeAppIcon
                    edition="apple_os"
                    color={SHEET_TAB_COLORS[item.id] || '#007aff'}
                    sizeClass="w-7 h-7"
                  >
                    <StageIcon className="w-3.5 h-3.5" />
                  </OsNativeAppIcon>
                  <div className="min-w-0 flex-1">
                    <div className="text-[11px] font-bold truncate leading-tight">{item.label}</div>
                    <div className="text-[9.5px] opacity-65 font-mono-num truncate">
                      {count || item.shortcut}
                    </div>
                  </div>
                </button>
              );
            })}
          </aside>
        )}

      <div
        className={`gd-os-window w-full flex-1 flex flex-col overflow-hidden border transition-all ${
          windowMaximized
            ? 'rounded-none border-x-0 border-t-0'
            : isColorOs
            ? 'rounded-[30px] shadow-2xl'
            : isAppleOs
            ? 'rounded-[18px] shadow-2xl'
            : 'rounded-[8px] shadow-2xl'
        } ${
          isLightShell ? 'border-slate-300 bg-white' : 'border-white/15 bg-slate-950'
        }`}
      >
        {/* OS Application Window Title Bar */}
        <div
          className={`no-print px-2 sm:px-3 py-1.5 border-b flex items-center justify-between gap-2 select-none ${
            isColorOs
              ? isLightShell
                ? 'bg-gradient-to-r from-[#eafcf7] via-[#f6fbfb] to-[#eaf7fc] border-teal-200/80 text-slate-900'
                : 'bg-gradient-to-r from-[#092128] via-[#0e2a33] to-[#0a212b] border-teal-500/25 text-slate-100'
              : isAppleOs
              ? isLightShell
                ? 'bg-slate-100/90 border-slate-200 text-slate-900'
                : 'bg-[#171d29]/95 text-slate-100 border-white/10'
              : isLightShell
              ? 'bg-[#eff2f6] border-slate-300 text-slate-900'
              : 'bg-[#1f232e] text-slate-100 border-white/10'
          }`}
        >
          {/* Window Controls + Active App Title */}
          <div className="flex items-center gap-2 min-w-0 flex-1 overflow-hidden">
            {isAppleOs && (
              <div className="group/lights flex items-center gap-1.5 shrink-0 pr-1">
                <button
                  type="button"
                  onClick={() => onSetDesktopMinimized(true)}
                  title="Close / Show Desktop"
                  aria-label="Show desktop"
                  className="w-3.5 h-3.5 rounded-full bg-[#ff5f57] ring-1 ring-black/15 flex items-center justify-center text-[8px] font-bold text-black/0 group-hover/lights:text-black/75 transition-all"
                >
                  ×
                </button>
                <button
                  type="button"
                  onClick={() => onSetDesktopMinimized(true)}
                  title="Minimize Window"
                  aria-label="Minimize to desktop"
                  className="w-3.5 h-3.5 rounded-full bg-[#febc2e] ring-1 ring-black/15 flex items-center justify-center text-[9px] font-bold text-black/0 group-hover/lights:text-black/75 transition-all"
                >
                  –
                </button>
                <button
                  type="button"
                  onClick={onToggleWindowMaximized}
                  title={windowMaximized ? 'Restore Window Frame' : 'Full Screen Window'}
                  aria-label="Toggle maximize window"
                  className="w-3.5 h-3.5 rounded-full bg-[#28c840] ring-1 ring-black/15 flex items-center justify-center text-[8px] font-bold text-black/0 group-hover/lights:text-black/75 transition-all"
                >
                  ⤢
                </button>
              </div>
            )}

            <OsNativeAppIcon
              edition={osEdition}
              color={SHEET_TAB_COLORS[activeTab] || editionMeta.accentHex}
              sizeClass="w-5 h-5"
            >
              <ActiveIcon className="w-3 h-3" />
            </OsNativeAppIcon>
            <span className="text-xs font-bold truncate font-display">{activeSheetMeta.label}</span>
            <span className="hidden lg:inline text-[10.5px] opacity-60 font-medium whitespace-nowrap shrink-0">
              · {editionMeta.label}
            </span>
            <kbd
              className={`hidden sm:inline shrink-0 px-1.5 py-0.5 ${isColorOs ? 'rounded-full' : 'rounded-[4px]'} text-[10px] font-mono-num border ${
                isLightShell
                  ? 'bg-white border-slate-300 text-slate-600'
                  : 'bg-slate-800 border-slate-700 text-slate-300'
              }`}
            >
              {activeSheetMeta.shortcut}
            </kbd>
          </div>

          {/* Window Toolbar Controls */}
          <div className="flex items-center gap-1 sm:gap-1.5 shrink-0">
            {hasActiveDemand && (
              <button
                type="button"
                onClick={onSaveDemand}
                title="Save Current Demand [Ctrl+S]"
                className={`hidden md:inline-flex items-center gap-1 px-2.5 py-0.5 ${
                  isColorOs
                    ? 'rounded-full bg-[#00a884] hover:bg-[#0d9488]'
                    : isAppleOs
                    ? 'rounded-md bg-[#007aff] hover:bg-[#0062cc]'
                    : 'rounded-[4px] bg-[#0078d4] hover:bg-[#005a9e]'
                } text-[11px] font-semibold text-white transition-colors`}
              >
                <Save className="w-3 h-3" />
                <span>Save</span>
              </button>
            )}
            <button
              type="button"
              onClick={() => onTogglePinTab(activeTab)}
              title={isActiveTabPinned ? 'Unpin active app from OS Dock' : 'Pin active app to OS Dock'}
              className={`inline-flex items-center gap-1 px-2 py-0.5 ${
                isColorOs ? 'rounded-full' : isWindowsOs ? 'rounded-[4px]' : 'rounded-md'
              } text-[11px] font-medium border transition-colors ${
                isActiveTabPinned
                  ? isLightShell
                    ? 'bg-amber-50 border-amber-300 text-amber-800'
                    : 'bg-amber-500/15 border-amber-400/40 text-amber-300'
                  : isLightShell
                  ? 'bg-white border-slate-300 text-slate-700 hover:bg-slate-50'
                  : 'bg-slate-800 border-slate-700 text-slate-200 hover:bg-slate-700'
              }`}
            >
              {isActiveTabPinned ? <PinOff className="w-3 h-3" /> : <Pin className="w-3 h-3" />}
              <span className="hidden lg:inline">{isActiveTabPinned ? 'Pinned' : 'Pin'}</span>
            </button>
            <button
              type="button"
              onClick={() => setSplitOpen((v) => !v)}
              title={isWindowsOs ? 'Windows 11 Snap Split View (2-Pane)' : 'Toggle 2-Pane Split View'}
              className={`inline-flex items-center gap-1 px-2 py-0.5 ${
                isColorOs ? 'rounded-full' : isWindowsOs ? 'rounded-[4px]' : 'rounded-md'
              } text-[11px] font-semibold border transition-colors ${
                splitOpen
                  ? 'bg-[#0078d4] text-white border-[#0078d4]'
                  : isLightShell
                  ? 'bg-white border-slate-300 text-slate-700 hover:bg-slate-50'
                  : 'bg-slate-800 border-slate-700 text-slate-200 hover:bg-slate-700'
              }`}
            >
              <PanelRight className="w-3 h-3" />
              <span className="hidden sm:inline">{isWindowsOs ? 'Snap Split' : 'Split'}</span>
            </button>
            <button
              type="button"
              onClick={onOpenSpotlight}
              title="Command Palette [Ctrl+K]"
              className={`hidden sm:inline-flex items-center gap-1 px-2 py-0.5 ${
                isColorOs ? 'rounded-full' : isWindowsOs ? 'rounded-[4px]' : 'rounded-md'
              } text-[11px] font-medium border transition-colors ${
                isLightShell
                  ? 'bg-white border-slate-300 text-slate-700 hover:bg-slate-50'
                  : 'bg-slate-800 border-slate-700 text-slate-200 hover:bg-slate-700'
              }`}
            >
              <ChevronDown className="w-3 h-3" />
              <span>Switch App</span>
            </button>

            {!isAppleOs && (
              <div className="flex items-center gap-0.5 pl-1 border-l border-current/15">
                <button
                  type="button"
                  onClick={() => onSetDesktopMinimized(true)}
                  title="Minimize to Desktop"
                  className={`p-1.5 ${isColorOs ? 'rounded-full' : 'rounded-[4px]'} transition-colors ${
                    isLightShell ? 'hover:bg-slate-200 text-slate-700' : 'hover:bg-white/10 text-slate-300'
                  }`}
                >
                  <Minus className="w-3.5 h-3.5" />
                </button>
                <button
                  type="button"
                  onClick={onToggleWindowMaximized}
                  title={windowMaximized ? 'Restore Window' : 'Maximize Window'}
                  className={`p-1.5 ${isColorOs ? 'rounded-full' : 'rounded-[4px]'} transition-colors ${
                    isLightShell ? 'hover:bg-slate-200 text-slate-700' : 'hover:bg-white/10 text-slate-300'
                  }`}
                >
                  {windowMaximized ? <Minimize2 className="w-3.5 h-3.5" /> : <Square className="w-3 h-3" />}
                </button>
                <button
                  type="button"
                  onClick={() => onSetDesktopMinimized(true)}
                  title="Close Active Window to Desktop"
                  className={`p-1.5 ${isColorOs ? 'rounded-full' : 'rounded-[4px]'} transition-colors ${
                    isLightShell
                      ? 'hover:bg-[#c42b1c] hover:text-white text-slate-700'
                      : 'hover:bg-[#c42b1c] hover:text-white text-slate-300'
                  }`}
                >
                  <X className="w-3.5 h-3.5" />
                </button>
              </div>
            )}
          </div>
        </div>

        {/* OS Quick Action Command Strip — 1-Click Parity with Normal View Toolbar (Table Flex, Quick Popup, Send & Copy Q, SAP Demo, Multi-Drop, Audit, Account & Dispatch Tools) */}
        <div
          className={`no-print gd-os-command-bar px-2.5 py-1.5 border-b flex items-center gap-1.5 overflow-x-auto no-scrollbar select-none ${
            isColorOs
              ? isLightShell
                ? 'bg-white/90 border-teal-200/70 text-slate-800'
                : 'bg-[#092229]/95 border-teal-500/20 text-slate-100'
              : isLightShell
              ? 'bg-[#f8fafc]/95 border-slate-200 text-slate-800'
              : 'bg-[#121620]/95 border-slate-800 text-slate-100'
          }`}
        >
          {canGoBack && onGoBack && (
            <button
              type="button"
              onClick={onGoBack}
              title="Wapas pichhli screen par jayein"
              className={`inline-flex items-center gap-1 px-2.5 py-1 ${
                isColorOs ? 'rounded-full' : isWindowsOs ? 'rounded-[4px]' : 'rounded-md'
              } text-[11px] font-bold border whitespace-nowrap shrink-0 transition-colors ${
                isLightShell
                  ? 'bg-slate-100 border-slate-300 text-slate-800 hover:bg-slate-200'
                  : 'bg-slate-800 border-slate-600 text-white hover:bg-slate-700'
              }`}
            >
              <ArrowLeft className="w-3 h-3" />
              <span>Back</span>
            </button>
          )}

          {onOpenRemoteBot && (
            <button
              type="button"
              onClick={onOpenRemoteBot}
              title="Phone ↔ PC Remote SAP Bot Control"
              className={`inline-flex items-center gap-1 px-2.5 py-1 ${
                isColorOs ? 'rounded-full' : isWindowsOs ? 'rounded-[4px]' : 'rounded-md'
              } text-[11px] font-bold border whitespace-nowrap shrink-0 transition-colors ${
                remoteBotRunning
                  ? 'bg-emerald-600 hover:bg-emerald-700 text-white border-emerald-700'
                  : remotePcOnline
                  ? 'bg-emerald-50 hover:bg-emerald-100 text-emerald-950 border-emerald-400'
                  : 'bg-indigo-600 hover:bg-indigo-700 text-white border-indigo-700'
              }`}
            >
              <Bot className="w-3 h-3" />
              <span>{remoteBotRunning ? 'Bot Running' : 'Remote Bot'}</span>
            </button>
          )}

          <button
            type="button"
            onClick={onToggleFlexToolbar}
            title="Har Table & Box ko Excel jaisa drag-to-resize & adjust karein"
            className={`inline-flex items-center gap-1 px-2.5 py-1 ${
              isColorOs ? 'rounded-full' : isWindowsOs ? 'rounded-[4px]' : 'rounded-md'
            } text-[11px] font-semibold border whitespace-nowrap shrink-0 transition-colors ${
              flexToolbarOpen
                ? 'bg-emerald-600 text-white border-emerald-600'
                : isLightShell
                ? 'bg-white border-slate-300 text-slate-700 hover:bg-slate-50'
                : 'bg-slate-800/90 border-slate-700 text-slate-200 hover:bg-slate-700'
            }`}
          >
            <SlidersHorizontal className={`w-3 h-3 ${flexToolbarOpen ? 'text-white' : 'text-emerald-500'}`} />
            <span>Table Flex</span>
          </button>

          <button
            type="button"
            onClick={onOpenQuickPopup}
            title="Quick Input Popup Window (Ctrl+Enter = Create & Close) [F4]"
            className={`inline-flex items-center gap-1 px-2.5 py-1 ${
              isColorOs ? 'rounded-full' : isWindowsOs ? 'rounded-[4px]' : 'rounded-md'
            } text-[11px] font-semibold bg-indigo-600 hover:bg-indigo-700 text-white border border-indigo-700 whitespace-nowrap shrink-0 transition-colors`}
          >
            <Layers className="w-3 h-3" />
            <span>Quick Popup</span>
            <kbd className="hidden sm:inline px-1 py-0 text-[9px] font-mono-num bg-white/20 text-white rounded">
              F4
            </kbd>
          </button>

          <button
            type="button"
            onClick={onQuickSendAndCopyQueue}
            title="1-Click Send & Copy VL01N Queue (Today + All Pending Demands) directly to SAP Extension"
            className={`inline-flex items-center gap-1 px-2.5 py-1 ${
              isColorOs ? 'rounded-full' : isWindowsOs ? 'rounded-[4px]' : 'rounded-md'
            } text-[11px] font-bold text-white border whitespace-nowrap shrink-0 transition-colors ${
              quickQueueCopied
                ? 'bg-emerald-600 border-emerald-700'
                : 'bg-teal-700 hover:bg-teal-800 border-teal-800'
            }`}
          >
            {quickQueueCopied ? <CheckCircle2 className="w-3 h-3" /> : <Copy className="w-3 h-3" />}
            <span>{quickQueueCopied ? 'Copied Q!' : 'Send & Copy Q'}</span>
          </button>

          {onOpenVl01nDemo && (
            <button
              type="button"
              onClick={onOpenVl01nDemo}
              title="Offline Interactive SAP VL01N Demo Sandbox"
              className={`inline-flex items-center gap-1 px-2.5 py-1 ${
                isColorOs ? 'rounded-full' : isWindowsOs ? 'rounded-[4px]' : 'rounded-md'
              } text-[11px] font-bold border whitespace-nowrap shrink-0 transition-colors ${
                isLightShell
                  ? 'bg-amber-50 hover:bg-amber-100 border-amber-400 text-amber-950'
                  : 'bg-amber-500/15 hover:bg-amber-500/25 border-amber-400/50 text-amber-200'
              }`}
            >
              <Command className="w-3 h-3 text-amber-500" />
              <span>SAP Demo</span>
            </button>
          )}

          {onOpenMultiSapDrop && (
            <button
              type="button"
              onClick={onOpenMultiSapDrop}
              title="1-Click Multi-File SAP Auto-Drop (FG Stock + Pending Orders + VL06O)"
              className={`inline-flex items-center gap-1 px-2.5 py-1 ${
                isColorOs ? 'rounded-full' : isWindowsOs ? 'rounded-[4px]' : 'rounded-md'
              } text-[11px] font-semibold border whitespace-nowrap shrink-0 transition-colors ${
                isLightShell
                  ? 'bg-indigo-50 hover:bg-indigo-100 border-indigo-300 text-indigo-900'
                  : 'bg-indigo-500/15 hover:bg-indigo-500/25 border-indigo-400/40 text-indigo-200'
              }`}
            >
              <Package className="w-3 h-3 text-indigo-500" />
              <span>Multi-Drop SAP</span>
            </button>
          )}

          <button
            type="button"
            onClick={onOpenDailyAudit}
            title="One-Click Daily Dispatch Sanity & Audit Check"
            className={`inline-flex items-center gap-1 px-2.5 py-1 ${
              isColorOs ? 'rounded-full' : isWindowsOs ? 'rounded-[4px]' : 'rounded-md'
            } text-[11px] font-semibold border whitespace-nowrap shrink-0 transition-colors ${
              hasAuditError
                ? isLightShell
                  ? 'bg-red-50 hover:bg-red-100 border-red-300 text-red-950'
                  : 'bg-red-500/20 hover:bg-red-500/30 border-red-400/50 text-red-200'
                : auditIssueCount > 0
                ? isLightShell
                  ? 'bg-amber-50 hover:bg-amber-100 border-amber-300 text-amber-950'
                  : 'bg-amber-500/20 hover:bg-amber-500/30 border-amber-400/50 text-amber-200'
                : isLightShell
                ? 'bg-emerald-50 hover:bg-emerald-100 border-emerald-300 text-emerald-950'
                : 'bg-emerald-500/15 hover:bg-emerald-500/25 border-emerald-400/40 text-emerald-200'
            }`}
          >
            <ShieldCheck className="w-3 h-3" />
            <span>Audit</span>
            <span className="font-mono-num text-[10px] px-1 rounded bg-current/10">
              {auditIssueCount}
            </span>
          </button>

          {onOpenAuthModal && (
            <button
              type="button"
              onClick={onOpenAuthModal}
              title="Current User Login, New User, Reset & Forgot Password"
              className={`inline-flex items-center gap-1 px-2.5 py-1 ${
                isColorOs ? 'rounded-full' : isWindowsOs ? 'rounded-[4px]' : 'rounded-md'
              } text-[11px] font-semibold border whitespace-nowrap shrink-0 transition-colors ${
                userDisplayName
                  ? isLightShell
                    ? 'bg-blue-50 hover:bg-blue-100 border-blue-300 text-blue-900'
                    : 'bg-blue-500/15 hover:bg-blue-500/25 border-blue-400/40 text-blue-200'
                  : isLightShell
                  ? 'bg-white hover:bg-slate-50 border-slate-300 text-slate-700'
                  : 'bg-slate-800/90 hover:bg-slate-700 border-slate-700 text-slate-200'
              }`}
            >
              {userDisplayName ? (
                <UserCheck className="w-3 h-3 text-blue-500" />
              ) : (
                <KeyRound className="w-3 h-3 text-blue-500" />
              )}
              <span className="max-w-[110px] truncate">{userDisplayName || 'Login / User'}</span>
              {userDisplayName && (
                <span className="text-[9px] font-mono-num font-bold uppercase px-1 rounded bg-current/10">
                  {isCurrentUserAdmin ? 'ADMIN' : userRoleLabel}
                </span>
              )}
            </button>
          )}

          <div className="w-px h-4 bg-current/15 mx-0.5 shrink-0" />

          {onOpenDeliveryBilling && (
            <button
              type="button"
              onClick={onOpenDeliveryBilling}
              title="Challan / Delivery Billing"
              className={`inline-flex items-center gap-1 px-2 py-1 ${
                isColorOs ? 'rounded-full' : isWindowsOs ? 'rounded-[4px]' : 'rounded-md'
              } text-[11px] font-medium border whitespace-nowrap shrink-0 transition-colors ${
                isLightShell
                  ? 'bg-white hover:bg-slate-50 border-slate-200 text-slate-700'
                  : 'bg-slate-800/80 hover:bg-slate-700 border-slate-700 text-slate-200'
              }`}
            >
              <FileText className="w-3 h-3 text-blue-500" />
              <span>Challan</span>
            </button>
          )}

          {onOpenSkippedOrders && (
            <button
              type="button"
              onClick={onOpenSkippedOrders}
              title="View Skipped Orders"
              className={`inline-flex items-center gap-1 px-2 py-1 ${
                isColorOs ? 'rounded-full' : isWindowsOs ? 'rounded-[4px]' : 'rounded-md'
              } text-[11px] font-medium border whitespace-nowrap shrink-0 transition-colors ${
                isLightShell
                  ? 'bg-white hover:bg-slate-50 border-slate-200 text-slate-700'
                  : 'bg-slate-800/80 hover:bg-slate-700 border-slate-700 text-slate-200'
              }`}
            >
              <ClipboardList className="w-3 h-3 text-amber-500" />
              <span>Skipped</span>
            </button>
          )}

          <button
            type="button"
            onClick={onOpenQrScanner}
            title="Scan Gate QR Slip"
            className={`inline-flex items-center gap-1 px-2 py-1 ${
              isColorOs ? 'rounded-full' : isWindowsOs ? 'rounded-[4px]' : 'rounded-md'
            } text-[11px] font-medium border whitespace-nowrap shrink-0 transition-colors ${
              isLightShell
                ? 'bg-white hover:bg-slate-50 border-slate-200 text-slate-700'
                : 'bg-slate-800/80 hover:bg-slate-700 border-slate-700 text-slate-200'
            }`}
          >
            <ScanLine className="w-3 h-3 text-sky-500" />
            <span>QR</span>
          </button>

          {onOpenWatchFolder && (
            <button
              type="button"
              onClick={onOpenWatchFolder}
              title="Watch Folder Auto-Sync"
              className={`inline-flex items-center gap-1 px-2 py-1 ${
                isColorOs ? 'rounded-full' : isWindowsOs ? 'rounded-[4px]' : 'rounded-md'
              } text-[11px] font-medium border whitespace-nowrap shrink-0 transition-colors ${
                isLightShell
                  ? 'bg-white hover:bg-slate-50 border-slate-200 text-slate-700'
                  : 'bg-slate-800/80 hover:bg-slate-700 border-slate-700 text-slate-200'
              }`}
            >
              <FolderSync className="w-3 h-3 text-emerald-500" />
              <span>Watch</span>
            </button>
          )}

          {onOpenBackupModal && (
            <button
              type="button"
              onClick={onOpenBackupModal}
              title="Backup / Trim / Restore"
              className={`inline-flex items-center gap-1 px-2 py-1 ${
                isColorOs ? 'rounded-full' : isWindowsOs ? 'rounded-[4px]' : 'rounded-md'
              } text-[11px] font-medium border whitespace-nowrap shrink-0 transition-colors ${
                isLightShell
                  ? 'bg-white hover:bg-slate-50 border-slate-200 text-slate-700'
                  : 'bg-slate-800/80 hover:bg-slate-700 border-slate-700 text-slate-200'
              }`}
            >
              <DatabaseBackup className="w-3 h-3 opacity-80" />
              <span>Backup</span>
            </button>
          )}

          {onOpenBrandStamp && (
            <button
              type="button"
              onClick={onOpenBrandStamp}
              title="Company Brand & Stamp"
              className={`inline-flex items-center gap-1 px-2 py-1 ${
                isColorOs ? 'rounded-full' : isWindowsOs ? 'rounded-[4px]' : 'rounded-md'
              } text-[11px] font-medium border whitespace-nowrap shrink-0 transition-colors ${
                isLightShell
                  ? 'bg-white hover:bg-slate-50 border-slate-200 text-slate-700'
                  : 'bg-slate-800/80 hover:bg-slate-700 border-slate-700 text-slate-200'
              }`}
            >
              <Stamp className="w-3 h-3 text-indigo-400" />
              <span>Stamp</span>
            </button>
          )}

          {onOpenThemeModal && (
            <button
              type="button"
              onClick={onOpenThemeModal}
              title="Themes & Display Size"
              className={`inline-flex items-center gap-1 px-2 py-1 ${
                isColorOs ? 'rounded-full' : isWindowsOs ? 'rounded-[4px]' : 'rounded-md'
              } text-[11px] font-medium border whitespace-nowrap shrink-0 transition-colors ${
                isLightShell
                  ? 'bg-white hover:bg-slate-50 border-slate-200 text-slate-700'
                  : 'bg-slate-800/80 hover:bg-slate-700 border-slate-700 text-slate-200'
              }`}
            >
              <Palette className="w-3 h-3 text-amber-500" />
              <span>Theme</span>
            </button>
          )}

          {onOpenAdminModal && (
            <button
              type="button"
              onClick={onOpenAdminModal}
              title="Admin Controls"
              className={`inline-flex items-center gap-1 px-2 py-1 ${
                isColorOs ? 'rounded-full' : isWindowsOs ? 'rounded-[4px]' : 'rounded-md'
              } text-[11px] font-medium border whitespace-nowrap shrink-0 transition-colors ${
                isLightShell
                  ? 'bg-purple-50 hover:bg-purple-100 border-purple-200 text-purple-900'
                  : 'bg-purple-500/15 hover:bg-purple-500/25 border-purple-400/40 text-purple-200'
              }`}
            >
              <ShieldAlert className="w-3 h-3 text-purple-500" />
              <span>Admin</span>
            </button>
          )}
        </div>

        {/* OS Window Multi-Tab Strip (Safari Capsules vs ColorOS Pills vs Windows 11 Edge Tabs) */}
        <div
          className={`no-print gd-os-window-tabs px-2.5 ${
            isWindowsOs ? 'pt-1.5 pb-0' : 'py-1.5'
          } border-b flex items-center gap-1 overflow-x-auto no-scrollbar select-none ${
            isColorOs
              ? isLightShell
                ? 'bg-[#effbf8] border-teal-200/70 text-slate-700'
                : 'bg-[#081d23] border-teal-500/20 text-slate-300'
              : isLightShell
              ? 'bg-slate-50/90 border-slate-200 text-slate-700'
              : 'bg-slate-900/80 border-slate-800 text-slate-300'
          }`}
        >
          {navItems.map((item) => {
            const Icon = item.icon;
            const isActive = activeTab === item.id;
            const count = getTabCountLabel(item.id);
            const iconBg = SHEET_TAB_COLORS[item.id] || '#0284c7';
            return (
              <button
                key={item.id}
                type="button"
                onClick={() => onSelectTab(item.id)}
                aria-current={isActive ? 'page' : undefined}
                title={`${item.label}${count ? ` (${count})` : ''} [${item.shortcut}]`}
                className={`gd-os-wintab relative inline-flex items-center gap-1.5 px-2.5 ${
                  isWindowsOs ? 'py-1.5 rounded-t-[6px] rounded-b-none' : isColorOs ? 'py-1 rounded-full' : 'py-1 rounded-lg'
                } text-[11.5px] font-semibold whitespace-nowrap shrink-0 transition-all ${
                  isActive
                    ? isColorOs
                      ? 'bg-gradient-to-r from-[#00a884] to-[#0ea5e9] text-white shadow-sm'
                      : isAppleOs
                      ? isLightShell
                        ? 'bg-white text-slate-950 shadow-sm ring-1 ring-slate-300'
                        : 'bg-slate-800 text-white shadow-sm ring-1 ring-white/15'
                      : isLightShell
                      ? 'bg-white text-slate-950 border-t border-x border-slate-300'
                      : 'bg-[#1e212b] text-white border-t border-x border-white/15'
                    : isLightShell
                    ? 'hover:bg-white/75 text-slate-600 hover:text-slate-900'
                    : 'hover:bg-slate-800/60 text-slate-400 hover:text-slate-100'
                }`}
              >
                <OsNativeAppIcon
                  edition={osEdition}
                  color={isColorOs && isActive ? 'rgba(255,255,255,0.22)' : iconBg}
                  sizeClass="w-4 h-4"
                >
                  <Icon className="w-2.5 h-2.5" />
                </OsNativeAppIcon>
                <span>{item.label}</span>
                {count && (
                  <span
                    className={`font-mono-num text-[10px] px-1 rounded ${
                      isActive
                        ? isColorOs
                          ? 'bg-white/20 text-white'
                          : isLightShell
                          ? 'bg-sky-50 text-sky-800'
                          : 'bg-sky-500/20 text-sky-200'
                        : 'opacity-70'
                    }`}
                  >
                    {count}
                  </span>
                )}
                {isActive && isWindowsOs && (
                  <span
                    className="absolute bottom-0 left-1.5 right-1.5 h-[2.5px] rounded-t"
                    style={{ backgroundColor: '#4cc2ff' }}
                  />
                )}
              </button>
            );
          })}
          <button
            type="button"
            onClick={onOpenStartMenu}
            title="Open All OS Applications Launcher"
            aria-label="All OS Applications"
            className={`ml-0.5 w-7 h-7 ${
              isColorOs ? 'rounded-full' : isWindowsOs ? 'rounded-[4px]' : 'rounded-lg'
            } flex items-center justify-center shrink-0 transition-colors ${
              isLightShell
                ? 'hover:bg-white text-slate-600 hover:text-slate-900'
                : 'hover:bg-slate-800 text-slate-400 hover:text-white'
            }`}
          >
            <Plus className="w-3.5 h-3.5" />
          </button>
        </div>

        {/* Window Content Viewport (Single or 2-Pane Split View) */}
        <div
          className={`gd-os-window-body flex-1 p-2 sm:p-3 lg:p-4 overflow-x-clip ${
            isLightShell ? 'text-slate-900' : 'text-slate-100'
          }`}
        >
          <div className={splitOpen ? 'grid grid-cols-1 lg:grid-cols-12 gap-3 items-start' : undefined}>
            <div className={splitOpen ? (winEqualSplit ? 'lg:col-span-6 min-w-0' : 'lg:col-span-8 min-w-0') : undefined}>
              <UniversalGridFlexSurface
                activeTab={activeTab}
                excelMode={false}
                layoutPrefs={layoutPrefs}
                hasCustomRowStyle={hasCustomGrid}
                onChangeLayoutPrefs={onChangeLayoutPrefs}
                tableColWidths={tableColWidths}
                onUpdateTableColWidths={onUpdateTableColWidths}
                tableBoxHeights={tableBoxHeights}
                onUpdateTableBoxHeights={onUpdateTableBoxHeights}
                defaultBoxMaxHeightPx={defaultBoxMaxHeightPx}
              >
                {children}
              </UniversalGridFlexSurface>
            </div>

            {splitOpen && (
              <aside
                className={`no-print ${winEqualSplit ? 'lg:col-span-6' : 'lg:col-span-4'} border p-3 space-y-3 lg:sticky lg:top-14 max-h-[76vh] overflow-y-auto ${
                  isColorOs
                    ? 'rounded-[22px]'
                    : isAppleOs
                    ? 'rounded-2xl'
                    : 'rounded-[6px]'
                } ${
                  isLightShell
                    ? 'bg-slate-50/95 border-slate-300 text-slate-900'
                    : 'bg-slate-900/90 border-white/15 text-slate-100'
                }`}
              >
                <div className="flex items-center justify-between gap-2 pb-2 border-b border-current/10">
                  <div className="flex items-center gap-1.5 min-w-0">
                    <PanelRight className="w-3.5 h-3.5 shrink-0" style={{ color: editionMeta.accentHex }} />
                    <span className="font-display font-bold text-xs truncate">
                      {isWindowsOs ? 'Windows Snap Companion' : 'Split View Companion'}
                    </span>
                  </div>
                  <div className="flex items-center gap-1 shrink-0">
                    {advanceSettings && onChangeAdvanceSettings && (
                      <button
                        type="button"
                        onClick={() =>
                          onChangeAdvanceSettings({
                            ...advanceSettings,
                            winSnapRatio: winEqualSplit ? '65_35' : '50_50',
                          })
                        }
                        title="Toggle Snap Split Ratio (65:35 / 50:50)"
                        className="px-1.5 py-0.5 rounded border border-current/15 text-[10px] font-mono-num font-bold hover:bg-current/10"
                      >
                        {winEqualSplit ? '50:50' : '65:35'}
                      </button>
                    )}
                    <button
                      type="button"
                      onClick={() => setSplitOpen(false)}
                      className="p-1 rounded hover:bg-current/10"
                      aria-label="Close split view"
                    >
                      <X className="w-3.5 h-3.5" />
                    </button>
                  </div>
                </div>

                {/* Live Counters & Quick Jump */}
                <div className="grid grid-cols-3 gap-1.5 text-center text-[11px]">
                  <button
                    type="button"
                    onClick={() => onSelectTab('demand_view')}
                    className="p-2 rounded-lg border border-current/12 bg-current/5 hover:bg-current/10"
                  >
                    <div className="font-mono-num font-bold text-sm">{distinctDemandCount}</div>
                    <div className="text-[10px] opacity-70">Demands</div>
                  </button>
                  <button
                    type="button"
                    onClick={() => onSelectTab('cleaned_data')}
                    className="p-2 rounded-lg border border-current/12 bg-current/5 hover:bg-current/10"
                  >
                    <div className="font-mono-num font-bold text-sm">{pendingRowCount}</div>
                    <div className="text-[10px] opacity-70">Pending</div>
                  </button>
                  <button
                    type="button"
                    onClick={onOpenDailyAudit}
                    className="p-2 rounded-lg border border-current/12 bg-current/5 hover:bg-current/10"
                  >
                    <div className={`font-mono-num font-bold text-sm ${hasAuditError ? 'text-rose-400' : ''}`}>
                      {auditIssueCount}
                    </div>
                    <div className="text-[10px] opacity-70">Audit</div>
                  </button>
                </div>

                {/* 1-Tap Actions */}
                <div className="grid grid-cols-2 gap-1.5 text-[11px]">
                  <button
                    type="button"
                    onClick={onOpenQuickPopup}
                    className="px-2 py-1.5 rounded-lg text-white font-semibold flex items-center justify-center gap-1"
                    style={{ backgroundColor: editionMeta.accentHex }}
                  >
                    <Plus className="w-3 h-3" /> Quick Input
                  </button>
                  <button
                    type="button"
                    onClick={onQuickSendAndCopyQueue}
                    className="px-2 py-1.5 rounded-lg border border-current/15 hover:bg-current/10 font-semibold flex items-center justify-center gap-1"
                  >
                    <Zap className="w-3 h-3 text-teal-400" /> VL01N Queue
                  </button>
                </div>

                {/* Live Pending Orders Quick Lookup */}
                <div className="space-y-1.5">
                  <div className="flex items-center justify-between text-[11px] font-semibold">
                    <span>Pending SAP Orders ({pendingRowCount})</span>
                    <button
                      type="button"
                      onClick={() => onSelectTab('cleaned_data')}
                      className="text-[10.5px] hover:underline"
                      style={{ color: editionMeta.accentHex }}
                    >
                      Open Sheet
                    </button>
                  </div>
                  <div className="flex items-center gap-1.5 px-2.5 py-1 rounded-lg border border-current/15 bg-current/5">
                    <Search className="w-3 h-3 opacity-60 shrink-0" />
                    <input
                      type="text"
                      value={splitQuery}
                      onChange={(e) => setSplitQuery(e.target.value)}
                      placeholder="Filter party, material, SO..."
                      className="flex-1 bg-transparent text-[11px] outline-none"
                    />
                  </div>
                  <div className="space-y-1 max-h-64 overflow-y-auto pr-0.5">
                    {filteredCompanionRows.length === 0 ? (
                      <div className="text-[11px] opacity-65 py-4 text-center">
                        No pending SAP lines match.
                      </div>
                    ) : (
                      filteredCompanionRows.map((row) => (
                        <div
                          key={row.id}
                          className="p-2 rounded-lg border border-current/10 bg-current/5 text-[11px] space-y-0.5"
                        >
                          <div className="flex items-center justify-between gap-2">
                            <span className="font-semibold truncate">{row.partyName}</span>
                            <span className="font-mono-num font-bold shrink-0 text-sky-400">
                              {row.openQuantity}
                            </span>
                          </div>
                          <div className="text-[10px] opacity-70 truncate">
                            {row.productDescription} · SO {row.salesOrder}
                          </div>
                        </div>
                      ))
                    )}
                  </div>
                </div>
              </aside>
            )}
          </div>
        </div>
      </div>
      </div>

      {/* macOS Sequoia Bottom-Right Hot Corner Sensor */}
      {isAppleOs && advanceSettings && advanceSettings.macHotCornerAction !== 'none' && (
        <button
          type="button"
          onClick={triggerHotCorner}
          onMouseEnter={() => {
            setHotCornerHover(true);
            if (hotCornerTimerRef.current !== null) window.clearTimeout(hotCornerTimerRef.current);
            hotCornerTimerRef.current = window.setTimeout(() => {
              triggerHotCorner();
              setHotCornerHover(false);
            }, 650);
          }}
          onMouseLeave={() => {
            setHotCornerHover(false);
            if (hotCornerTimerRef.current !== null) {
              window.clearTimeout(hotCornerTimerRef.current);
              hotCornerTimerRef.current = null;
            }
          }}
          title={`macOS Hot Corner (${advanceSettings.macHotCornerAction}) — Tap or pause to trigger`}
          className={`no-print fixed right-2 bottom-2 z-30 inline-flex items-center gap-1 px-2 py-1 rounded-full border backdrop-blur-xl text-[10px] font-semibold transition-all ${
            hotCornerHover
              ? 'bg-[#007aff] text-white border-[#007aff] shadow-lg scale-105'
              : isLightShell
              ? 'bg-white/70 text-slate-700 border-slate-300/80 opacity-65 hover:opacity-100'
              : 'bg-slate-900/75 text-slate-200 border-white/15 opacity-65 hover:opacity-100'
          }`}
        >
          <CornerDownRight className="w-3 h-3" />
          <span className="capitalize">{advanceSettings.macHotCornerAction}</span>
        </button>
      )}

      {/* ColorOS 15 Right-Edge Smart Sidebar */}
      {isColorOs && (advanceSettings?.colorOsSmartSidebar ?? true) && (
        <div className="no-print fixed right-1.5 top-1/2 -translate-y-1/2 z-30 flex items-center gap-1.5">
          {edgeBarOpen && (
            <div
              className={`gd-os-popover-enter p-1.5 rounded-[24px] border backdrop-blur-2xl shadow-2xl flex flex-col gap-1.5 ${
                isLightShell
                  ? 'bg-white/92 border-teal-200 text-slate-900'
                  : 'bg-[#082028]/92 border-teal-400/30 text-slate-100'
              }`}
            >
              {[
                { label: 'Quick', icon: Plus, color: '#00a884', run: onOpenQuickPopup },
                ...(onOpenRemoteBot
                  ? [{ label: 'Bot', icon: Bot, color: remoteBotRunning ? '#059669' : '#4f46e5', run: onOpenRemoteBot }]
                  : []),
                { label: 'Queue', icon: Zap, color: '#0ea5e9', run: onQuickSendAndCopyQueue },
                { label: 'QR', icon: QrCode, color: '#6366f1', run: onOpenQrScanner },
                { label: 'Audit', icon: ShieldCheck, color: '#10b981', run: onOpenDailyAudit },
                ...(onOpenClipboardHistory
                  ? [{ label: 'Clip', icon: ClipboardPaste, color: '#0284c7', run: onOpenClipboardHistory }]
                  : []),
                ...(onOpenShiftNotes
                  ? [{ label: 'Notes', icon: StickyNote, color: '#f59e0b', run: onOpenShiftNotes }]
                  : []),
                ...(advanceSettings && onChangeAdvanceSettings
                  ? [
                      {
                        label: 'Night',
                        icon: Eye,
                        color: advanceSettings.nightLight ? '#d97706' : '#64748b',
                        run: () =>
                          onChangeAdvanceSettings({
                            ...advanceSettings,
                            nightLight: !advanceSettings.nightLight,
                          }),
                      },
                    ]
                  : []),
                ...(onLockOsScreen ? [{ label: 'Lock', icon: Lock, color: '#e11d48', run: onLockOsScreen }] : []),
              ].map((item) => {
                const Icon = item.icon;
                return (
                  <button
                    key={item.label}
                    type="button"
                    onClick={() => {
                      setEdgeBarOpen(false);
                      item.run();
                    }}
                    title={`ColorOS Smart Bar — ${item.label}`}
                    className="flex flex-col items-center gap-0.5 p-1 rounded-2xl hover:bg-current/10 transition-transform active:scale-95"
                  >
                    <OsNativeAppIcon edition="color_os" color={item.color} sizeClass="w-8 h-8">
                      <Icon className="w-3.5 h-3.5" />
                    </OsNativeAppIcon>
                    <span className="text-[9px] font-bold">{item.label}</span>
                  </button>
                );
              })}
            </div>
          )}
          <button
            type="button"
            onClick={() => setEdgeBarOpen((v) => !v)}
            title="ColorOS 15 Smart Edge Sidebar"
            aria-label="Toggle ColorOS Smart Edge Sidebar"
            className={`w-2.5 h-16 rounded-full border backdrop-blur-md transition-all hover:w-3.5 ${
              edgeBarOpen
                ? 'bg-[#00a884] border-teal-300 shadow-lg'
                : isLightShell
                ? 'bg-teal-600/45 border-teal-500/40'
                : 'bg-teal-400/45 border-teal-300/30'
            }`}
          />
        </div>
      )}
    </div>
  );
};

export interface OsBottomDockProps {
  navItems: ExcelSheetNavItem[];
  pinnedTabs: SheetTabId[];
  activeTab: SheetTabId;
  onSelectTab: (tabId: SheetTabId) => void;
  getTabCountLabel: (id: SheetTabId) => string;
  osEdition: OsEditionId;
  onChangeOsEdition: (id: OsEditionId) => void;
  wallpaperId: OsWallpaperId;
  onChangeWallpaper: (id: OsWallpaperId) => void;
  desktopMinimized: boolean;
  onToggleDesktopMinimized: () => void;
  startMenuOpen: boolean;
  onToggleStartMenu: () => void;
  onOpenQuickPopup: () => void;
  onOpenDailyAudit: () => void;
  auditIssueCount: number;
  onOpenCloudModal: () => void;
  onOpenOsSettings: () => void;
  onOpenPowerMenu: () => void;
  onSwitchToSapMode: () => void;
  onSwitchToExcelMode: () => void;
  onExitOsMode: () => void;
  canGoBack?: boolean;
  onGoBack?: () => void;
  onOpenRemoteBot?: () => void;
  remoteBotRunning?: boolean;
  remotePcOnline?: boolean;
}

export const OsBottomDock: React.FC<OsBottomDockProps> = ({
  navItems,
  pinnedTabs,
  activeTab,
  onSelectTab,
  getTabCountLabel,
  osEdition,
  onChangeOsEdition,
  wallpaperId,
  onChangeWallpaper,
  desktopMinimized,
  onToggleDesktopMinimized,
  startMenuOpen,
  onToggleStartMenu,
  onOpenQuickPopup,
  onOpenDailyAudit,
  auditIssueCount,
  onOpenCloudModal,
  onOpenOsSettings,
  onOpenPowerMenu,
  onSwitchToSapMode,
  onSwitchToExcelMode,
  onExitOsMode,
  canGoBack = false,
  onGoBack,
  onOpenRemoteBot,
  remoteBotRunning = false,
  remotePcOnline = false,
}) => {
  const nowClock = useOsSystemClock(true);
  const battery = useOsSystemBattery(true);
  const isOnline = useOsNetworkOnline();
  const wallpaper = getOsWallpaperPreset(wallpaperId);
  const isAppleOs = osEdition === 'apple_os';
  const isColorOs = osEdition === 'color_os';
  const isWindowsOs = osEdition === 'windows_os';
  const isLightShell = wallpaper.isLight;
  const isLowBattery = battery.supported && battery.level !== null && battery.level <= 20;
  const BatteryIcon = battery.charging ? BatteryCharging : isLowBattery ? BatteryLow : Battery;

  const timeLabel = nowClock.toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' });
  const winDateLabel = nowClock.toLocaleDateString([], { day: '2-digit', month: '2-digit', year: 'numeric' });

  const cycleWallpaper = () => {
    const idx = OS_WALLPAPERS.findIndex((w) => w.id === wallpaperId);
    const next = OS_WALLPAPERS[(idx + 1) % OS_WALLPAPERS.length];
    onChangeWallpaper(next.id);
  };

  const dockItems = useMemo(() => {
    const byId = new Map(navItems.map((n) => [n.id, n]));
    const list: ExcelSheetNavItem[] = [];
    const seen = new Set<SheetTabId>();
    for (const id of pinnedTabs) {
      const found = byId.get(id);
      if (found && !seen.has(id)) {
        seen.add(id);
        list.push(found);
      }
    }
    const activeItem = byId.get(activeTab);
    if (activeItem && !seen.has(activeTab)) {
      list.push(activeItem);
    }
    return list;
  }, [navItems, pinnedTabs, activeTab]);

  /* Windows 11 Pro: Full-Width Centered Taskbar Pinned Flush to Bottom Edge */
  if (isWindowsOs) {
    return (
      <div className="no-print fixed bottom-0 left-0 right-0 z-40">
        <nav
          aria-label="Windows 11 Taskbar"
          className={`gd-os-dock w-full h-12 border-t px-2.5 flex items-center justify-between gap-2 backdrop-blur-2xl select-none ${
            isLightShell
              ? 'bg-[#eff3f7]/94 border-slate-300 text-slate-900'
              : 'bg-[#171b24]/95 border-white/12 text-slate-100'
          }`}
        >
          {/* Left Taskbar: Quick Mode & Edition Pill */}
          <div className="hidden lg:flex items-center gap-1 shrink-0">
            <button
              type="button"
              onClick={onOpenOsSettings}
              className="px-2 py-1 rounded-[4px] bg-[#0078d4] text-white text-[10.5px] font-bold inline-flex items-center gap-1 hover:brightness-110"
              title="Open Windows 11 Settings"
            >
              <OsEditionMark edition="windows_os" className="w-3 h-3" />
              <span>Win 11 Pro</span>
            </button>
            <button
              type="button"
              onClick={onSwitchToSapMode}
              className="px-2 py-1 rounded-[4px] bg-[#0070f2] text-white text-[10.5px] font-bold"
            >
              SAP
            </button>
            <button
              type="button"
              onClick={onSwitchToExcelMode}
              className="px-2 py-1 rounded-[4px] bg-[#217346] text-white text-[10.5px] font-bold"
            >
              XL
            </button>
            <button
              type="button"
              onClick={onExitOsMode}
              className={`px-2 py-1 rounded-[4px] text-[10.5px] font-semibold ${
                isLightShell ? 'bg-slate-200 text-slate-800' : 'bg-white/10 text-white'
              }`}
            >
              Std
            </button>
          </div>

          {/* Center Taskbar: Windows Start + Search + Pinned Flat Fluent Icons */}
          <div className="flex-1 min-w-0 overflow-x-auto no-scrollbar flex items-center">
            <div className="flex items-center gap-1 mx-auto">
              <button
                type="button"
                onClick={onToggleStartMenu}
                title="Start Menu (Windows 11)"
                className={`gd-os-dock-item w-9 h-9 rounded-[4px] flex items-center justify-center shrink-0 ${
                  startMenuOpen ? 'bg-white/15 ring-1 ring-[#4cc2ff]/60' : 'hover:bg-current/10'
                }`}
              >
                <OsEditionMark edition="windows_os" className="w-5 h-5" />
              </button>

              <button
                type="button"
                onClick={onToggleDesktopMinimized}
                title={desktopMinimized ? 'Restore Active Window' : 'Task View / Show Desktop'}
                className={`gd-os-dock-item w-9 h-9 rounded-[4px] flex items-center justify-center shrink-0 ${
                  desktopMinimized ? 'bg-white/15 ring-1 ring-[#4cc2ff]/60' : 'hover:bg-current/10'
                }`}
              >
                <Monitor className="w-4 h-4 opacity-90" />
              </button>

              <div className="w-px h-6 bg-current/15 mx-1 shrink-0" />

              {dockItems.map((item) => {
                const Icon = item.icon;
                const isActive = !desktopMinimized && activeTab === item.id;
                const count = getTabCountLabel(item.id);
                return (
                  <button
                    key={item.id}
                    type="button"
                    onClick={() => onSelectTab(item.id)}
                    title={`${item.label}${count ? ` (${count})` : ''} [${item.shortcut}]`}
                    className={`gd-os-dock-item relative h-9 px-2 rounded-[4px] flex items-center gap-1.5 shrink-0 transition-colors ${
                      isActive ? 'bg-current/12' : 'hover:bg-current/8'
                    }`}
                  >
                    <OsNativeAppIcon
                      edition="windows_os"
                      color={SHEET_TAB_COLORS[item.id] || '#4cc2ff'}
                      sizeClass="w-6 h-6"
                    >
                      <Icon className="w-3.5 h-3.5" />
                    </OsNativeAppIcon>
                    <span className="hidden 2xl:inline text-[11px] font-medium whitespace-nowrap max-w-[88px] truncate">
                      {item.label}
                    </span>
                    {isActive && (
                      <span className="absolute bottom-0.5 left-1/2 -translate-x-1/2 w-4 h-[3px] rounded-full bg-[#4cc2ff]" />
                    )}
                  </button>
                );
              })}

              <div className="w-px h-6 bg-current/15 mx-1 shrink-0" />

              {canGoBack && onGoBack && (
                <button
                  type="button"
                  onClick={onGoBack}
                  title="Wapas pichhli screen par jayein"
                  className="gd-os-dock-item w-9 h-9 rounded-[4px] flex items-center justify-center hover:bg-current/10 shrink-0"
                >
                  <ArrowLeft className="w-4 h-4" />
                </button>
              )}

              {onOpenRemoteBot && (
                <button
                  type="button"
                  onClick={onOpenRemoteBot}
                  title="Remote SAP Bot (Phone ↔ PC)"
                  className="gd-os-dock-item relative w-9 h-9 rounded-[4px] flex items-center justify-center hover:bg-current/10 shrink-0"
                >
                  <OsNativeAppIcon
                    edition="windows_os"
                    color={remoteBotRunning ? '#059669' : '#4f46e5'}
                    sizeClass="w-6 h-6"
                  >
                    <Bot className="w-3.5 h-3.5" />
                  </OsNativeAppIcon>
                  {remoteBotRunning && (
                    <span className="absolute top-0.5 right-0.5 w-2 h-2 rounded-full bg-emerald-400 animate-ping" />
                  )}
                </button>
              )}

              <button
                type="button"
                onClick={onOpenQuickPopup}
                title="Quick Input Popup [F4]"
                className="gd-os-dock-item w-9 h-9 rounded-[4px] flex items-center justify-center hover:bg-current/10 shrink-0"
              >
                <OsNativeAppIcon edition="windows_os" color="#6366f1" sizeClass="w-6 h-6">
                  <Layers className="w-3.5 h-3.5" />
                </OsNativeAppIcon>
              </button>

              <button
                type="button"
                onClick={onOpenDailyAudit}
                title={`Daily Audit (${auditIssueCount})`}
                className="gd-os-dock-item relative w-9 h-9 rounded-[4px] flex items-center justify-center hover:bg-current/10 shrink-0"
              >
                <OsNativeAppIcon edition="windows_os" color="#10b981" sizeClass="w-6 h-6">
                  <ShieldCheck className="w-3.5 h-3.5" />
                </OsNativeAppIcon>
                {auditIssueCount > 0 && (
                  <span className="absolute top-0.5 right-0.5 min-w-[14px] h-3.5 px-1 rounded-full bg-amber-500 text-slate-950 font-mono-num text-[9px] font-bold flex items-center justify-center">
                    {auditIssueCount}
                  </span>
                )}
              </button>

              <button
                type="button"
                onClick={onOpenCloudModal}
                title="Cloud Workspace Sync"
                className="gd-os-dock-item w-9 h-9 rounded-[4px] flex items-center justify-center hover:bg-current/10 shrink-0"
              >
                <OsNativeAppIcon edition="windows_os" color="#38bdf8" sizeClass="w-6 h-6">
                  <Cloud className="w-3.5 h-3.5" />
                </OsNativeAppIcon>
              </button>
            </div>
          </div>

          {/* Right System Tray: Settings, Power, Wi-Fi/Sound, Windows Clock + Desktop Peek */}
          <div className="flex items-center gap-1 shrink-0">
            <button
              type="button"
              onClick={cycleWallpaper}
              title={`Cycle Wallpaper (${wallpaper.label})`}
              className="p-1.5 rounded-[4px] hover:bg-current/10"
            >
              <Palette className="w-3.5 h-3.5 text-amber-400" />
            </button>
            <button
              type="button"
              onClick={onOpenOsSettings}
              title="Windows 11 Settings"
              className="p-1.5 rounded-[4px] hover:bg-current/10"
            >
              <Settings className="w-3.5 h-3.5 text-[#4cc2ff]" />
            </button>
            <button
              type="button"
              onClick={onOpenPowerMenu}
              title="Power Options"
              className="p-1.5 rounded-[4px] hover:bg-rose-600 hover:text-white text-rose-400 transition-colors"
            >
              <Power className="w-3.5 h-3.5" />
            </button>
            <div
              className="hidden sm:flex items-center gap-1.5 px-2 py-1 rounded-[4px] hover:bg-current/10"
              title={`${isOnline ? 'Online' : 'Offline'}${
                battery.supported && battery.level !== null
                  ? ` · Battery ${battery.level}%${battery.charging ? ' (Charging)' : ''}`
                  : ''
              }`}
            >
              {isOnline ? (
                <Wifi className="w-3.5 h-3.5 opacity-80" />
              ) : (
                <WifiOff className="w-3.5 h-3.5 text-rose-400" />
              )}
              <Volume2 className="w-3.5 h-3.5 opacity-80" />
              {battery.supported && battery.level !== null && (
                <span className="inline-flex items-center gap-0.5 font-mono-num text-[10px]">
                  <BatteryIcon
                    className={`w-3.5 h-3.5 ${
                      battery.charging
                        ? 'text-emerald-400'
                        : isLowBattery
                        ? 'text-rose-400'
                        : 'opacity-85'
                    }`}
                  />
                  <span>{battery.level}%</span>
                </span>
              )}
            </div>
            <div className="hidden sm:flex flex-col items-end leading-tight px-1.5 font-mono-num text-[10.5px]">
              <span className="font-semibold">{timeLabel}</span>
              <span className="text-[9.5px] opacity-70">{winDateLabel}</span>
            </div>
            <button
              type="button"
              onClick={onToggleDesktopMinimized}
              title="Show Desktop"
              aria-label="Show desktop"
              className="w-1.5 h-7 border-l border-current/25 hover:bg-current/15 ml-0.5"
            />
          </div>
        </nav>
      </div>
    );
  }

  /* Apple macOS Sequoia Floating Icon Dock vs ColorOS 15 Aquamorphic Capsule Dock */
  return (
    <div className="no-print fixed bottom-1.5 left-0 right-0 z-40 px-2 flex flex-col items-center gap-1 pointer-events-none">
      <nav
        aria-label={isAppleOs ? 'macOS Dock' : 'ColorOS Floating Dock'}
        className={`gd-os-dock pointer-events-auto max-w-full overflow-x-auto no-scrollbar flex items-center ${
          isAppleOs
            ? 'gap-1.5 px-3 py-1.5 rounded-[22px]'
            : 'gap-2 px-3.5 py-1.5 rounded-full'
        } border backdrop-blur-2xl shadow-2xl ${
          isColorOs
            ? isLightShell
              ? 'bg-gradient-to-r from-[#eafcf7]/94 via-white/95 to-[#e8f8fd]/94 border-teal-300 text-slate-900'
              : 'bg-gradient-to-r from-[#082027]/94 via-[#0d2a33]/94 to-[#082027]/94 border-teal-400/30 text-slate-100'
            : isLightShell
            ? 'bg-white/75 border-slate-300/80 text-slate-900'
            : 'bg-slate-950/68 border-white/18 text-slate-100'
        }`}
      >
        {/* Launchpad / App Drawer Icon */}
        <button
          type="button"
          onClick={onToggleStartMenu}
          title={isAppleOs ? 'macOS Launchpad' : 'ColorOS 15 App Drawer'}
          className={`gd-os-dock-item relative ${
            isAppleOs ? 'w-10 h-10 rounded-[24%]' : 'w-9 h-9 rounded-full'
          } flex items-center justify-center shrink-0 ${
            startMenuOpen ? 'ring-2 ring-sky-400 bg-current/15' : 'hover:bg-current/10'
          }`}
        >
          <OsEditionMark edition={osEdition} className="w-5 h-5" />
        </button>

        {/* Finder / Desktop Home */}
        <button
          type="button"
          onClick={onToggleDesktopMinimized}
          title={desktopMinimized ? 'Restore Active Window' : isAppleOs ? 'Finder' : 'Home Screen'}
          className={`gd-os-dock-item relative ${
            isAppleOs ? 'w-10 h-10 rounded-[24%]' : 'w-9 h-9 rounded-full'
          } flex items-center justify-center shrink-0 ${
            desktopMinimized ? 'ring-2 ring-sky-400 bg-current/15' : 'hover:bg-current/10'
          }`}
        >
          {isAppleOs ? (
            <OsFinderFaceGlyph edition="apple_os" className="w-8 h-8" />
          ) : (
            <Monitor className="w-4 h-4 text-[#00a884]" />
          )}
        </button>

        <div className="w-px h-7 bg-current/18 mx-0.5 shrink-0" />

        {/* Pinned & Running OS App Icons (Icon-only macOS vs Aquamorphic ColorOS) */}
        {dockItems.map((item) => {
          const Icon = item.icon;
          const isActive = !desktopMinimized && activeTab === item.id;
          const count = getTabCountLabel(item.id);
          return (
            <button
              key={item.id}
              type="button"
              onClick={() => onSelectTab(item.id)}
              title={`${item.label}${count ? ` (${count})` : ''} [${item.shortcut}]`}
              className={`gd-os-dock-item group relative flex items-center justify-center shrink-0 ${
                isAppleOs ? 'w-10 h-10 rounded-[24%]' : 'h-9 px-1.5 rounded-full gap-1.5'
              } ${
                isColorOs && isActive ? 'bg-[#00a884]/18 ring-1 ring-[#00a884]/70' : ''
              }`}
            >
              <OsNativeAppIcon
                edition={osEdition}
                color={SHEET_TAB_COLORS[item.id] || '#0284c7'}
                sizeClass={isAppleOs ? 'w-9 h-9' : 'w-7 h-7'}
              >
                <Icon className={isAppleOs ? 'w-4.5 h-4.5' : 'w-3.5 h-3.5'} />
              </OsNativeAppIcon>
              {isColorOs && (
                <span className="hidden xl:inline text-[11px] font-semibold whitespace-nowrap max-w-[82px] truncate">
                  {item.label}
                </span>
              )}
              {isActive && (
                isAppleOs ? (
                  <span className="absolute -bottom-1 left-1/2 -translate-x-1/2 w-1.5 h-1.5 rounded-full bg-current opacity-90" />
                ) : (
                  <span className="absolute -bottom-0.5 left-1/2 -translate-x-1/2 w-4 h-[3px] rounded-full bg-[#00a884]" />
                )
              )}
            </button>
          );
        })}

        <div className="w-px h-7 bg-current/18 mx-0.5 shrink-0" />

        {/* Utility Dock Shortcuts */}
        {canGoBack && onGoBack && (
          <button
            type="button"
            onClick={onGoBack}
            title="Wapas pichhli screen par jayein"
            className="gd-os-dock-item flex items-center justify-center shrink-0"
          >
            <OsNativeAppIcon edition={osEdition} color="#334155" sizeClass={isAppleOs ? 'w-9 h-9' : 'w-8 h-8'}>
              <ArrowLeft className="w-4 h-4" />
            </OsNativeAppIcon>
          </button>
        )}

        {onOpenRemoteBot && (
          <button
            type="button"
            onClick={onOpenRemoteBot}
            title="Phone ↔ PC Remote SAP Bot Control"
            className={`gd-os-dock-item relative flex items-center justify-center shrink-0 ${
              isColorOs
                ? 'px-2 py-0.5 rounded-full gap-1 bg-indigo-600/90 text-white shadow-sm'
                : ''
            }`}
          >
            <OsNativeAppIcon
              edition={osEdition}
              color={remoteBotRunning ? '#059669' : '#4f46e5'}
              sizeClass={isAppleOs ? 'w-9 h-9' : 'w-7 h-7'}
            >
              <Bot className="w-4 h-4" />
            </OsNativeAppIcon>
            {isColorOs && <span className="text-[11px] font-bold pr-1">Bot</span>}
            {(remoteBotRunning || remotePcOnline) && (
              <span
                className={`absolute -top-0.5 -right-0.5 w-2.5 h-2.5 rounded-full border border-white ${
                  remoteBotRunning ? 'bg-emerald-400 animate-ping' : 'bg-emerald-400'
                }`}
              />
            )}
          </button>
        )}

        <button
          type="button"
          onClick={onOpenQuickPopup}
          title="Quick Input Popup [F4]"
          className="gd-os-dock-item flex items-center justify-center shrink-0"
        >
          <OsNativeAppIcon edition={osEdition} color="#4f46e5" sizeClass={isAppleOs ? 'w-9 h-9' : 'w-8 h-8'}>
            <Layers className="w-4 h-4" />
          </OsNativeAppIcon>
        </button>

        <button
          type="button"
          onClick={onOpenDailyAudit}
          title={`Daily Audit (${auditIssueCount})`}
          className="gd-os-dock-item relative flex items-center justify-center shrink-0"
        >
          <OsNativeAppIcon edition={osEdition} color="#059669" sizeClass={isAppleOs ? 'w-9 h-9' : 'w-8 h-8'}>
            <ShieldCheck className="w-4 h-4" />
          </OsNativeAppIcon>
          {auditIssueCount > 0 && (
            <span className="absolute -top-1 -right-1 min-w-[16px] h-4 px-1 rounded-full bg-amber-500 text-slate-950 font-mono-num text-[9.5px] font-bold flex items-center justify-center">
              {auditIssueCount}
            </span>
          )}
        </button>

        <button
          type="button"
          onClick={onOpenCloudModal}
          title="Cloud Workspace Sync"
          className="gd-os-dock-item flex items-center justify-center shrink-0"
        >
          <OsNativeAppIcon edition={osEdition} color="#0284c7" sizeClass={isAppleOs ? 'w-9 h-9' : 'w-8 h-8'}>
            <Cloud className="w-4 h-4" />
          </OsNativeAppIcon>
        </button>

        <button
          type="button"
          onClick={cycleWallpaper}
          title={`Cycle Wallpaper (Current: ${wallpaper.label})`}
          className="gd-os-dock-item flex items-center justify-center shrink-0"
        >
          <OsNativeAppIcon edition={osEdition} color="#d97706" sizeClass={isAppleOs ? 'w-9 h-9' : 'w-8 h-8'}>
            <Palette className="w-4 h-4" />
          </OsNativeAppIcon>
        </button>

        <button
          type="button"
          onClick={onOpenOsSettings}
          title="OS Settings (Animations, Lock PIN, Wallpapers)"
          className="gd-os-dock-item flex items-center justify-center shrink-0"
        >
          <OsNativeAppIcon edition={osEdition} color="#475569" sizeClass={isAppleOs ? 'w-9 h-9' : 'w-8 h-8'}>
            <Settings className="w-4 h-4" />
          </OsNativeAppIcon>
        </button>

        <button
          type="button"
          onClick={onOpenPowerMenu}
          title="Power Off / Restart / Lock Screen"
          className="gd-os-dock-item flex items-center justify-center shrink-0"
        >
          <OsNativeAppIcon edition={osEdition} color="#e11d48" sizeClass={isAppleOs ? 'w-9 h-9' : 'w-8 h-8'}>
            <Power className="w-4 h-4" />
          </OsNativeAppIcon>
        </button>

        <div className="hidden md:flex items-center gap-1 pl-1 border-l border-current/15 shrink-0">
          <button
            type="button"
            onClick={() =>
              onChangeOsEdition(
                osEdition === 'apple_os'
                  ? 'color_os'
                  : osEdition === 'color_os'
                  ? 'windows_os'
                  : 'apple_os'
              )
            }
            title="Cycle OS Edition (macOS / ColorOS 15 / Windows 11)"
            className="inline-flex items-center gap-1 px-2 py-1 rounded-full text-[10.5px] font-bold text-white shadow-xs"
            style={{ backgroundColor: getOsEditionPreset(osEdition).accentHex }}
          >
            <OsEditionMark edition={osEdition} className="w-3 h-3" />
            <span>{getOsEditionPreset(osEdition).shortLabel}</span>
          </button>
          <button
            type="button"
            onClick={onSwitchToSapMode}
            title="SAP Latest View [F8]"
            className="px-2 py-1 rounded-lg bg-[#0070f2] hover:bg-[#0057c2] text-white text-[10.5px] font-bold"
          >
            SAP
          </button>
          <button
            type="button"
            onClick={onSwitchToExcelMode}
            title="Excel View [Ctrl+Alt+X]"
            className="px-2 py-1 rounded-lg bg-[#217346] hover:bg-[#185c37] text-white text-[10.5px] font-bold"
          >
            XL
          </button>
          <button
            type="button"
            onClick={onExitOsMode}
            title="Normal Standard View [Ctrl+Alt+O]"
            className={`px-2 py-1 rounded-lg text-[10.5px] font-semibold ${
              isLightShell ? 'bg-slate-200 text-slate-800' : 'bg-white/15 text-white'
            }`}
          >
            Std
          </button>
        </div>
      </nav>

      {/* ColorOS 17.0 Interactive Bottom Gesture Bar (Tap to toggle Mobile Home Screen / Active App) */}
      {isColorOs && (
        <button
          type="button"
          onClick={onToggleDesktopMinimized}
          title={desktopMinimized ? 'Return to Dispatch App' : 'Home Gesture — ColorOS 17 Home Screen'}
          aria-label="Toggle ColorOS 17 Home Screen"
          className="px-6 py-1 rounded-full hover:bg-white/10 active:scale-95 transition-transform"
        >
          <span
            aria-hidden="true"
            className={`block w-28 h-1 rounded-full ${isLightShell ? 'bg-slate-900/45' : 'bg-white/55'}`}
          />
        </button>
      )}
    </div>
  );
};
