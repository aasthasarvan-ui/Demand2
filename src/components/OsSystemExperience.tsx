import React, { useEffect, useMemo, useState } from 'react';
import {
  Battery,
  BatteryCharging,
  BatteryLow,
  BellOff,
  Calculator,
  Check,
  ChevronRight,
  ClipboardList,
  ClipboardPaste,
  Clock,
  Columns2,
  Copy,
  CornerDownRight,
  Delete,
  Eye,
  Flame,
  Focus,
  Grid3X3,
  KeyRound,
  Laptop,
  Lock,
  Monitor,
  Palette,
  PanelLeft,
  Pin,
  PinOff,
  Plus,
  Power,
  RefreshCw,
  RotateCw,
  Search,
  Settings,
  Shield,
  SlidersHorizontal,
  Sparkles,
  StickyNote,
  Trash2,
  Unlock,
  User,
  WifiOff,
  X,
  ZoomIn,
  ZoomOut,
} from 'lucide-react';
import { checkServiceWorkerUpdateNow } from './PWAInstallControls';
import {
  useOsNetworkOnline,
  useOsSystemBattery,
  useOsSystemClock,
} from '../utils/osSystemTelemetry';

function triggerOsHaptic(ms = 10): void {
  try {
    if (typeof navigator !== 'undefined' && typeof navigator.vibrate === 'function') {
      navigator.vibrate(ms);
    }
  } catch {
    // ignore unsupported vibration errors
  }
}
import { DeskMode, UserRolePreset } from '../types/demand';
import { TableDensityMode } from '../utils/appThemes';
import {
  getOsEditionPreset,
  getOsWallpaperPreset,
  OS_EDITIONS,
  OS_WALLPAPERS,
  OsEditionId,
  OsEditionMark,
  OsNativeAppIcon,
  OsNativeSwitch,
  OsWallpaperId,
} from './OsWorkspaceChrome';

const OS_LOCK_PIN_STORAGE_KEY = 'gaadidispatch_v27_os_lock_pin';
const OS_MOTION_STORAGE_KEY = 'gaadidispatch_v27_os_animations';
const OS_ADVANCE_STORAGE_KEY = 'gaadidispatch_v28_os_advance_settings';
const OS_SHIFT_NOTES_STORAGE_KEY = 'gaadidispatch_v28_os_shift_notes';

export type AutoLockMinutes = 0 | 1 | 2 | 5 | 15;
export type MacHotCornerAction = 'none' | 'lock' | 'desktop' | 'spotlight' | 'split';
export type ColorOsPerformanceMode = 'balanced' | 'gt_boost' | 'power_saver';
export type WinSnapRatio = '65_35' | '50_50';

export interface OsAdvanceSettings {
  autoLockMinutes: AutoLockMinutes;
  lockOnTabHide: boolean;
  nightLight: boolean;
  doNotDisturb: boolean;
  macStageManager: boolean;
  macHotCornerAction: MacHotCornerAction;
  colorOsSmartSidebar: boolean;
  colorOsAodClock: boolean;
  colorOsPerformanceMode: ColorOsPerformanceMode;
  winClipboardHistory: boolean;
  winSnapRatio: WinSnapRatio;
}

export const DEFAULT_OS_ADVANCE_SETTINGS: OsAdvanceSettings = {
  autoLockMinutes: 5,
  lockOnTabHide: false,
  nightLight: false,
  doNotDisturb: false,
  macStageManager: true,
  macHotCornerAction: 'lock',
  colorOsSmartSidebar: true,
  colorOsAodClock: true,
  colorOsPerformanceMode: 'balanced',
  winClipboardHistory: true,
  winSnapRatio: '65_35',
};

export interface OsClipboardItem {
  id: string;
  text: string;
  copiedAtIso: string;
  pinned?: boolean;
}

export type OsShiftNoteTag = 'Gate' | 'Hold' | 'Phone' | 'Shift';

export interface OsShiftNoteItem {
  id: string;
  tag: OsShiftNoteTag;
  text: string;
  createdAtIso: string;
}

export function loadOsShiftNotes(): OsShiftNoteItem[] {
  try {
    const raw = localStorage.getItem(OS_SHIFT_NOTES_STORAGE_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? parsed.slice(0, 30) : [];
  } catch {
    return [];
  }
}

export function saveOsShiftNotes(items: OsShiftNoteItem[]): void {
  try {
    localStorage.setItem(OS_SHIFT_NOTES_STORAGE_KEY, JSON.stringify(items.slice(0, 30)));
  } catch {
    // ignore storage errors
  }
}

export function loadOsAdvanceSettings(): OsAdvanceSettings {
  try {
    const raw = localStorage.getItem(OS_ADVANCE_STORAGE_KEY);
    if (!raw) return DEFAULT_OS_ADVANCE_SETTINGS;
    const parsed = JSON.parse(raw) as Partial<OsAdvanceSettings>;
    const autoLock =
      parsed.autoLockMinutes === 0 ||
      parsed.autoLockMinutes === 1 ||
      parsed.autoLockMinutes === 2 ||
      parsed.autoLockMinutes === 5 ||
      parsed.autoLockMinutes === 15
        ? parsed.autoLockMinutes
        : DEFAULT_OS_ADVANCE_SETTINGS.autoLockMinutes;
    const hotCorner: MacHotCornerAction =
      parsed.macHotCornerAction === 'none' ||
      parsed.macHotCornerAction === 'lock' ||
      parsed.macHotCornerAction === 'desktop' ||
      parsed.macHotCornerAction === 'spotlight' ||
      parsed.macHotCornerAction === 'split'
        ? parsed.macHotCornerAction
        : DEFAULT_OS_ADVANCE_SETTINGS.macHotCornerAction;
    const perfMode: ColorOsPerformanceMode =
      parsed.colorOsPerformanceMode === 'balanced' ||
      parsed.colorOsPerformanceMode === 'gt_boost' ||
      parsed.colorOsPerformanceMode === 'power_saver'
        ? parsed.colorOsPerformanceMode
        : DEFAULT_OS_ADVANCE_SETTINGS.colorOsPerformanceMode;
    const snapRatio: WinSnapRatio =
      parsed.winSnapRatio === '65_35' || parsed.winSnapRatio === '50_50'
        ? parsed.winSnapRatio
        : DEFAULT_OS_ADVANCE_SETTINGS.winSnapRatio;
    return {
      autoLockMinutes: autoLock,
      lockOnTabHide: Boolean(parsed.lockOnTabHide),
      nightLight: Boolean(parsed.nightLight),
      doNotDisturb: Boolean(parsed.doNotDisturb),
      macStageManager:
        typeof parsed.macStageManager === 'boolean'
          ? parsed.macStageManager
          : DEFAULT_OS_ADVANCE_SETTINGS.macStageManager,
      macHotCornerAction: hotCorner,
      colorOsSmartSidebar:
        typeof parsed.colorOsSmartSidebar === 'boolean'
          ? parsed.colorOsSmartSidebar
          : DEFAULT_OS_ADVANCE_SETTINGS.colorOsSmartSidebar,
      colorOsAodClock:
        typeof parsed.colorOsAodClock === 'boolean'
          ? parsed.colorOsAodClock
          : DEFAULT_OS_ADVANCE_SETTINGS.colorOsAodClock,
      colorOsPerformanceMode: perfMode,
      winClipboardHistory:
        typeof parsed.winClipboardHistory === 'boolean'
          ? parsed.winClipboardHistory
          : DEFAULT_OS_ADVANCE_SETTINGS.winClipboardHistory,
      winSnapRatio: snapRatio,
    };
  } catch {
    return DEFAULT_OS_ADVANCE_SETTINGS;
  }
}

export function saveOsAdvanceSettings(next: OsAdvanceSettings): void {
  try {
    localStorage.setItem(OS_ADVANCE_STORAGE_KEY, JSON.stringify(next));
  } catch {
    // ignore storage error
  }
}

export function loadOsLockPin(): string {
  try {
    return localStorage.getItem(OS_LOCK_PIN_STORAGE_KEY) || '';
  } catch {
    return '';
  }
}

export function saveOsLockPin(pin: string): void {
  try {
    if (pin) localStorage.setItem(OS_LOCK_PIN_STORAGE_KEY, pin);
    else localStorage.removeItem(OS_LOCK_PIN_STORAGE_KEY);
  } catch {
    // ignore storage error
  }
}

export function loadOsMotionEnabled(): boolean {
  try {
    return localStorage.getItem(OS_MOTION_STORAGE_KEY) !== '0';
  } catch {
    return true;
  }
}

export function saveOsMotionEnabled(enabled: boolean): void {
  try {
    localStorage.setItem(OS_MOTION_STORAGE_KEY, enabled ? '1' : '0');
  } catch {
    // ignore storage error
  }
}

export type OsPowerPhase = 'active' | 'shutting_down' | 'powered_off' | 'restarting' | 'booting';

interface OsSettingsModalProps {
  open: boolean;
  onClose: () => void;
  appBrandTitle: string;
  osEdition: OsEditionId;
  onChangeOsEdition: (id: OsEditionId) => void;
  wallpaperId: OsWallpaperId;
  onChangeWallpaper: (id: OsWallpaperId) => void;
  motionEnabled: boolean;
  onToggleMotion: (enabled: boolean) => void;
  advanceSettings: OsAdvanceSettings;
  onChangeAdvanceSettings: (next: OsAdvanceSettings) => void;
  clipboardCount: number;
  onOpenClipboardHistory: () => void;
  deskMode: DeskMode;
  onSelectDeskMode: (mode: DeskMode) => void;
  userRolePreset: UserRolePreset;
  onSelectRolePreset: (preset: UserRolePreset) => void;
  rolePresetLabels: Array<{ id: UserRolePreset; label: string }>;
  showAllDeskTabs: boolean;
  onToggleShowAllDeskTabs: () => void;
  tableDensity: TableDensityMode;
  onToggleDensity: () => void;
  uiScalePct: number;
  onAdjustZoom: (delta: number) => void;
  onResetZoom100: () => void;
  onApplyLaptopComfort: () => void;
  showSapStrip: boolean;
  onToggleSapStrip: () => void;
  showCalcWidget: boolean;
  onToggleCalcWidget: () => void;
  flexToolbarOpen: boolean;
  onToggleFlexToolbar: () => void;
  onToggleFocusMode: () => void;
  onOpenThemeModal: () => void;
  onOpenSupervisorPin: () => void;
  hasActiveSupervisorPin: boolean;
  osLockPin: string;
  onChangeOsLockPin: (pin: string) => void;
  onTriggerLock: () => void;
  onTriggerRestart: () => void;
  onTriggerPowerOff: () => void;
  onSwitchToSapMode: () => void;
  onSwitchToExcelMode: () => void;
  onExitOsMode: () => void;
}

type SettingsTabId = 'appearance' | 'advance' | 'desk' | 'security' | 'power';

export const OsSettingsModal: React.FC<OsSettingsModalProps> = ({
  open,
  onClose,
  appBrandTitle,
  osEdition,
  onChangeOsEdition,
  wallpaperId,
  onChangeWallpaper,
  motionEnabled,
  onToggleMotion,
  advanceSettings,
  onChangeAdvanceSettings,
  clipboardCount,
  onOpenClipboardHistory,
  deskMode,
  onSelectDeskMode,
  userRolePreset,
  onSelectRolePreset,
  rolePresetLabels,
  showAllDeskTabs,
  onToggleShowAllDeskTabs,
  tableDensity,
  onToggleDensity,
  uiScalePct,
  onAdjustZoom,
  onResetZoom100,
  onApplyLaptopComfort,
  showSapStrip,
  onToggleSapStrip,
  showCalcWidget,
  onToggleCalcWidget,
  flexToolbarOpen,
  onToggleFlexToolbar,
  onToggleFocusMode,
  onOpenThemeModal,
  onOpenSupervisorPin,
  hasActiveSupervisorPin,
  osLockPin,
  onChangeOsLockPin,
  onTriggerLock,
  onTriggerRestart,
  onTriggerPowerOff,
  onSwitchToSapMode,
  onSwitchToExcelMode,
  onExitOsMode,
}) => {
  const [section, setSection] = useState<SettingsTabId>('appearance');
  const [searchText, setSearchText] = useState('');
  const [draftPin, setDraftPin] = useState('');
  const [pinSavedMsg, setPinSavedMsg] = useState('');
  const [updateCheckStatus, setUpdateCheckStatus] = useState<string>('');
  const [checkingUpdate, setCheckingUpdate] = useState(false);

  useEffect(() => {
    if (!open) return;
    setPinSavedMsg('');
    setDraftPin('');
    setSearchText('');
    setUpdateCheckStatus('');
    const onKey = (ev: KeyboardEvent) => {
      if (ev.key === 'Escape') onClose();
    };
    document.addEventListener('keydown', onKey);
    return () => document.removeEventListener('keydown', onKey);
  }, [open, onClose]);

  const sections: Array<{
    id: SettingsTabId;
    label: string;
    keywords: string;
    icon: React.ComponentType<{ className?: string }>;
    color: string;
  }> = useMemo(
    () => [
      {
        id: 'appearance',
        label: osEdition === 'apple_os' ? 'Wallpaper & Style' : osEdition === 'color_os' ? 'Wallpapers & Style' : 'Personalization',
        keywords: 'theme wallpaper font animation edition apple coloros windows',
        icon: Palette,
        color: '#007aff',
      },
      {
        id: 'advance',
        label: osEdition === 'apple_os' ? 'macOS Advance' : osEdition === 'color_os' ? 'ColorOS Features' : 'Windows Pro Lab',
        keywords: 'advance stage manager hot corner snap clipboard aod gt boost battery night light sidebar',
        icon: Sparkles,
        color: '#0ea5e9',
      },
      {
        id: 'desk',
        label: osEdition === 'apple_os' ? 'Desktop & Dock' : osEdition === 'color_os' ? 'Home Screen & Desk' : 'System & Desk',
        keywords: 'desk role density zoom scale widget sap calc toolbar',
        icon: Monitor,
        color: '#00a884',
      },
      {
        id: 'security',
        label: osEdition === 'apple_os' ? 'Auto-Lock & PIN' : osEdition === 'color_os' ? 'Password & Auto-Lock' : 'Accounts & Lock',
        keywords: 'pin lock auto-lock idle timeout tab privacy security supervisor password',
        icon: Lock,
        color: '#6366f1',
      },
      {
        id: 'power',
        label: osEdition === 'apple_os' ? 'Power & Mode' : osEdition === 'color_os' ? 'System & Power' : 'Power & Workspace',
        keywords: 'restart shutdown power off sap excel normal view update',
        icon: Power,
        color: '#e11d48',
      },
    ],
    [osEdition]
  );

  const visibleSections = useMemo(() => {
    const q = searchText.trim().toLowerCase();
    if (!q) return sections;
    return sections.filter(
      (s) => s.label.toLowerCase().includes(q) || s.keywords.toLowerCase().includes(q)
    );
  }, [sections, searchText]);

  if (!open) return null;

  const wallpaper = getOsWallpaperPreset(wallpaperId);
  const editionMeta = getOsEditionPreset(osEdition);
  const isAppleOs = osEdition === 'apple_os';
  const isColorOs = osEdition === 'color_os';
  const isLight = wallpaper.isLight;

  const panelBg = isColorOs
    ? isLight
      ? 'bg-[#f6fbfa] border-teal-200 text-slate-900 rounded-[28px]'
      : 'bg-[#091d24] border-teal-500/25 text-slate-100 rounded-[28px]'
    : isAppleOs
    ? isLight
      ? 'bg-white/95 border-slate-300 text-slate-900 rounded-[18px]'
      : 'bg-[#171d29] border-white/15 text-slate-100 rounded-[18px]'
    : isLight
    ? 'bg-[#f3f5f8] border-slate-300 text-slate-900 rounded-[8px]'
    : 'bg-[#191c24] border-white/15 text-slate-100 rounded-[8px]';

  const sidebarBg = isColorOs
    ? isLight
      ? 'bg-[#edf7f5] border-teal-200/70'
      : 'bg-[#06151b] border-teal-500/15'
    : isAppleOs
    ? isLight
      ? 'bg-slate-100/90 border-slate-200'
      : 'bg-[#10151f] border-white/10'
    : isLight
    ? 'bg-[#eef2f6] border-slate-200'
    : 'bg-[#0f131b] border-white/10';

  const cardBg = isColorOs
    ? isLight
      ? 'bg-white border-teal-200/70 rounded-[20px]'
      : 'bg-[#0e262f] border-teal-500/20 rounded-[20px]'
    : isAppleOs
    ? isLight
      ? 'bg-slate-50/90 border-slate-200/90 rounded-xl'
      : 'bg-[#1d2536] border-white/10 rounded-xl'
    : isLight
    ? 'bg-white border-slate-200 rounded-lg'
    : 'bg-[#1b2230] border-white/10 rounded-lg';

  const handleSavePin = () => {
    const clean = draftPin.replace(/\D/g, '').slice(0, 4);
    if (clean.length !== 4) {
      setPinSavedMsg('Please enter 4 digits (e.g. 1234).');
      return;
    }
    onChangeOsLockPin(clean);
    setDraftPin('');
    setPinSavedMsg('4-Digit Lock PIN saved.');
  };

  return (
    <div
      className="no-print fixed inset-0 z-50 flex items-center justify-center p-3 bg-slate-950/65 backdrop-blur-md"
      onMouseDown={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
    >
      <div
        className={`gd-os-modal-enter w-full max-w-3xl max-h-[88vh] border shadow-2xl overflow-hidden flex flex-col sm:flex-row ${panelBg}`}
      >
        {/* Left Native OS Settings Sidebar */}
        <aside className={`w-full sm:w-60 shrink-0 border-b sm:border-b-0 sm:border-r p-3 flex flex-col gap-2 ${sidebarBg}`}>
          {/* Top Bar Controls inside Sidebar */}
          <div className="flex items-center justify-between gap-2 px-1">
            {isAppleOs ? (
              <div className="flex items-center gap-1.5">
                <button
                  type="button"
                  onClick={onClose}
                  aria-label="Close System Settings"
                  className="w-3 h-3 rounded-full bg-[#ff5f57] ring-1 ring-black/20 hover:brightness-110"
                />
                <span className="w-3 h-3 rounded-full bg-[#febc2e]/70 ring-1 ring-black/10" />
                <span className="w-3 h-3 rounded-full bg-[#28c840]/70 ring-1 ring-black/10" />
              </div>
            ) : (
              <div className="flex items-center gap-2 min-w-0">
                <OsEditionMark edition={osEdition} className="w-4 h-4 shrink-0" />
                <span className="font-display font-bold text-xs truncate">
                  {isColorOs ? 'ColorOS Settings' : 'Windows Settings'}
                </span>
              </div>
            )}
            <button
              type="button"
              onClick={onClose}
              className="sm:hidden p-1 rounded-full hover:bg-current/10"
              aria-label="Close settings"
            >
              <X className="w-4 h-4" />
            </button>
          </div>

          {/* Native Profile Card (Apple ID / HeyTap / Windows Local Account) */}
          <div
            className={`p-2 ${
              isColorOs ? 'rounded-2xl' : 'rounded-xl'
            } border border-current/10 bg-current/5 flex items-center gap-2.5`}
          >
            <span
              className="w-8 h-8 rounded-full flex items-center justify-center text-white shrink-0 shadow-xs"
              style={{ backgroundColor: editionMeta.accentHex }}
            >
              <User className="w-4 h-4" />
            </span>
            <div className="min-w-0 flex-1">
              <div className="font-display font-bold text-xs truncate">{appBrandTitle} Desk</div>
              <div className="text-[10px] opacity-65 truncate">
                {isAppleOs
                  ? 'Apple Account · macOS Sequoia'
                  : isColorOs
                  ? 'ColorOS 15 · Aquamorphic UI'
                  : 'Windows 11 Pro · Workstation'}
              </div>
            </div>
          </div>

          {/* Working Settings Search Input */}
          <div
            className={`px-2.5 py-1.5 ${
              isColorOs ? 'rounded-full' : isAppleOs ? 'rounded-lg' : 'rounded-[4px] border-b-2'
            } border border-current/15 bg-current/5 flex items-center gap-1.5`}
          >
            <Search className="w-3.5 h-3.5 opacity-60 shrink-0" />
            <input
              type="text"
              value={searchText}
              onChange={(e) => setSearchText(e.target.value)}
              placeholder="Search settings..."
              className="flex-1 bg-transparent text-[11.5px] outline-none placeholder:opacity-50"
            />
          </div>

          {/* Sidebar Categories */}
          <div className="flex sm:flex-col gap-1 overflow-x-auto no-scrollbar">
            {visibleSections.map((s) => {
              const Icon = s.icon;
              const active = section === s.id;
              return (
                <button
                  key={s.id}
                  type="button"
                  onClick={() => setSection(s.id)}
                  className={`flex items-center justify-between gap-2 px-2.5 py-1.5 ${
                    isColorOs ? 'rounded-full' : isAppleOs ? 'rounded-lg' : 'rounded-[4px]'
                  } text-xs font-semibold whitespace-nowrap transition-all ${
                    active
                      ? 'text-white shadow-sm'
                      : isLight
                      ? 'text-slate-700 hover:bg-slate-200/75'
                      : 'text-slate-300 hover:bg-white/10'
                  }`}
                  style={active ? { backgroundColor: editionMeta.accentHex } : undefined}
                >
                  <span className="flex items-center gap-2 min-w-0">
                    <OsNativeAppIcon
                      edition={osEdition}
                      color={
                        active
                          ? !isAppleOs && !isColorOs
                            ? '#ffffff'
                            : 'rgba(255,255,255,0.22)'
                          : s.color
                      }
                      sizeClass="w-6 h-6"
                    >
                      <Icon className="w-3 h-3" />
                    </OsNativeAppIcon>
                    <span className="truncate">{s.label}</span>
                  </span>
                  {isColorOs && <ChevronRight className="w-3.5 h-3.5 opacity-60 hidden sm:inline shrink-0" />}
                </button>
              );
            })}
          </div>
        </aside>

        {/* Right Native Settings Content */}
        <div className="flex-1 flex flex-col min-w-0 overflow-hidden">
          <div className="px-4 py-3 border-b border-current/10 flex items-center justify-between gap-2">
            <div className="flex items-center gap-2 min-w-0">
              <h3 className="font-display font-bold text-sm truncate">
                {sections.find((s) => s.id === section)?.label}
              </h3>
              <span className="text-[10.5px] opacity-60 font-medium hidden sm:inline">
                · {editionMeta.label}
              </span>
            </div>
            <button
              type="button"
              onClick={onClose}
              className="hidden sm:inline-flex p-1.5 rounded-full hover:bg-current/10"
              aria-label="Close settings"
            >
              <X className="w-4 h-4" />
            </button>
          </div>

          <div className="p-4 overflow-y-auto space-y-3.5 text-xs">
            {section === 'appearance' && (
              <>
                {!isAppleOs && !isColorOs && (
                  <div className={`p-3.5 border ${cardBg} bg-gradient-to-r from-[#0078d4]/12 via-transparent to-[#4cc2ff]/10`}>
                    <div className="flex items-center justify-between gap-3">
                      <div className="flex items-center gap-2.5">
                        <OsNativeAppIcon edition="windows_os" color="#4cc2ff" sizeClass="w-10 h-10">
                          <OsEditionMark edition="windows_os" className="w-5 h-5" />
                        </OsNativeAppIcon>
                        <div>
                          <div className="font-display font-bold text-sm">Windows 11 Pro Workstation</div>
                          <div className="text-[10.5px] opacity-70">Fluent Mica UI · Desk {deskMode} · {uiScalePct}% Scale</div>
                        </div>
                      </div>
                      <span className="text-[10.5px] font-mono-num font-semibold text-[#4cc2ff]">
                        {motionEnabled ? 'Fluent ON' : 'Instant'}
                      </span>
                    </div>
                  </div>
                )}

                {isColorOs && (
                  <div className="space-y-2.5">
                    {/* ColorOS 17.0 Hero Card (Matches Real Phone About Device Screen) */}
                    <div className="relative overflow-hidden rounded-[24px] p-5 text-white shadow-lg border border-white/15 bg-[#191d4a]">
                      <div
                        aria-hidden="true"
                        className="pointer-events-none absolute -top-10 -right-8 w-44 h-44 rounded-full opacity-80"
                        style={{
                          background: 'radial-gradient(circle, #f97316 0%, #ef4444 48%, transparent 75%)',
                        }}
                      />
                      <div
                        aria-hidden="true"
                        className="pointer-events-none absolute -bottom-12 -left-10 w-48 h-48 rounded-full opacity-75"
                        style={{
                          background: 'radial-gradient(circle, #fb923c 0%, #a855f7 55%, transparent 78%)',
                        }}
                      />
                      <div className="relative z-10 flex flex-col items-center text-center py-2 space-y-2">
                        <div className="font-display font-bold text-3xl tracking-tight leading-none">
                          ColorOS
                        </div>
                        <div className="text-sm font-mono-num font-semibold text-white/90">
                          17.0
                        </div>
                        <span className="mt-1 px-4 py-1 rounded-full bg-white/20 backdrop-blur-md border border-white/25 text-[11px] font-semibold">
                          Version up to date
                        </span>
                      </div>
                    </div>

                    {/* Device Specs & Segmented Storage Bar */}
                    <div className={`p-3.5 border space-y-2.5 ${cardBg}`}>
                      <div className="flex items-center justify-between text-xs">
                        <span className="font-semibold">Device name</span>
                        <span className="opacity-75 font-medium">{appBrandTitle} Mobile</span>
                      </div>
                      <div className="space-y-1.5 pt-2 border-t border-current/10">
                        <div className="flex items-center justify-between text-xs">
                          <span className="font-semibold">Dispatch Storage</span>
                          <span className="font-mono-num text-[11px] opacity-75">
                            Desk {deskMode} · {uiScalePct}%
                          </span>
                        </div>
                        <div className="h-2 w-full rounded-full bg-current/10 overflow-hidden flex gap-0.5">
                          <span className="h-full bg-[#007aff]" style={{ width: '34%' }} />
                          <span className="h-full bg-[#ef5a42]" style={{ width: '11%' }} />
                          <span className="h-full bg-[#f59e0b]" style={{ width: '8%' }} />
                          <span className="h-full bg-slate-400/70" style={{ width: '12%' }} />
                        </div>
                      </div>
                      <div className="pt-2 border-t border-current/10 grid grid-cols-3 gap-2 text-[10.5px]">
                        <div>
                          <div className="opacity-60">OS Build</div>
                          <div className="font-bold font-mono-num">GD17.0</div>
                        </div>
                        <div>
                          <div className="opacity-60">Grid Density</div>
                          <div className="font-bold">{tableDensity === 'compact' ? 'Compact' : 'Comfort'}</div>
                        </div>
                        <div>
                          <div className="opacity-60">Motion</div>
                          <div className="font-bold">{motionEnabled ? 'Parallel ON' : 'Instant'}</div>
                        </div>
                      </div>
                    </div>
                  </div>
                )}

                <div className={`p-3.5 border space-y-2.5 ${cardBg}`}>
                  <div className="flex items-center justify-between gap-2">
                    <div className="font-display font-bold text-xs">
                      OS Edition Copy (macOS / ColorOS 15 / Windows 11 Pro)
                    </div>
                    <span className="text-[10.5px] font-mono-num font-bold" style={{ color: editionMeta.accentHex }}>
                      {editionMeta.badge}
                    </span>
                  </div>
                  <div className="grid grid-cols-1 sm:grid-cols-3 gap-2">
                    {OS_EDITIONS.map((ed) => {
                      const active = osEdition === ed.id;
                      return (
                        <button
                          key={ed.id}
                          type="button"
                          onClick={() => onChangeOsEdition(ed.id)}
                          className={`p-2.5 ${isColorOs ? 'rounded-2xl' : 'rounded-xl'} border text-left transition-all ${
                            active
                              ? 'ring-2 bg-current/5'
                              : 'border-current/15 hover:bg-current/5'
                          }`}
                          style={
                            active
                              ? { borderColor: ed.accentHex, boxShadow: `0 0 0 1px ${ed.accentHex}` }
                              : undefined
                          }
                        >
                          <div className="flex items-center justify-between gap-1.5">
                            <span className="flex items-center gap-1.5 font-display font-bold text-xs">
                              <OsEditionMark edition={ed.id} className="w-3.5 h-3.5 shrink-0" />
                              <span>{ed.shortLabel}</span>
                            </span>
                            {active && (
                              <span
                                className="w-2 h-2 rounded-full shrink-0"
                                style={{ backgroundColor: ed.accentHex }}
                              />
                            )}
                          </div>
                          <div className="text-[10px] opacity-65 mt-1 leading-snug">{ed.tagline}</div>
                        </button>
                      );
                    })}
                  </div>
                </div>

                <div className={`p-3.5 border space-y-2.5 ${cardBg}`}>
                  <div className="font-display font-bold text-xs">Desktop Wallpaper &amp; Theme Surface</div>
                  <div className="grid grid-cols-2 sm:grid-cols-3 gap-2">
                    {OS_WALLPAPERS.map((wp) => (
                      <button
                        key={wp.id}
                        type="button"
                        onClick={() => onChangeWallpaper(wp.id)}
                        className={`p-2.5 ${isColorOs ? 'rounded-2xl' : 'rounded-xl'} border text-left flex items-center gap-2.5 transition-all ${
                          wallpaperId === wp.id
                            ? 'border-sky-500 ring-2 ring-sky-500/40 bg-sky-500/10'
                            : 'border-current/15 hover:bg-current/5'
                        }`}
                      >
                        <span
                          className={`w-7 h-7 ${isColorOs ? 'rounded-full' : 'rounded-lg'} border border-white/30 shrink-0 shadow-inner flex items-center justify-center`}
                          style={{ backgroundColor: wp.swatch }}
                        >
                          <span className="w-3 h-2 rounded-[2px] bg-white/40 border border-white/60" />
                        </span>
                        <div className="min-w-0">
                          <div className="font-semibold truncate">{wp.label.split(' (')[0]}</div>
                          <div className="text-[10px] opacity-65">{wp.isLight ? 'Light Mode' : 'Dark Mode'}</div>
                        </div>
                      </button>
                    ))}
                  </div>
                </div>

                <div className={`p-3.5 border flex items-center justify-between gap-3 ${cardBg}`}>
                  <div className="flex items-center gap-2.5">
                    <Sparkles className="w-4 h-4 shrink-0" style={{ color: editionMeta.accentHex }} />
                    <div>
                      <div className="font-semibold">
                        {isAppleOs
                          ? 'macOS Genie & Dock Magnification'
                          : isColorOs
                          ? 'ColorOS 15 Parallel Fluid Animations'
                          : 'Windows 11 Fluent Motion'}
                      </div>
                      <div className="text-[11px] opacity-65">
                        Edition-specific spring transitions on windows, menus, dock &amp; lock screens
                      </div>
                    </div>
                  </div>
                  <OsNativeSwitch
                    edition={osEdition}
                    checked={motionEnabled}
                    onToggle={() => onToggleMotion(!motionEnabled)}
                    label="Toggle OS animations"
                  />
                </div>

                <div className={`p-3.5 border space-y-2.5 ${cardBg}`}>
                  <div className="flex items-center justify-between gap-2">
                    <span className="font-semibold">Display Scale ({uiScalePct}%)</span>
                    <div className="flex items-center gap-1.5">
                      <button
                        type="button"
                        onClick={() => onAdjustZoom(-5)}
                        className="p-1.5 rounded-lg border border-current/20 hover:bg-current/10"
                        aria-label="Zoom out"
                      >
                        <ZoomOut className="w-3.5 h-3.5" />
                      </button>
                      <button
                        type="button"
                        onClick={onResetZoom100}
                        className="px-2.5 py-1 rounded-lg border border-current/20 font-mono-num text-[11px] hover:bg-current/10"
                      >
                        100%
                      </button>
                      <button
                        type="button"
                        onClick={() => onAdjustZoom(5)}
                        className="p-1.5 rounded-lg border border-current/20 hover:bg-current/10"
                        aria-label="Zoom in"
                      >
                        <ZoomIn className="w-3.5 h-3.5" />
                      </button>
                      <button
                        type="button"
                        onClick={onApplyLaptopComfort}
                        className="px-2.5 py-1 rounded-lg text-white font-semibold text-[11px] inline-flex items-center gap-1"
                        style={{ backgroundColor: editionMeta.accentHex }}
                      >
                        <Laptop className="w-3 h-3" /> Fit
                      </button>
                    </div>
                  </div>

                  <div className="flex items-center justify-between gap-2 pt-2 border-t border-current/10">
                    <span className="font-semibold flex items-center gap-1.5">
                      <Grid3X3 className="w-3.5 h-3.5 text-sky-400" /> Table Density
                    </span>
                    <button
                      type="button"
                      onClick={onToggleDensity}
                      className="px-3 py-1 rounded-lg border border-current/20 font-semibold hover:bg-current/10"
                    >
                      {tableDensity === 'compact' ? 'Compact' : 'Comfortable'}
                    </button>
                  </div>

                  <div className="flex items-center justify-between gap-2 pt-2 border-t border-current/10">
                    <span className="font-semibold">All 12 Color Themes Modal</span>
                    <button
                      type="button"
                      onClick={() => {
                        onClose();
                        onOpenThemeModal();
                      }}
                      className="px-3 py-1 rounded-lg border border-current/20 font-semibold hover:bg-current/10"
                    >
                      Open Themes
                    </button>
                  </div>
                </div>
              </>
            )}

            {section === 'advance' && (
              <>
                {/* Universal Night Light, Do Not Disturb & Quick Shortcuts */}
                <div className={`p-3.5 border space-y-2.5 ${cardBg}`}>
                  <div className="flex items-center justify-between gap-3">
                    <div className="flex items-center gap-2.5">
                      <Eye className="w-4 h-4 text-amber-400 shrink-0" />
                      <div>
                        <div className="font-semibold">Night Light / Eye Comfort</div>
                        <div className="text-[11px] opacity-65">
                          Raat ki dispatch shifts ke liye warm eye-care screen tint
                        </div>
                      </div>
                    </div>
                    <OsNativeSwitch
                      edition={osEdition}
                      checked={advanceSettings.nightLight}
                      onToggle={() =>
                        onChangeAdvanceSettings({
                          ...advanceSettings,
                          nightLight: !advanceSettings.nightLight,
                        })
                      }
                      label="Toggle Night Light"
                    />
                  </div>
                  <div className="pt-2 border-t border-current/10 flex items-center justify-between gap-3">
                    <div className="flex items-center gap-2.5">
                      <BellOff className="w-4 h-4 text-indigo-400 shrink-0" />
                      <div>
                        <div className="font-semibold">Do Not Disturb (DND / Mute Alerts)</div>
                        <div className="text-[11px] opacity-65">
                          Phone call ya urgent billing ke samay alert chime chup rakhein
                        </div>
                      </div>
                    </div>
                    <OsNativeSwitch
                      edition={osEdition}
                      checked={advanceSettings.doNotDisturb}
                      onToggle={() =>
                        onChangeAdvanceSettings({
                          ...advanceSettings,
                          doNotDisturb: !advanceSettings.doNotDisturb,
                        })
                      }
                      label="Toggle Do Not Disturb"
                    />
                  </div>
                  <div className="pt-2 border-t border-current/10 flex flex-wrap items-center justify-between gap-2 text-[10.5px] opacity-75">
                    <span>OS Shortcuts:</span>
                    <span className="font-mono-num">
                      Alt+L / Ctrl+Shift+L Lock · Alt+M Desktop · Alt+V Clip · Alt+N Notes
                    </span>
                  </div>
                </div>

                {/* Apple macOS Sequoia Advance Features */}
                <div
                  className={`p-3.5 border space-y-3 ${cardBg} ${
                    isAppleOs ? 'ring-1 ring-[#007aff]/40' : ''
                  }`}
                >
                  <div className="flex items-center justify-between gap-2">
                    <div className="flex items-center gap-2 font-display font-bold text-xs">
                      <OsEditionMark edition="apple_os" className="w-3.5 h-3.5" />
                      <span>macOS Sequoia Advance</span>
                    </div>
                    {isAppleOs && (
                      <span className="text-[10px] font-mono-num font-bold text-[#007aff]">ACTIVE OS</span>
                    )}
                  </div>

                  <div className="flex items-center justify-between gap-3">
                    <div className="flex items-center gap-2">
                      <PanelLeft className="w-4 h-4 text-[#007aff] shrink-0" />
                      <div>
                        <div className="font-semibold">Stage Manager Strip</div>
                        <div className="text-[11px] opacity-65">
                          Left side par open dispatch apps ke instant thumbnail cards
                        </div>
                      </div>
                    </div>
                    <OsNativeSwitch
                      edition={osEdition}
                      checked={advanceSettings.macStageManager}
                      onToggle={() =>
                        onChangeAdvanceSettings({
                          ...advanceSettings,
                          macStageManager: !advanceSettings.macStageManager,
                        })
                      }
                      label="Toggle macOS Stage Manager"
                    />
                  </div>

                  <div className="pt-2 border-t border-current/10 space-y-1.5">
                    <div className="flex items-center gap-2 font-semibold">
                      <CornerDownRight className="w-3.5 h-3.5 text-[#007aff]" />
                      <span>Bottom-Right Hot Corner Action</span>
                    </div>
                    <div className="grid grid-cols-3 sm:grid-cols-5 gap-1.5">
                      {(
                        [
                          ['none', 'Off'],
                          ['lock', 'Lock'],
                          ['desktop', 'Desktop'],
                          ['spotlight', 'Spotlight'],
                          ['split', 'Split'],
                        ] as Array<[MacHotCornerAction, string]>
                      ).map(([val, lbl]) => (
                        <button
                          key={val}
                          type="button"
                          onClick={() =>
                            onChangeAdvanceSettings({ ...advanceSettings, macHotCornerAction: val })
                          }
                          className={`py-1.5 px-2 rounded-lg border text-[11px] font-semibold transition-all ${
                            advanceSettings.macHotCornerAction === val
                              ? 'bg-[#007aff] text-white border-[#007aff]'
                              : 'border-current/15 hover:bg-current/10'
                          }`}
                        >
                          {lbl}
                        </button>
                      ))}
                    </div>
                  </div>
                </div>

                {/* ColorOS 15 Advance Features */}
                <div
                  className={`p-3.5 border space-y-3 ${cardBg} ${
                    isColorOs ? 'ring-1 ring-[#00a884]/45' : ''
                  }`}
                >
                  <div className="flex items-center justify-between gap-2">
                    <div className="flex items-center gap-2 font-display font-bold text-xs">
                      <OsEditionMark edition="color_os" className="w-3.5 h-3.5" />
                      <span>ColorOS 15 Smart Features</span>
                    </div>
                    {isColorOs && (
                      <span className="text-[10px] font-mono-num font-bold text-[#00a884]">ACTIVE OS</span>
                    )}
                  </div>

                  <div className="space-y-1.5">
                    <div className="flex items-center gap-2 font-semibold">
                      <Flame className="w-3.5 h-3.5 text-[#00a884]" />
                      <span>System Performance Mode</span>
                    </div>
                    <div className="grid grid-cols-3 gap-1.5">
                      {(
                        [
                          ['power_saver', 'Power Saver'],
                          ['balanced', 'Balanced'],
                          ['gt_boost', 'GT Boost'],
                        ] as Array<[ColorOsPerformanceMode, string]>
                      ).map(([mode, lbl]) => (
                        <button
                          key={mode}
                          type="button"
                          onClick={() =>
                            onChangeAdvanceSettings({
                              ...advanceSettings,
                              colorOsPerformanceMode: mode,
                            })
                          }
                          className={`py-1.5 px-2 ${
                            isColorOs ? 'rounded-full' : 'rounded-lg'
                          } border text-[11px] font-semibold transition-all ${
                            advanceSettings.colorOsPerformanceMode === mode
                              ? 'bg-[#00a884] text-white border-[#00a884]'
                              : 'border-current/15 hover:bg-current/10'
                          }`}
                        >
                          {lbl}
                        </button>
                      ))}
                    </div>
                  </div>

                  <div className="pt-2 border-t border-current/10 flex items-center justify-between gap-3">
                    <div>
                      <div className="font-semibold">Smart Edge Sidebar</div>
                      <div className="text-[11px] opacity-65">
                        Screen ke right edge par ColorOS quick tool dock
                      </div>
                    </div>
                    <OsNativeSwitch
                      edition={osEdition}
                      checked={advanceSettings.colorOsSmartSidebar}
                      onToggle={() =>
                        onChangeAdvanceSettings({
                          ...advanceSettings,
                          colorOsSmartSidebar: !advanceSettings.colorOsSmartSidebar,
                        })
                      }
                      label="Toggle ColorOS Smart Edge Sidebar"
                    />
                  </div>

                  <div className="pt-2 border-t border-current/10 flex items-center justify-between gap-3">
                    <div>
                      <div className="font-semibold">Always-On Display Lock Info</div>
                      <div className="text-[11px] opacity-65">
                        Lock Screen par live battery, mode &amp; dispatch queue card
                      </div>
                    </div>
                    <OsNativeSwitch
                      edition={osEdition}
                      checked={advanceSettings.colorOsAodClock}
                      onToggle={() =>
                        onChangeAdvanceSettings({
                          ...advanceSettings,
                          colorOsAodClock: !advanceSettings.colorOsAodClock,
                        })
                      }
                      label="Toggle Always-On Display Lock Info"
                    />
                  </div>
                </div>

                {/* Windows 11 Pro Advance Features */}
                <div
                  className={`p-3.5 border space-y-3 ${cardBg} ${
                    !isAppleOs && !isColorOs ? 'ring-1 ring-[#0078d4]/45' : ''
                  }`}
                >
                  <div className="flex items-center justify-between gap-2">
                    <div className="flex items-center gap-2 font-display font-bold text-xs">
                      <OsEditionMark edition="windows_os" className="w-3.5 h-3.5" />
                      <span>Windows 11 Pro Productivity</span>
                    </div>
                    {!isAppleOs && !isColorOs && (
                      <span className="text-[10px] font-mono-num font-bold text-[#4cc2ff]">ACTIVE OS</span>
                    )}
                  </div>

                  <div className="flex items-center justify-between gap-3">
                    <div className="flex items-center gap-2">
                      <ClipboardPaste className="w-4 h-4 text-[#4cc2ff] shrink-0" />
                      <div>
                        <div className="font-semibold">Clipboard History (Alt+V)</div>
                        <div className="text-[11px] opacity-65">
                          VL01N queue, SO &amp; gaadi numbers auto-save ({clipboardCount} saved)
                        </div>
                      </div>
                    </div>
                    <div className="flex items-center gap-2">
                      <button
                        type="button"
                        onClick={() => {
                          onClose();
                          onOpenClipboardHistory();
                        }}
                        className="px-2.5 py-1 rounded-[4px] border border-current/20 text-[11px] font-semibold hover:bg-current/10"
                      >
                        Open
                      </button>
                      <OsNativeSwitch
                        edition={osEdition}
                        checked={advanceSettings.winClipboardHistory}
                        onToggle={() =>
                          onChangeAdvanceSettings({
                            ...advanceSettings,
                            winClipboardHistory: !advanceSettings.winClipboardHistory,
                          })
                        }
                        label="Toggle Clipboard History"
                      />
                    </div>
                  </div>

                  <div className="pt-2 border-t border-current/10 flex items-center justify-between gap-2">
                    <div className="flex items-center gap-2">
                      <Columns2 className="w-4 h-4 text-[#4cc2ff] shrink-0" />
                      <div>
                        <div className="font-semibold">Snap Assist Split Ratio</div>
                        <div className="text-[11px] opacity-65">2-Pane Split View column layout</div>
                      </div>
                    </div>
                    <div className="flex items-center gap-1.5">
                      {(
                        [
                          ['65_35', '65 : 35'],
                          ['50_50', '50 : 50'],
                        ] as Array<[WinSnapRatio, string]>
                      ).map(([r, lbl]) => (
                        <button
                          key={r}
                          type="button"
                          onClick={() =>
                            onChangeAdvanceSettings({ ...advanceSettings, winSnapRatio: r })
                          }
                          className={`px-2.5 py-1 rounded-[4px] border text-[11px] font-mono-num font-bold transition-colors ${
                            advanceSettings.winSnapRatio === r
                              ? 'bg-[#0078d4] text-white border-[#0078d4]'
                              : 'border-current/15 hover:bg-current/10'
                          }`}
                        >
                          {lbl}
                        </button>
                      ))}
                    </div>
                  </div>
                </div>
              </>
            )}

            {section === 'desk' && (
              <>
                <div className={`p-3.5 border space-y-2.5 ${cardBg}`}>
                  <div className="font-display font-bold text-xs">Active Dispatch Desk</div>
                  <div className="grid grid-cols-3 gap-2">
                    {(['BILLING', 'GODOWN', 'GATE'] as DeskMode[]).map((modeId) => (
                      <button
                        key={modeId}
                        type="button"
                        onClick={() => onSelectDeskMode(modeId)}
                        className={`py-2 ${isColorOs ? 'rounded-full' : 'rounded-xl'} border font-bold text-xs transition-all ${
                          deskMode === modeId
                            ? 'text-white shadow-sm'
                            : 'border-current/20 hover:bg-current/10'
                        }`}
                        style={
                          deskMode === modeId
                            ? { backgroundColor: editionMeta.accentHex, borderColor: editionMeta.accentHex }
                            : undefined
                        }
                      >
                        {modeId}
                      </button>
                    ))}
                  </div>
                  <div className="pt-2 border-t border-current/10 flex items-center justify-between">
                    <span className="font-semibold">Staff Role Preset</span>
                    <button
                      type="button"
                      onClick={onToggleShowAllDeskTabs}
                      className="hover:underline font-semibold"
                      style={{ color: editionMeta.accentHex }}
                    >
                      {showAllDeskTabs ? 'Showing All Tabs' : 'Focused Desk Tabs'}
                    </button>
                  </div>
                  <div className="flex flex-wrap gap-1.5">
                    {rolePresetLabels.map((rp) => (
                      <button
                        key={rp.id}
                        type="button"
                        onClick={() => onSelectRolePreset(rp.id)}
                        className={`px-2.5 py-1 ${isColorOs ? 'rounded-full' : 'rounded-lg'} border text-[11px] font-semibold ${
                          userRolePreset === rp.id
                            ? 'text-white'
                            : 'border-current/20 hover:bg-current/10'
                        }`}
                        style={
                          userRolePreset === rp.id
                            ? { backgroundColor: editionMeta.accentHex, borderColor: editionMeta.accentHex }
                            : undefined
                        }
                      >
                        {rp.label}
                      </button>
                    ))}
                  </div>
                </div>

                <div className={`p-3.5 border space-y-2.5 ${cardBg}`}>
                  <div className="font-display font-bold text-xs mb-1">Workspace Toolbars</div>
                  {[
                    { label: 'Table Flex Adjuster Bar', icon: SlidersHorizontal, active: flexToolbarOpen, run: onToggleFlexToolbar },
                    { label: 'SAP Quick Action Strip', icon: ClipboardList, active: showSapStrip, run: onToggleSapStrip },
                    { label: 'Freight & Qty Calculator Widget', icon: Calculator, active: showCalcWidget, run: onToggleCalcWidget },
                  ].map((item) => {
                    const Icon = item.icon;
                    return (
                      <div key={item.label} className="flex items-center justify-between py-1">
                        <span className="flex items-center gap-2 font-medium">
                          <Icon className="w-3.5 h-3.5" style={{ color: editionMeta.accentHex }} /> {item.label}
                        </span>
                        <OsNativeSwitch
                          edition={osEdition}
                          checked={item.active}
                          onToggle={item.run}
                          label={item.label}
                        />
                      </div>
                    );
                  })}
                  <div className="pt-2 border-t border-current/10 flex items-center justify-between">
                    <span className="flex items-center gap-2 font-medium">
                      <Focus className="w-3.5 h-3.5 text-amber-400" /> Focus / Zen Mode
                    </span>
                    <button
                      type="button"
                      onClick={() => {
                        onClose();
                        onToggleFocusMode();
                      }}
                      className="px-2.5 py-1 rounded-lg border border-current/20 font-semibold hover:bg-current/10"
                    >
                      Toggle
                    </button>
                  </div>
                </div>
              </>
            )}

            {section === 'security' && (
              <>
                {/* Auto-Lock Timer & Privacy Lock Controls */}
                <div className={`p-3.5 border space-y-3 ${cardBg}`}>
                  <div className="flex items-center justify-between gap-2">
                    <div className="flex items-center gap-2">
                      <Clock className="w-4 h-4" style={{ color: editionMeta.accentHex }} />
                      <div>
                        <div className="font-display font-bold text-xs">Auto-Lock Inactivity Timeout</div>
                        <div className="text-[11px] opacity-65">
                          Keyboard/mouse idle rehne par OS automatic lock ho jayega
                        </div>
                      </div>
                    </div>
                    <span className="text-[10.5px] font-mono-num font-bold" style={{ color: editionMeta.accentHex }}>
                      {advanceSettings.autoLockMinutes === 0
                        ? 'OFF'
                        : `${advanceSettings.autoLockMinutes} MIN`}
                    </span>
                  </div>

                  <div className="grid grid-cols-5 gap-1.5">
                    {([0, 1, 2, 5, 15] as AutoLockMinutes[]).map((mins) => (
                      <button
                        key={mins}
                        type="button"
                        onClick={() =>
                          onChangeAdvanceSettings({ ...advanceSettings, autoLockMinutes: mins })
                        }
                        className={`py-1.5 ${
                          isColorOs ? 'rounded-full' : 'rounded-lg'
                        } border text-[11px] font-mono-num font-bold transition-all ${
                          advanceSettings.autoLockMinutes === mins
                            ? 'text-white shadow-xs'
                            : 'border-current/15 hover:bg-current/10'
                        }`}
                        style={
                          advanceSettings.autoLockMinutes === mins
                            ? { backgroundColor: editionMeta.accentHex, borderColor: editionMeta.accentHex }
                            : undefined
                        }
                      >
                        {mins === 0 ? 'Off' : `${mins}m`}
                      </button>
                    ))}
                  </div>

                  <div className="pt-2 border-t border-current/10 flex items-center justify-between gap-3">
                    <div className="flex items-center gap-2">
                      <Shield className="w-4 h-4 text-sky-400 shrink-0" />
                      <div>
                        <div className="font-semibold">Auto-Lock on Tab Switch / Minimize</div>
                        <div className="text-[11px] opacity-65">
                          Browser tab badalte hi screen lock kar dega
                        </div>
                      </div>
                    </div>
                    <OsNativeSwitch
                      edition={osEdition}
                      checked={advanceSettings.lockOnTabHide}
                      onToggle={() =>
                        onChangeAdvanceSettings({
                          ...advanceSettings,
                          lockOnTabHide: !advanceSettings.lockOnTabHide,
                        })
                      }
                      label="Toggle Auto-Lock on Tab Switch"
                    />
                  </div>
                </div>

                <div className={`p-3.5 border space-y-3 ${cardBg}`}>
                  <div className="flex items-center justify-between gap-2">
                    <div className="flex items-center gap-2">
                      <Lock className="w-4 h-4" style={{ color: editionMeta.accentHex }} />
                      <div>
                        <div className="font-display font-bold text-xs">OS Screen Lock PIN (Optional)</div>
                        <div className="text-[11px] opacity-65">
                          {osLockPin
                            ? '4-digit PIN active — Lock screen asks for PIN to unlock'
                            : 'No PIN set — 1-tap Lock & Unlock screen enabled'}
                        </div>
                      </div>
                    </div>
                    <span className="text-[10px] font-mono-num font-bold opacity-80">
                      {osLockPin ? 'PIN ACTIVE' : 'TAP UNLOCK'}
                    </span>
                  </div>

                  <div className="flex flex-wrap items-center gap-2">
                    <input
                      type="password"
                      inputMode="numeric"
                      maxLength={4}
                      value={draftPin}
                      onChange={(e) => setDraftPin(e.target.value.replace(/\D/g, '').slice(0, 4))}
                      placeholder="Set 4-digit PIN"
                      className="px-3 py-1.5 rounded-xl border border-current/25 bg-transparent text-xs font-mono-num w-36"
                    />
                    <button
                      type="button"
                      onClick={handleSavePin}
                      className={`px-3 py-1.5 ${isColorOs ? 'rounded-full' : 'rounded-lg'} text-white font-semibold`}
                      style={{ backgroundColor: editionMeta.accentHex }}
                    >
                      Save PIN
                    </button>
                    {osLockPin && (
                      <button
                        type="button"
                        onClick={() => {
                          onChangeOsLockPin('');
                          setPinSavedMsg('Lock PIN removed (Tap-to-Unlock active).');
                        }}
                        className="px-3 py-1.5 rounded-xl border border-rose-500/40 text-rose-400 hover:bg-rose-500/10 font-semibold"
                      >
                        Remove PIN
                      </button>
                    )}
                  </div>
                  {pinSavedMsg && <div className="text-[11px] text-emerald-400 font-medium">{pinSavedMsg}</div>}

                  <div className="pt-2 border-t border-current/10 flex items-center justify-between">
                    <span className="font-semibold">Test {editionMeta.shortLabel} Lock Screen</span>
                    <button
                      type="button"
                      onClick={() => {
                        onClose();
                        onTriggerLock();
                      }}
                      className={`px-3 py-1.5 ${isColorOs ? 'rounded-full' : 'rounded-lg'} bg-indigo-600 hover:bg-indigo-700 text-white font-semibold inline-flex items-center gap-1.5`}
                    >
                      <Lock className="w-3.5 h-3.5" /> Lock Screen
                    </button>
                  </div>
                </div>

                <div className={`p-3.5 border flex items-center justify-between gap-2 ${cardBg}`}>
                  <div className="flex items-center gap-2">
                    <KeyRound className="w-4 h-4 text-emerald-400" />
                    <div>
                      <div className="font-semibold">Supervisor Action PIN Guard</div>
                      <div className="text-[11px] opacity-65">
                        Status: {hasActiveSupervisorPin ? 'Enabled' : 'Disabled'}
                      </div>
                    </div>
                  </div>
                  <button
                    type="button"
                    onClick={() => {
                      onClose();
                      onOpenSupervisorPin();
                    }}
                    className="px-3 py-1.5 rounded-xl border border-current/20 font-semibold hover:bg-current/10"
                  >
                    Configure
                  </button>
                </div>
              </>
            )}

            {section === 'power' && (
              <>
                <div className={`p-3.5 border space-y-2.5 ${cardBg}`}>
                  <div className="font-display font-bold text-xs">
                    {editionMeta.shortLabel} Power &amp; Session
                  </div>
                  <div className="grid grid-cols-1 sm:grid-cols-3 gap-2">
                    <button
                      type="button"
                      onClick={() => {
                        onClose();
                        onTriggerLock();
                      }}
                      className={`p-3 ${isColorOs ? 'rounded-2xl' : 'rounded-xl'} border border-sky-500/35 bg-sky-500/10 hover:bg-sky-500/20 flex flex-col items-center gap-1.5 text-center transition-all`}
                    >
                      <Lock className="w-5 h-5 text-sky-400" />
                      <span className="font-semibold">Lock Screen</span>
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        onClose();
                        onTriggerRestart();
                      }}
                      className={`p-3 ${isColorOs ? 'rounded-2xl' : 'rounded-xl'} border border-amber-500/35 bg-amber-500/10 hover:bg-amber-500/20 flex flex-col items-center gap-1.5 text-center transition-all`}
                    >
                      <RotateCw className="w-5 h-5 text-amber-400" />
                      <span className="font-semibold">Restart OS</span>
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        onClose();
                        onTriggerPowerOff();
                      }}
                      className={`p-3 ${isColorOs ? 'rounded-2xl' : 'rounded-xl'} border border-rose-500/35 bg-rose-500/10 hover:bg-rose-500/20 flex flex-col items-center gap-1.5 text-center transition-all`}
                    >
                      <Power className="w-5 h-5 text-rose-400" />
                      <span className="font-semibold">Shut Down</span>
                    </button>
                  </div>
                  <p className="text-[11px] opacity-65">
                    Restart aur Shut Down aapke saved demands aur pending data ko safe rakhte hain.
                  </p>
                </div>

                <div className={`p-3.5 border space-y-2.5 ${cardBg}`}>
                  <div className="font-display font-bold text-xs">Switch Workspace View</div>
                  <div className="grid grid-cols-3 gap-2">
                    <button
                      type="button"
                      onClick={() => {
                        onClose();
                        onSwitchToSapMode();
                      }}
                      className={`py-2 ${isColorOs ? 'rounded-full' : 'rounded-xl'} bg-[#0070f2] hover:bg-[#0057c2] text-white font-bold`}
                    >
                      SAP Latest
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        onClose();
                        onSwitchToExcelMode();
                      }}
                      className={`py-2 ${isColorOs ? 'rounded-full' : 'rounded-xl'} bg-[#217346] hover:bg-[#185c37] text-white font-bold`}
                    >
                      Excel View
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        onClose();
                        onExitOsMode();
                      }}
                      className={`py-2 ${isColorOs ? 'rounded-full' : 'rounded-xl'} border border-current/25 font-bold hover:bg-current/10`}
                    >
                      Normal View
                    </button>
                  </div>
                </div>

                <div className={`p-3.5 border space-y-2 ${cardBg}`}>
                  <div className="flex items-center justify-between gap-2">
                    <div>
                      <div className="font-display font-bold text-xs">App Version &amp; Android Update Sync</div>
                      <div className="text-[11px] opacity-65">
                        PWA Chrome app updates check karein. (Built APK me naye features ke liye naya APK install zaroori hota hai.)
                      </div>
                    </div>
                    <button
                      type="button"
                      disabled={checkingUpdate}
                      onClick={async () => {
                        triggerOsHaptic(12);
                        setCheckingUpdate(true);
                        const res = await checkServiceWorkerUpdateNow();
                        setCheckingUpdate(false);
                        if (res === 'updated') {
                          setUpdateCheckStatus('Naya update ready hai — page reload karein!');
                          window.setTimeout(() => window.location.reload(), 650);
                        } else if (res === 'checked') {
                          setUpdateCheckStatus('App latest version par hai.');
                        } else {
                          setUpdateCheckStatus('Latest live version active hai (reload se sync hoga).');
                        }
                      }}
                      className={`px-3 py-1.5 ${
                        isColorOs ? 'rounded-full' : 'rounded-lg'
                      } text-white font-semibold inline-flex items-center gap-1.5 shrink-0 disabled:opacity-60`}
                      style={{ backgroundColor: editionMeta.accentHex }}
                    >
                      <RefreshCw className={`w-3.5 h-3.5 ${checkingUpdate ? 'animate-spin' : ''}`} />
                      <span>{checkingUpdate ? 'Checking...' : 'Check Update'}</span>
                    </button>
                  </div>
                  {updateCheckStatus && (
                    <div className="text-[11px] text-emerald-400 font-medium">{updateCheckStatus}</div>
                  )}
                </div>
              </>
            )}
          </div>
        </div>
      </div>
    </div>
  );
};

interface OsPowerMenuModalProps {
  open: boolean;
  onClose: () => void;
  osEdition?: OsEditionId;
  wallpaperId: OsWallpaperId;
  onLock: () => void;
  onRestart: () => void;
  onPowerOff: () => void;
  onOpenSettings: () => void;
}

export const OsPowerMenuModal: React.FC<OsPowerMenuModalProps> = ({
  open,
  onClose,
  osEdition = 'apple_os',
  wallpaperId,
  onLock,
  onRestart,
  onPowerOff,
  onOpenSettings,
}) => {
  useEffect(() => {
    if (!open) return;
    const onKey = (ev: KeyboardEvent) => {
      if (ev.key === 'Escape') onClose();
    };
    document.addEventListener('keydown', onKey);
    return () => document.removeEventListener('keydown', onKey);
  }, [open, onClose]);

  if (!open) return null;

  const wallpaper = getOsWallpaperPreset(wallpaperId);
  const editionMeta = getOsEditionPreset(osEdition);
  const isAppleOs = osEdition === 'apple_os';
  const isColorOs = osEdition === 'color_os';
  const isLight = wallpaper.isLight;

  return (
    <div
      className="no-print fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-950/75 backdrop-blur-xl"
      onMouseDown={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
    >
      <div
        className={`gd-os-modal-enter w-full max-w-sm ${
          isColorOs ? 'rounded-[30px]' : isAppleOs ? 'rounded-[22px]' : 'rounded-xl'
        } border p-5 shadow-2xl space-y-4 ${
          isLight
            ? 'bg-white/95 border-slate-300 text-slate-900'
            : 'bg-slate-900/95 border-white/15 text-slate-100'
        }`}
      >
        <div className="flex items-center justify-between">
          <div className="flex items-center gap-2.5">
            <OsNativeAppIcon edition={osEdition} color={editionMeta.accentHex} sizeClass="w-8 h-8">
              <OsEditionMark edition={osEdition} className="w-4 h-4" />
            </OsNativeAppIcon>
            <div>
              <h3 className="font-display font-bold text-sm">
                {isAppleOs
                  ? 'macOS Power Options'
                  : isColorOs
                  ? 'ColorOS Power Panel'
                  : 'Windows Power Options'}
              </h3>
              <p className="text-[11px] opacity-65">All dispatch data remains saved</p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-1.5 rounded-full hover:bg-current/10"
            aria-label="Close power menu"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="grid grid-cols-3 gap-2.5">
          <button
            type="button"
            onClick={() => {
              onClose();
              onLock();
            }}
            className={`group p-3.5 ${
              isColorOs ? 'rounded-[22px]' : 'rounded-2xl'
            } border border-sky-500/30 bg-sky-500/12 hover:bg-sky-500/22 flex flex-col items-center gap-2 transition-all active:scale-95`}
          >
            <span className="w-11 h-11 rounded-full bg-sky-600 text-white flex items-center justify-center shadow-lg group-hover:scale-105 transition-transform">
              <Lock className="w-5 h-5" />
            </span>
            <span className="text-xs font-bold">Lock</span>
          </button>

          <button
            type="button"
            onClick={() => {
              onClose();
              onRestart();
            }}
            className={`group p-3.5 ${
              isColorOs ? 'rounded-[22px]' : 'rounded-2xl'
            } border border-amber-500/30 bg-amber-500/12 hover:bg-amber-500/22 flex flex-col items-center gap-2 transition-all active:scale-95`}
          >
            <span className="w-11 h-11 rounded-full bg-amber-500 text-slate-950 flex items-center justify-center shadow-lg group-hover:scale-105 transition-transform">
              <RotateCw className="w-5 h-5" />
            </span>
            <span className="text-xs font-bold">Restart</span>
          </button>

          <button
            type="button"
            onClick={() => {
              onClose();
              onPowerOff();
            }}
            className={`group p-3.5 ${
              isColorOs ? 'rounded-[22px]' : 'rounded-2xl'
            } border border-rose-500/30 bg-rose-500/12 hover:bg-rose-500/22 flex flex-col items-center gap-2 transition-all active:scale-95`}
          >
            <span className="w-11 h-11 rounded-full bg-rose-600 text-white flex items-center justify-center shadow-lg group-hover:scale-105 transition-transform">
              <Power className="w-5 h-5" />
            </span>
            <span className="text-xs font-bold">{isAppleOs || !isColorOs ? 'Shut Down' : 'Power Off'}</span>
          </button>
        </div>

        <button
          type="button"
          onClick={() => {
            onClose();
            onOpenSettings();
          }}
          className={`w-full py-2 ${
            isColorOs ? 'rounded-full' : 'rounded-xl'
          } border border-current/15 hover:bg-current/10 text-xs font-semibold inline-flex items-center justify-center gap-1.5`}
        >
          <Settings className="w-3.5 h-3.5" /> Open {editionMeta.shortLabel} Settings
        </button>
      </div>
    </div>
  );
};

interface OsLockScreenOverlayProps {
  open: boolean;
  appBrandTitle: string;
  osEdition: OsEditionId;
  userDisplayName: string | null;
  deskMode: DeskMode;
  distinctDemandCount: number;
  pendingRowCount: number;
  osLockPin: string;
  autoLockMinutes?: AutoLockMinutes;
  colorOsAodClock?: boolean;
  colorOsPerformanceMode?: ColorOsPerformanceMode;
  onUnlock: () => void;
  onResetForgottenPin: () => void;
  onPowerOff: () => void;
}

export const OsLockScreenOverlay: React.FC<OsLockScreenOverlayProps> = ({
  open,
  appBrandTitle,
  osEdition,
  userDisplayName,
  deskMode,
  distinctDemandCount,
  pendingRowCount,
  osLockPin,
  autoLockMinutes = 5,
  colorOsAodClock = true,
  colorOsPerformanceMode = 'balanced',
  onUnlock,
  onResetForgottenPin,
  onPowerOff,
}) => {
  const isAppleOs = osEdition === 'apple_os';
  const isColorOs = osEdition === 'color_os';
  const editionMeta = getOsEditionPreset(osEdition);
  const now = useOsSystemClock(open);
  const battery = useOsSystemBattery(open);
  const isOnline = useOsNetworkOnline();
  const [pinInput, setPinInput] = useState('');
  const [pinError, setPinError] = useState(false);
  const [showPinPad, setShowPinPad] = useState(false);

  useEffect(() => {
    if (!open) return;
    setPinInput('');
    setPinError(false);
    setShowPinPad(false);
  }, [open, osEdition]);

  const handleDigit = React.useCallback(
    (digit: string) => {
      if (!osLockPin) return;
      triggerOsHaptic(8);
      setPinInput((prev) => {
        const next = (prev + digit).slice(0, 4);
        if (next.length === 4) {
          if (next === osLockPin) {
            triggerOsHaptic(18);
            setPinError(false);
            window.setTimeout(() => onUnlock(), 0);
          } else {
            triggerOsHaptic(35);
            setPinError(true);
            window.setTimeout(() => {
              setPinInput('');
              setPinError(false);
            }, 500);
          }
        } else {
          setPinError(false);
        }
        return next;
      });
    },
    [osLockPin, onUnlock]
  );

  useEffect(() => {
    if (!open || !osLockPin) return;
    const onKey = (ev: KeyboardEvent) => {
      if (ev.key >= '0' && ev.key <= '9') {
        setShowPinPad(true);
        handleDigit(ev.key);
      } else if (ev.key === 'Backspace') {
        setPinInput((p) => p.slice(0, -1));
      } else if (ev.key === 'Escape' && isColorOs) {
        setShowPinPad(false);
      }
    };
    document.addEventListener('keydown', onKey);
    return () => document.removeEventListener('keydown', onKey);
  }, [open, osLockPin, isColorOs, handleDigit]);

  if (!open) return null;

  const isLowBattery = battery.supported && battery.level !== null && battery.level <= 20;
  const batteryColorClass = battery.charging
    ? 'text-[#22d3ee]'
    : isLowBattery
    ? 'text-rose-400'
    : 'text-emerald-300';
  const renderBatteryBadge = (compact = false) => {
    if (!battery.supported || battery.level === null) return null;
    const Icon = battery.charging
      ? BatteryCharging
      : isLowBattery
      ? BatteryLow
      : Battery;
    return (
      <span className={`inline-flex items-center gap-1 font-mono-num ${compact ? 'text-[11px]' : 'text-xs'} ${batteryColorClass}`}>
        <Icon className={compact ? 'w-3.5 h-3.5' : 'w-4 h-4'} />
        <span>
          {battery.level}%{battery.charging ? ' ⚡' : ''}
        </span>
      </span>
    );
  };

  const hours24 = now.getHours();
  const minsNum = now.getMinutes();
  const secsNum = now.getSeconds();
  const hourAngle = ((hours24 % 12) + minsNum / 60) * 30;
  const minAngle = (minsNum + secsNum / 60) * 6;
  const secAngle = secsNum * 6;
  const timeStr = now.toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' });
  const dateStr = now.toLocaleDateString([], { weekday: 'long', day: 'numeric', month: 'long' });
  const shortAodDate = now.toLocaleDateString([], { weekday: 'short', day: 'numeric', month: 'short' });

  /* ColorOS 17.0 Authentic Pitch-Black AMOLED Always-On Display + Optical Fingerprint Unlock */
  if (isColorOs && (!osLockPin || !showPinPad)) {
    return (
      <div className="no-print fixed inset-0 z-50 bg-black text-white flex flex-col items-center justify-between py-10 px-6 select-none">
        <div className="gd-os-overlay-card w-full max-w-xs flex items-center justify-between text-[11px] text-white/50">
          <span className="font-semibold flex items-center gap-1.5">
            <OsEditionMark edition="color_os" className="w-3.5 h-3.5" />
            <span>{appBrandTitle}</span>
          </span>
          <span className="font-mono-num">{deskMode}</span>
        </div>

        {/* Center AOD Analog Clock + Cyan Date + Live Battery/Dispatch Status */}
        <div className="gd-os-overlay-card flex flex-col items-center text-center space-y-4">
          <div className="relative w-48 h-48 flex items-center justify-center">
            <svg viewBox="0 0 200 200" className="w-full h-full">
              {[12, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11].map((num, idx) => {
                const rad = ((idx * 30 - 90) * Math.PI) / 180;
                const x = 100 + Math.cos(rad) * 76;
                const y = 100 + Math.sin(rad) * 76 + 4.5;
                const isMajor = num % 3 === 0;
                return (
                  <text
                    key={num}
                    x={x}
                    y={y}
                    textAnchor="middle"
                    fill={isMajor ? '#ffffff' : 'rgba(255,255,255,0.72)'}
                    fontSize={isMajor ? '14' : '11.5'}
                    fontWeight={isMajor ? '700' : '500'}
                    fontFamily="var(--font-display)"
                  >
                    {num}
                  </text>
                );
              })}
              {/* Hour Hand */}
              <line
                x1="100"
                y1="100"
                x2={100 + Math.cos(((hourAngle - 90) * Math.PI) / 180) * 42}
                y2={100 + Math.sin(((hourAngle - 90) * Math.PI) / 180) * 42}
                stroke="#ffffff"
                strokeWidth="3.5"
                strokeLinecap="round"
              />
              {/* Minute Hand */}
              <line
                x1="100"
                y1="100"
                x2={100 + Math.cos(((minAngle - 90) * Math.PI) / 180) * 58}
                y2={100 + Math.sin(((minAngle - 90) * Math.PI) / 180) * 58}
                stroke="#e2e8f0"
                strokeWidth="2.4"
                strokeLinecap="round"
              />
              {/* ColorOS Red Second Hand */}
              <line
                x1={100 - Math.cos(((secAngle - 90) * Math.PI) / 180) * 14}
                y1={100 - Math.sin(((secAngle - 90) * Math.PI) / 180) * 14}
                x2={100 + Math.cos(((secAngle - 90) * Math.PI) / 180) * 63}
                y2={100 + Math.sin(((secAngle - 90) * Math.PI) / 180) * 63}
                stroke="#ef4444"
                strokeWidth="1.6"
                strokeLinecap="round"
              />
              <circle cx="100" cy="100" r="3.5" fill="#ffffff" />
            </svg>
          </div>

          <div className="space-y-1.5">
            <div className="text-sm font-medium text-[#22d3ee]">{shortAodDate}</div>
            <div className="flex items-center justify-center gap-2.5">
              {renderBatteryBadge(false)}
              {!isOnline && (
                <span className="inline-flex items-center gap-1 text-[11px] font-semibold text-amber-400">
                  <WifiOff className="w-3.5 h-3.5" /> Offline
                </span>
              )}
            </div>
            {(colorOsAodClock || distinctDemandCount > 0 || pendingRowCount > 0) && (
              <div className="text-[11px] font-mono-num text-white/60">
                {distinctDemandCount} Demands · {pendingRowCount} Pending ·{' '}
                {colorOsPerformanceMode === 'gt_boost'
                  ? 'GT Boost'
                  : colorOsPerformanceMode === 'power_saver'
                  ? 'Power Saver'
                  : autoLockMinutes === 0
                  ? 'ColorOS 17'
                  : `Auto ${autoLockMinutes}m`}
              </div>
            )}
          </div>
        </div>

        {/* Bottom Concentric Optical In-Display Fingerprint Scanner */}
        <div className="gd-os-overlay-card flex flex-col items-center gap-3">
          <button
            type="button"
            onClick={() => {
              triggerOsHaptic(18);
              if (osLockPin) {
                setShowPinPad(true);
              } else {
                onUnlock();
              }
            }}
            title={osLockPin ? 'Tap Fingerprint to enter Lock PIN' : 'Tap Fingerprint to Unlock ColorOS 17'}
            aria-label="Unlock with Optical Fingerprint"
            className="group relative w-18 h-18 rounded-full flex items-center justify-center active:scale-90 transition-transform"
          >
            <svg viewBox="0 0 64 64" fill="none" className="w-16 h-16 text-white/85 group-hover:text-cyan-300 transition-colors">
              <circle cx="32" cy="32" r="27" stroke="currentColor" strokeWidth="1.5" strokeOpacity="0.28" />
              <path d="M18 24c4-5 24-5 28 0" stroke="currentColor" strokeWidth="2.1" strokeLinecap="round" />
              <path d="M14 31c6-6 30-6 36 0" stroke="currentColor" strokeWidth="2.1" strokeLinecap="round" />
              <path d="M13 38c8-5 30-5 38 0" stroke="currentColor" strokeWidth="2.1" strokeLinecap="round" />
              <path d="M16 45c7-4 25-4 32 0" stroke="currentColor" strokeWidth="2.1" strokeLinecap="round" />
              <path d="M22 51c5-2.5 15-2.5 20 0" stroke="currentColor" strokeWidth="2.1" strokeLinecap="round" />
              <path d="M22 17c5-3 15-3 20 0" stroke="currentColor" strokeWidth="2.1" strokeLinecap="round" />
            </svg>
          </button>
          <div className="flex items-center gap-4 text-[11px] text-white/55">
            <span>{osLockPin ? 'Touch sensor for PIN' : 'Tap fingerprint to unlock'}</span>
            <button
              type="button"
              onClick={onPowerOff}
              className="text-rose-400/80 hover:text-rose-300 font-semibold"
            >
              Power Off
            </button>
          </div>
        </div>
      </div>
    );
  }

  const backdropStyle = isColorOs
    ? 'bg-gradient-to-b from-[#061c22]/96 via-[#0a2b34]/95 to-[#05141a]/96'
    : isAppleOs
    ? 'bg-gradient-to-b from-[#0b172c]/94 via-[#122240]/92 to-[#0b1528]/96'
    : 'bg-gradient-to-b from-[#0a111d]/96 via-[#111c30]/95 to-[#080d16]/96';

  return (
    <div
      className={`no-print fixed inset-0 z-50 backdrop-blur-2xl text-white flex flex-col items-center justify-between p-6 select-none ${backdropStyle}`}
    >
      {/* Top Lock Status Strip */}
      <div className="gd-os-overlay-card w-full max-w-md flex items-center justify-between text-xs opacity-85">
        <span className="font-semibold flex items-center gap-1.5">
          <OsEditionMark edition={osEdition} className="w-3.5 h-3.5" />
          <span>{appBrandTitle} · {editionMeta.shortLabel}</span>
        </span>
        <span className="inline-flex items-center gap-2 font-mono-num">
          {!isOnline && <WifiOff className="w-3.5 h-3.5 text-amber-300" />}
          {renderBatteryBadge(true)}
          <span>{deskMode}</span>
        </span>
      </div>

      {/* Center Lock Screen Clock & Avatar */}
      <div className="gd-os-overlay-card flex flex-col items-center text-center space-y-5 w-full max-w-xs">
        <div>
          <div className={isAppleOs ? 'font-display font-bold text-7xl tracking-tighter text-white/95 font-mono-num' : 'font-display font-light text-6xl tracking-normal text-white font-mono-num'}>
            {timeStr}
          </div>
          <div className="text-sm text-slate-300 mt-2">{dateStr}</div>

          {/* Operator Profile Badge */}
          <div className="mt-4 flex flex-col items-center gap-1.5">
            <span
              className="w-12 h-12 rounded-full flex items-center justify-center text-white shadow-xl ring-2 ring-white/25"
              style={{ backgroundColor: editionMeta.accentHex }}
            >
              <User className="w-6 h-6" />
            </span>
            <div className="text-xs font-display font-bold">{userDisplayName || 'Dispatch Operator'}</div>
            <div className="text-[11px] font-mono-num text-slate-300">
              {distinctDemandCount} Demands · {pendingRowCount} Pending
            </div>
            {autoLockMinutes > 0 && (
              <div className="text-[10px] font-mono-num text-slate-400">
                Auto-Lock enabled ({autoLockMinutes}m idle)
              </div>
            )}
          </div>
        </div>

        {osLockPin ? (
          <div className="w-full space-y-3">
            <div className={`text-xs font-medium ${pinError ? 'text-rose-400' : 'text-slate-300'}`}>
              {pinError ? 'Wrong PIN — try again' : 'Enter 4-digit Lock PIN'}
            </div>
            <div className={`flex justify-center gap-3 ${pinError ? 'gd-os-shake' : ''}`}>
              {[0, 1, 2, 3].map((i) => (
                <span
                  key={i}
                  className={`w-3.5 h-3.5 rounded-full border transition-all ${
                    i < pinInput.length
                      ? pinError
                        ? 'bg-rose-500 border-rose-400 scale-110'
                        : isColorOs
                        ? 'bg-[#ef5a42] border-orange-300 scale-110'
                        : 'bg-sky-400 border-sky-300 scale-110'
                      : 'border-white/40 bg-white/5'
                  }`}
                />
              ))}
            </div>
            <div className="grid grid-cols-3 gap-2 pt-1">
              {['1', '2', '3', '4', '5', '6', '7', '8', '9'].map((d) => (
                <button
                  key={d}
                  type="button"
                  onClick={() => handleDigit(d)}
                  className={`h-12 ${
                    isColorOs || isAppleOs ? 'rounded-full' : 'rounded-lg'
                  } bg-white/10 hover:bg-white/20 active:scale-95 font-display font-bold text-lg transition-all`}
                >
                  {d}
                </button>
              ))}
              <button
                type="button"
                onClick={isColorOs ? () => setShowPinPad(false) : onResetForgottenPin}
                className={`h-12 ${
                  isColorOs || isAppleOs ? 'rounded-full' : 'rounded-lg'
                } bg-white/5 hover:bg-white/15 text-[11px] text-slate-300 font-semibold transition-all`}
              >
                {isColorOs ? 'AOD' : 'Reset'}
              </button>
              <button
                type="button"
                onClick={() => handleDigit('0')}
                className={`h-12 ${
                  isColorOs || isAppleOs ? 'rounded-full' : 'rounded-lg'
                } bg-white/10 hover:bg-white/20 active:scale-95 font-display font-bold text-lg transition-all`}
              >
                0
              </button>
              <button
                type="button"
                onClick={() => setPinInput((p) => p.slice(0, -1))}
                className={`h-12 ${
                  isColorOs || isAppleOs ? 'rounded-full' : 'rounded-lg'
                } bg-white/5 hover:bg-white/15 flex items-center justify-center transition-all`}
                aria-label="Backspace"
              >
                <Delete className="w-4 h-4" />
              </button>
            </div>
            {isColorOs && (
              <button
                type="button"
                onClick={onResetForgottenPin}
                className="text-[11px] text-white/55 hover:text-white underline"
              >
                Forgot Lock PIN? Reset
              </button>
            )}
          </div>
        ) : (
          <button
            type="button"
            onClick={() => {
              triggerOsHaptic(15);
              onUnlock();
            }}
            className={`px-6 py-3 ${
              isAppleOs
                ? 'rounded-full bg-white/20 hover:bg-white/30 backdrop-blur-md border border-white/25'
                : 'rounded-lg bg-[#0078d4] hover:bg-[#0067b8]'
            } active:scale-95 text-white font-display font-bold text-sm inline-flex items-center gap-2 shadow-xl transition-all`}
          >
            <Unlock className="w-4 h-4" />
            <span>{isAppleOs ? 'Click to Unlock macOS' : 'Sign in to Windows 11'}</span>
          </button>
        )}
      </div>

      {/* Bottom Power Action */}
      <div className="gd-os-overlay-card flex items-center gap-3">
        <button
          type="button"
          onClick={onPowerOff}
          className="px-3.5 py-1.5 rounded-full bg-white/10 hover:bg-rose-600/80 text-xs font-semibold inline-flex items-center gap-1.5 transition-colors"
        >
          <Power className="w-3.5 h-3.5" /> Power Off
        </button>
      </div>
    </div>
  );
};

interface OsPowerTransitionOverlayProps {
  phase: OsPowerPhase;
  appBrandTitle: string;
  osEdition?: OsEditionId;
  onPowerOn: () => void;
}

export const OsPowerTransitionOverlay: React.FC<OsPowerTransitionOverlayProps> = ({
  phase,
  appBrandTitle,
  osEdition = 'apple_os',
  onPowerOn,
}) => {
  if (phase === 'active') return null;

  const editionMeta = getOsEditionPreset(osEdition);
  const isAppleOs = osEdition === 'apple_os';
  const isColorOs = osEdition === 'color_os';

  if (phase === 'powered_off') {
    return (
      <div className="no-print fixed inset-0 z-50 bg-black text-slate-200 flex flex-col items-center justify-center p-6 select-none">
        <div className="gd-os-overlay-card gd-os-modal-enter flex flex-col items-center text-center space-y-5">
          <button
            type="button"
            onClick={onPowerOn}
            aria-label="Power On GaadiOS"
            className="w-20 h-20 rounded-full bg-slate-900 border-2 hover:text-white flex items-center justify-center active:scale-95 transition-all"
            style={{
              borderColor: editionMeta.accentHex,
              color: editionMeta.accentHex,
              boxShadow: `0 0 40px ${editionMeta.accentHex}44`,
            }}
          >
            <Power className="w-9 h-9" />
          </button>
          <div>
            <div className="font-display font-bold text-lg text-white">
              {appBrandTitle} · {editionMeta.shortLabel} Powered Off
            </div>
            <p className="text-xs text-slate-400 mt-1">
              Workspace aur dispatch data bilkul safe hai. Tap Power button to start.
            </p>
          </div>
        </div>
      </div>
    );
  }

  const label =
    phase === 'shutting_down'
      ? isAppleOs
        ? 'Shutting Down macOS...'
        : isColorOs
        ? 'Saving Workspace · Powering Off...'
        : 'Shutting down Windows...'
      : phase === 'restarting'
      ? isAppleOs
        ? 'Restarting macOS...'
        : isColorOs
        ? 'Restarting ColorOS 15...'
        : 'Restarting Windows...'
      : isAppleOs
      ? 'Starting macOS...'
      : isColorOs
      ? 'Booting ColorOS 15...'
      : 'Welcome to Windows 11 Pro...';

  return (
    <div
      className={`no-print fixed inset-0 z-50 text-white flex flex-col items-center justify-center p-6 select-none ${
        isAppleOs ? 'bg-black' : isColorOs ? 'bg-[#041116]' : 'bg-[#080d16]'
      }`}
    >
      <div className="gd-os-overlay-card gd-os-modal-enter flex flex-col items-center text-center space-y-5 w-full max-w-xs">
        <div
          className={`w-18 h-18 flex items-center justify-center ${
            isColorOs
              ? 'rounded-full border border-teal-400/35 bg-teal-500/10'
              : isAppleOs
              ? 'rounded-3xl text-white'
              : 'rounded-xl'
          }`}
        >
          <OsEditionMark edition={osEdition} className="w-12 h-12" />
        </div>

        {osEdition === 'windows_os' && phase !== 'shutting_down' ? (
          <div className="flex flex-col items-center gap-3">
            <span className="w-7 h-7 rounded-full border-2 border-white/15 border-t-[#4cc2ff] gd-os-ring-spin" />
            <div className="text-xs text-slate-300 font-medium">{label}</div>
          </div>
        ) : (
          <>
            <div className="space-y-1">
              <div className="font-display font-bold text-base">
                {isColorOs ? 'ColorOS 15' : `${appBrandTitle} ${editionMeta.shortLabel}`}
              </div>
              <div className="text-xs text-slate-400">{label}</div>
            </div>
            <div className="w-48 h-1 rounded-full bg-white/15 overflow-hidden">
              <div
                className="h-full rounded-full gd-os-boot-bar"
                style={{
                  background: isColorOs
                    ? 'linear-gradient(90deg, #00a884, #38bdf8)'
                    : '#ffffff',
                }}
              />
            </div>
          </>
        )}
      </div>
    </div>
  );
};

/* Windows 11 Style Clipboard History (Alt+V) & Night Light / Power Saver Overlay */
interface OsClipboardDrawerProps {
  open: boolean;
  onClose: () => void;
  osEdition: OsEditionId;
  wallpaperId: OsWallpaperId;
  items: OsClipboardItem[];
  onCopyItem: (text: string) => void;
  onTogglePin: (id: string) => void;
  onRemoveItem: (id: string) => void;
  onClearAll: () => void;
}

export const OsClipboardDrawer: React.FC<OsClipboardDrawerProps> = ({
  open,
  onClose,
  osEdition,
  wallpaperId,
  items,
  onCopyItem,
  onTogglePin,
  onRemoveItem,
  onClearAll,
}) => {
  const [copiedId, setCopiedId] = useState<string | null>(null);

  useEffect(() => {
    if (!open) return;
    const onKey = (ev: KeyboardEvent) => {
      if (ev.key === 'Escape') onClose();
    };
    document.addEventListener('keydown', onKey);
    return () => document.removeEventListener('keydown', onKey);
  }, [open, onClose]);

  if (!open) return null;

  const wallpaper = getOsWallpaperPreset(wallpaperId);
  const editionMeta = getOsEditionPreset(osEdition);
  const isColorOs = osEdition === 'color_os';
  const isAppleOs = osEdition === 'apple_os';
  const isLight = wallpaper.isLight;

  const orderedItems = [...items].sort((a, b) => Number(Boolean(b.pinned)) - Number(Boolean(a.pinned)));

  return (
    <div
      className="no-print fixed inset-0 z-50 flex items-center justify-center p-3 bg-slate-950/55 backdrop-blur-sm"
      onMouseDown={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
    >
      <div
        className={`gd-os-modal-enter w-full max-w-md max-h-[82vh] flex flex-col border shadow-2xl overflow-hidden ${
          isColorOs ? 'rounded-[28px]' : isAppleOs ? 'rounded-[20px]' : 'rounded-[10px]'
        } ${
          isLight
            ? 'bg-white/96 border-slate-300 text-slate-900'
            : 'bg-slate-900/96 border-white/15 text-slate-100'
        }`}
      >
        <div className="px-4 py-3 border-b border-current/10 flex items-center justify-between gap-2">
          <div className="flex items-center gap-2 min-w-0">
            <ClipboardPaste className="w-4 h-4 shrink-0" style={{ color: editionMeta.accentHex }} />
            <div className="min-w-0">
              <div className="font-display font-bold text-xs truncate">
                {osEdition === 'windows_os' ? 'Windows 11 Clipboard History' : `${editionMeta.shortLabel} Clipboard`}
              </div>
              <div className="text-[10.5px] opacity-65 font-mono-num">
                {items.length} recent items · Shortcut Alt+V
              </div>
            </div>
          </div>
          <div className="flex items-center gap-1.5 shrink-0">
            {items.length > 0 && (
              <button
                type="button"
                onClick={onClearAll}
                className="px-2 py-1 rounded-md border border-rose-500/35 text-rose-400 hover:bg-rose-500/10 text-[10.5px] font-semibold"
              >
                Clear Unpinned
              </button>
            )}
            <button
              type="button"
              onClick={onClose}
              className="p-1 rounded-full hover:bg-current/10"
              aria-label="Close clipboard history"
            >
              <X className="w-4 h-4" />
            </button>
          </div>
        </div>

        <div className="p-3 overflow-y-auto space-y-2 text-xs">
          {orderedItems.length === 0 ? (
            <div className="py-10 text-center space-y-1.5 opacity-70">
              <ClipboardList className="w-7 h-7 mx-auto opacity-50" />
              <div className="font-semibold">Clipboard History Khali Hai</div>
              <p className="text-[11px] max-w-xs mx-auto">
                Koi bhi Sales Order, Gaadi Number ya VL01N Queue copy karein — wo yahan automatic save ho jayega.
              </p>
            </div>
          ) : (
            orderedItems.map((item) => {
              const copied = copiedId === item.id;
              return (
                <div
                  key={item.id}
                  className={`p-2.5 border ${
                    isColorOs ? 'rounded-2xl' : 'rounded-xl'
                  } border-current/12 bg-current/5 flex items-start justify-between gap-2`}
                >
                  <button
                    type="button"
                    onClick={() => {
                      onCopyItem(item.text);
                      setCopiedId(item.id);
                      window.setTimeout(() => setCopiedId((prev) => (prev === item.id ? null : prev)), 1200);
                    }}
                    className="flex-1 text-left min-w-0 group"
                    title="Click to copy back to clipboard"
                  >
                    <div className="font-mono-num text-[11.5px] break-words line-clamp-3 group-hover:text-sky-400 transition-colors">
                      {item.text}
                    </div>
                    <div className="mt-1 flex items-center gap-2 text-[10px] opacity-60 font-mono-num">
                      <span>
                        {new Date(item.copiedAtIso).toLocaleTimeString([], {
                          hour: '2-digit',
                          minute: '2-digit',
                        })}
                      </span>
                      <span>·</span>
                      <span>{copied ? 'Copied!' : 'Tap to copy'}</span>
                    </div>
                  </button>
                  <div className="flex items-center gap-1 shrink-0">
                    <button
                      type="button"
                      onClick={() => {
                        onCopyItem(item.text);
                        setCopiedId(item.id);
                        window.setTimeout(() => setCopiedId((prev) => (prev === item.id ? null : prev)), 1200);
                      }}
                      className="p-1.5 rounded-lg hover:bg-current/10"
                      title="Copy"
                    >
                      {copied ? <Check className="w-3.5 h-3.5 text-emerald-400" /> : <Copy className="w-3.5 h-3.5" />}
                    </button>
                    <button
                      type="button"
                      onClick={() => onTogglePin(item.id)}
                      className={`p-1.5 rounded-lg hover:bg-current/10 ${
                        item.pinned ? 'text-amber-400' : 'opacity-65'
                      }`}
                      title={item.pinned ? 'Unpin item' : 'Pin item'}
                    >
                      {item.pinned ? <PinOff className="w-3.5 h-3.5" /> : <Pin className="w-3.5 h-3.5" />}
                    </button>
                    <button
                      type="button"
                      onClick={() => onRemoveItem(item.id)}
                      className="p-1.5 rounded-lg hover:bg-rose-500/15 text-rose-400"
                      title="Delete item"
                    >
                      <Trash2 className="w-3.5 h-3.5" />
                    </button>
                  </div>
                </div>
              );
            })
          )}
        </div>
      </div>
    </div>
  );
};

export const OsNightLightFilter: React.FC<{
  nightLight: boolean;
  powerSaver: boolean;
}> = ({ nightLight, powerSaver }) => {
  if (!nightLight && !powerSaver) return null;
  return (
    <div
      aria-hidden="true"
      className="no-print pointer-events-none fixed inset-0 z-[45] transition-colors duration-300"
      style={{
        backgroundColor: nightLight
          ? 'rgba(255, 168, 64, 0.11)'
          : 'rgba(2, 6, 23, 0.12)',
        mixBlendMode: nightLight ? 'multiply' : 'normal',
      }}
    />
  );
};

/* OS Sticky Shift Notes & Handover Pad (Alt+N) */
interface OsShiftNotesDrawerProps {
  open: boolean;
  onClose: () => void;
  osEdition: OsEditionId;
  wallpaperId: OsWallpaperId;
  notes: OsShiftNoteItem[];
  onAddNote: (tag: OsShiftNoteTag, text: string) => void;
  onRemoveNote: (id: string) => void;
  onCopyNote: (text: string) => void;
}

const SHIFT_NOTE_TAG_STYLES: Record<OsShiftNoteTag, string> = {
  Gate: 'bg-sky-500/15 text-sky-400 border-sky-500/35',
  Hold: 'bg-amber-500/15 text-amber-400 border-amber-500/35',
  Phone: 'bg-emerald-500/15 text-emerald-400 border-emerald-500/35',
  Shift: 'bg-indigo-500/15 text-indigo-400 border-indigo-500/35',
};

export const OsShiftNotesDrawer: React.FC<OsShiftNotesDrawerProps> = ({
  open,
  onClose,
  osEdition,
  wallpaperId,
  notes,
  onAddNote,
  onRemoveNote,
  onCopyNote,
}) => {
  const [draftTag, setDraftTag] = useState<OsShiftNoteTag>('Gate');
  const [draftText, setDraftText] = useState('');
  const [copiedId, setCopiedId] = useState<string | null>(null);

  useEffect(() => {
    if (!open) return;
    const onKey = (ev: KeyboardEvent) => {
      if (ev.key === 'Escape') onClose();
    };
    document.addEventListener('keydown', onKey);
    return () => document.removeEventListener('keydown', onKey);
  }, [open, onClose]);

  if (!open) return null;

  const wallpaper = getOsWallpaperPreset(wallpaperId);
  const editionMeta = getOsEditionPreset(osEdition);
  const isColorOs = osEdition === 'color_os';
  const isAppleOs = osEdition === 'apple_os';
  const isLight = wallpaper.isLight;

  const handleCreate = (e: React.FormEvent) => {
    e.preventDefault();
    const clean = draftText.trim();
    if (!clean) return;
    onAddNote(draftTag, clean);
    setDraftText('');
  };

  return (
    <div
      className="no-print fixed inset-0 z-50 flex items-center justify-center p-3 bg-slate-950/55 backdrop-blur-sm"
      onMouseDown={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
    >
      <div
        className={`gd-os-modal-enter w-full max-w-md max-h-[84vh] flex flex-col border shadow-2xl overflow-hidden ${
          isColorOs ? 'rounded-[28px]' : isAppleOs ? 'rounded-[20px]' : 'rounded-[10px]'
        } ${
          isLight
            ? 'bg-white/96 border-slate-300 text-slate-900'
            : 'bg-slate-900/96 border-white/15 text-slate-100'
        }`}
      >
        <div className="px-4 py-3 border-b border-current/10 flex items-center justify-between gap-2">
          <div className="flex items-center gap-2 min-w-0">
            <StickyNote className="w-4 h-4 shrink-0 text-amber-400" />
            <div className="min-w-0">
              <div className="font-display font-bold text-xs truncate">
                {isAppleOs
                  ? 'macOS Stickies — Shift Pad'
                  : isColorOs
                  ? 'ColorOS Keep — Shift Notes'
                  : 'Windows Sticky Notes — Dispatch Pad'}
              </div>
              <div className="text-[10.5px] opacity-65 font-mono-num">
                {notes.length} saved · Shortcut Alt+N
              </div>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-1 rounded-full hover:bg-current/10"
            aria-label="Close shift notes"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <form onSubmit={handleCreate} className="p-3 border-b border-current/10 space-y-2 text-xs">
          <div className="grid grid-cols-4 gap-1.5">
            {(['Gate', 'Hold', 'Phone', 'Shift'] as OsShiftNoteTag[]).map((tag) => (
              <button
                key={tag}
                type="button"
                onClick={() => setDraftTag(tag)}
                className={`py-1 ${
                  isColorOs ? 'rounded-full' : 'rounded-lg'
                } border text-[11px] font-bold transition-all ${
                  draftTag === tag
                    ? 'text-white shadow-xs'
                    : 'border-current/15 opacity-80 hover:opacity-100'
                }`}
                style={
                  draftTag === tag
                    ? { backgroundColor: editionMeta.accentHex, borderColor: editionMeta.accentHex }
                    : undefined
                }
              >
                {tag}
              </button>
            ))}
          </div>
          <div className="flex items-center gap-2">
            <input
              type="text"
              value={draftText}
              onChange={(e) => setDraftText(e.target.value)}
              placeholder="Gaadi No, Driver Phone, Hold Party ya Handover note..."
              className="flex-1 px-3 py-1.5 rounded-xl border border-current/20 bg-transparent text-xs outline-none focus:border-sky-400"
              autoFocus
            />
            <button
              type="submit"
              className={`px-3 py-1.5 ${
                isColorOs ? 'rounded-full' : 'rounded-xl'
              } text-white font-semibold inline-flex items-center gap-1 shrink-0`}
              style={{ backgroundColor: editionMeta.accentHex }}
            >
              <Plus className="w-3.5 h-3.5" /> Add
            </button>
          </div>
        </form>

        <div className="p-3 overflow-y-auto space-y-2 text-xs">
          {notes.length === 0 ? (
            <div className="py-9 text-center space-y-1.5 opacity-70">
              <StickyNote className="w-7 h-7 mx-auto opacity-50" />
              <div className="font-semibold">Koi Shift Note Nahi Hai</div>
              <p className="text-[11px] max-w-xs mx-auto">
                Gate truck numbers, driver phones ya shift handover notes yahan save karein.
              </p>
            </div>
          ) : (
            notes.map((n) => {
              const copied = copiedId === n.id;
              return (
                <div
                  key={n.id}
                  className={`p-2.5 border ${
                    isColorOs ? 'rounded-2xl' : 'rounded-xl'
                  } border-current/12 bg-current/5 flex items-start justify-between gap-2`}
                >
                  <div className="min-w-0 flex-1 space-y-1">
                    <div className="flex items-center gap-2 text-[10px]">
                      <span
                        className={`px-1.5 py-0.5 rounded border font-bold ${SHIFT_NOTE_TAG_STYLES[n.tag]}`}
                      >
                        {n.tag}
                      </span>
                      <span className="font-mono-num opacity-60">
                        {new Date(n.createdAtIso).toLocaleTimeString([], {
                          hour: '2-digit',
                          minute: '2-digit',
                        })}
                      </span>
                    </div>
                    <div className="text-xs break-words leading-relaxed">{n.text}</div>
                  </div>
                  <div className="flex items-center gap-1 shrink-0">
                    <button
                      type="button"
                      onClick={() => {
                        onCopyNote(n.text);
                        setCopiedId(n.id);
                        window.setTimeout(() => setCopiedId((p) => (p === n.id ? null : p)), 1200);
                      }}
                      className="p-1.5 rounded-lg hover:bg-current/10"
                      title="Copy note"
                    >
                      {copied ? <Check className="w-3.5 h-3.5 text-emerald-400" /> : <Copy className="w-3.5 h-3.5" />}
                    </button>
                    <button
                      type="button"
                      onClick={() => onRemoveNote(n.id)}
                      className="p-1.5 rounded-lg hover:bg-rose-500/15 text-rose-400"
                      title="Delete note"
                    >
                      <Trash2 className="w-3.5 h-3.5" />
                    </button>
                  </div>
                </div>
              );
            })
          )}
        </div>
      </div>
    </div>
  );
};


