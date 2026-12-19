import React from 'react';
import {
  Check,
  Clock,
  Maximize2,
  Minimize2,
  Monitor,
  Moon,
  Palette,
  PanelLeft,
  RotateCcw,
  SlidersHorizontal,
  Star,
  Sun,
  X,
} from 'lucide-react';
import {
  ACTUAL_NATIVE_DISPLAY_SIZE,
  APP_THEMES,
  AppThemeDefinition,
  AppThemeId,
  DisplaySizeSettings,
  isDisplaySizeEqual,
  SubWindowSizeMode,
  TabBarLayoutMode,
  TabBarScopeMode,
  TabBarSizeMode,
  TableDensityMode,
  ThemeScheduleSettings,
  WorkspaceWidthMode,
} from '../utils/appThemes';
import {
  SCREEN_ACTUAL_PRESET,
  SCREEN_COMPACT_PRESET,
  SCREEN_LAPTOP_PRESET,
  SCREEN_LARGE_PRESET,
} from './DisplayElementCustomizer';

interface ThemeSettingsModalProps {
  activeThemeId: AppThemeId;
  defaultThemeId: AppThemeId;
  tableDensity: TableDensityMode;
  displaySize: DisplaySizeSettings;
  defaultDisplaySize: DisplaySizeSettings;
  navTabs?: Array<{ id: string; label: string }>;
  themeSchedule?: ThemeScheduleSettings;
  onChangeThemeSchedule?: (next: ThemeScheduleSettings) => void;
  onSelectTheme: (themeId: AppThemeId) => void;
  onSetDefaultTheme: (themeId: AppThemeId) => void;
  onChangeDensity: (density: TableDensityMode) => void;
  onChangeDisplaySize: (next: DisplaySizeSettings) => void;
  onSaveDefaultDisplaySize: (size: DisplaySizeSettings) => void;
  onApplyDefaultDisplaySize: () => void;
  onResetActualSize: () => void;
  onClose: () => void;
}

export const ThemeSettingsModal: React.FC<ThemeSettingsModalProps> = ({
  activeThemeId,
  defaultThemeId,
  tableDensity,
  displaySize,
  defaultDisplaySize,
  navTabs = [],
  themeSchedule,
  onChangeThemeSchedule,
  onSelectTheme,
  onSetDefaultTheme,
  onChangeDensity,
  onChangeDisplaySize,
  onSaveDefaultDisplaySize,
  onApplyDefaultDisplaySize,
  onResetActualSize,
  onClose,
}) => {
  const activeDef = APP_THEMES.find((t) => t.id === activeThemeId) || APP_THEMES[0];
  const defaultDef = APP_THEMES.find((t) => t.id === defaultThemeId) || APP_THEMES[0];

  const isActualNative =
    isDisplaySizeEqual(displaySize, ACTUAL_NATIVE_DISPLAY_SIZE) &&
    tableDensity === 'comfortable';

  const isSavedDefaultMatch = isDisplaySizeEqual(displaySize, defaultDisplaySize);

  const orderedNavTabs = React.useMemo(() => {
    if (navTabs.length === 0) return [];
    const byId = new Map(navTabs.map((t) => [t.id, t]));
    const seen = new Set<string>();
    const out: Array<{ id: string; label: string }> = [];
    for (const id of displaySize.tabOrder || []) {
      const hit = byId.get(id);
      if (hit && !seen.has(id)) {
        seen.add(id);
        out.push(hit);
      }
    }
    for (const t of navTabs) {
      if (!seen.has(t.id)) {
        seen.add(t.id);
        out.push(t);
      }
    }
    return out;
  }, [navTabs, displaySize.tabOrder]);

  const hiddenSet = new Set(displaySize.hiddenTabs || []);

  const moveTab = (tabId: string, delta: -1 | 1) => {
    const ids = orderedNavTabs.map((t) => t.id);
    const idx = ids.indexOf(tabId);
    const target = idx + delta;
    if (idx < 0 || target < 0 || target >= ids.length) return;
    const copy = [...ids];
    const [moved] = copy.splice(idx, 1);
    copy.splice(target, 0, moved);
    onChangeDisplaySize({ ...displaySize, tabOrder: copy });
  };

  const toggleTabHidden = (tabId: string) => {
    if (tabId === 'quick_input') return;
    const nextHidden = new Set(displaySize.hiddenTabs || []);
    if (nextHidden.has(tabId)) nextHidden.delete(tabId);
    else nextHidden.add(tabId);
    onChangeDisplaySize({ ...displaySize, hiddenTabs: Array.from(nextHidden) });
  };

  return (
    <div
      className="no-print fixed inset-0 z-50 bg-slate-900/55 flex items-center justify-center p-4"
      onClick={onClose}
    >
      <div
        className="bg-white border border-slate-200 rounded-lg shadow-xl max-w-4xl w-full max-h-[90vh] flex flex-col overflow-hidden"
        onClick={(e) => e.stopPropagation()}
      >
        <div className="px-5 py-4 border-b border-slate-200 flex items-center justify-between gap-4 shrink-0">
          <div className="min-w-0">
            <h2 className="text-base font-semibold text-slate-900 flex items-center gap-2">
              <Palette className="w-4 h-4 text-blue-700" />
              Software Themes, Screen Fit &amp; Size Control
            </h2>
            <p className="text-xs text-slate-500 mt-0.5">
              Sidebar width, Sub-Windows (Modals), Screen Zoom aur Theme adjust karein — Default save ya 1-click Actual Size (100%) reset karein.
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Close theme settings"
            className="p-1.5 text-slate-400 hover:text-slate-700 rounded-md hover:bg-slate-100"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="p-5 overflow-y-auto space-y-5 flex-1">
          {/* Software Size, Sidebar & Sub-Window Adjust Studio */}
          <div className="border border-blue-200 bg-blue-50/40 rounded-lg p-4 space-y-4">
            <div className="flex flex-wrap items-center justify-between gap-2 border-b border-blue-200/70 pb-3">
              <div>
                <div className="text-xs font-bold uppercase tracking-wide text-blue-950 flex items-center gap-1.5">
                  <SlidersHorizontal className="w-3.5 h-3.5 text-blue-700" />
                  Sidebar, Sub-Windows &amp; Software Size Adjust
                </div>
                <p className="text-[11px] text-slate-600 mt-0.5">
                  Active: <strong className="font-mono-num">{displaySize.uiScalePct}%</strong> Zoom ·{' '}
                  Sidebar{' '}
                  <strong className="font-mono-num">
                    {displaySize.sidebarCollapsed ? 'Mini (68px)' : `${displaySize.sidebarWidthPx}px`}
                  </strong>{' '}
                  · Tab Bar{' '}
                  <strong className="uppercase">
                    {displaySize.tabBarSize} ({displaySize.tabBarHeightPx}px · {displaySize.tabBarLayout})
                  </strong>{' '}
                  · Page <strong className="uppercase">{displaySize.workspaceWidth}</strong>
                </p>
              </div>
              <div className="flex flex-wrap items-center gap-1.5">
                {!isSavedDefaultMatch && (
                  <button
                    type="button"
                    onClick={onApplyDefaultDisplaySize}
                    title="Revert changes back to previously saved default"
                    className="inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md whitespace-nowrap"
                  >
                    <RotateCcw className="w-3.5 h-3.5" />
                    Restore Default
                  </button>
                )}
                <button
                  type="button"
                  onClick={() => onSaveDefaultDisplaySize(displaySize)}
                  className="inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-semibold text-blue-800 bg-white border border-blue-300 hover:bg-blue-50 rounded-md whitespace-nowrap"
                >
                  <Star className="w-3.5 h-3.5" />
                  {isSavedDefaultMatch ? 'Saved as Default ✓' : 'Save as Default'}
                </button>
                <button
                  type="button"
                  onClick={() => onChangeDisplaySize({ ...displaySize, ...SCREEN_LAPTOP_PRESET })}
                  title="Laptop Comfort Fit: 1366px / 1440px comfortable table & button spacing [Ctrl+Alt+7]"
                  className="inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-semibold text-[#0057c2] bg-[#ebf3ff] border border-[#0070f2]/40 hover:bg-[#dbeafe] rounded-md whitespace-nowrap"
                >
                  <Monitor className="w-3.5 h-3.5" />
                  Laptop Comfort
                </button>
                <button
                  type="button"
                  onClick={onResetActualSize}
                  disabled={isActualNative}
                  title="Reset UI Scale to 100%, Sidebar 248px, Standard Modals & 1600px Page [Ctrl+Alt+0]"
                  className="inline-flex items-center gap-1 px-3 py-1.5 text-xs font-semibold text-white bg-slate-900 hover:bg-slate-800 rounded-md disabled:opacity-45 whitespace-nowrap"
                >
                  <Minimize2 className="w-3.5 h-3.5" />
                  Reset Actual Size (100%)
                </button>
              </div>
            </div>

            <div className="grid grid-cols-1 md:grid-cols-2 gap-4 text-xs">
              {/* UI / Text & Card Scale */}
              <div className="bg-white border border-slate-200 rounded-md p-3 space-y-2">
                <div className="flex items-center justify-between">
                  <span className="font-semibold text-slate-800">Software UI &amp; Font Size</span>
                  <span className="font-mono-num font-bold text-blue-700">
                    {displaySize.uiScalePct}%
                  </span>
                </div>
                <div className="flex items-center gap-2">
                  <button
                    type="button"
                    onClick={() =>
                      onChangeDisplaySize({
                        ...displaySize,
                        uiScalePct: Math.max(85, displaySize.uiScalePct - 5),
                      })
                    }
                    className="px-2 py-1 border border-slate-300 rounded hover:bg-slate-100 font-mono-num font-bold"
                  >
                    −
                  </button>
                  <input
                    type="range"
                    min={85}
                    max={115}
                    step={5}
                    value={displaySize.uiScalePct}
                    onChange={(e) =>
                      onChangeDisplaySize({
                        ...displaySize,
                        uiScalePct: Number(e.target.value),
                      })
                    }
                    className="flex-1 accent-blue-700"
                  />
                  <button
                    type="button"
                    onClick={() =>
                      onChangeDisplaySize({
                        ...displaySize,
                        uiScalePct: Math.min(115, displaySize.uiScalePct + 5),
                      })
                    }
                    className="px-2 py-1 border border-slate-300 rounded hover:bg-slate-100 font-mono-num font-bold"
                  >
                    +
                  </button>
                </div>
                <div className="flex flex-wrap gap-1 pt-0.5">
                  {[85, 90, 95, 100, 105, 110, 115].map((pct) => (
                    <button
                      key={pct}
                      type="button"
                      onClick={() => onChangeDisplaySize({ ...displaySize, uiScalePct: pct })}
                      className={`px-1.5 py-0.5 text-[10px] font-mono-num rounded border ${
                        displaySize.uiScalePct === pct
                          ? 'bg-blue-700 text-white border-blue-700 font-bold'
                          : 'bg-slate-50 text-slate-700 border-slate-200 hover:bg-slate-100'
                      }`}
                    >
                      {pct === 100 ? '100% Actual' : `${pct}%`}
                    </button>
                  ))}
                </div>
              </div>

              {/* Left Sidebar Width & Collapse */}
              <div className="bg-white border border-slate-200 rounded-md p-3 space-y-2">
                <div className="flex items-center justify-between gap-2">
                  <span className="font-semibold text-slate-800 flex items-center gap-1.5">
                    <PanelLeft className="w-3.5 h-3.5 text-slate-500" />
                    Left Sidebar Size
                  </span>
                  <div className="flex items-center gap-1.5">
                    <button
                      type="button"
                      onClick={() =>
                        onChangeDisplaySize({
                          ...displaySize,
                          sidebarCollapsed: !displaySize.sidebarCollapsed,
                        })
                      }
                      className={`px-2 py-0.5 text-[10px] font-semibold rounded border ${
                        displaySize.sidebarCollapsed
                          ? 'bg-indigo-700 text-white border-indigo-700'
                          : 'bg-slate-100 text-slate-700 border-slate-300 hover:bg-slate-200'
                      }`}
                    >
                      {displaySize.sidebarCollapsed ? 'Expand Full' : 'Mini Icons Only'}
                    </button>
                    <span className="font-mono-num font-bold text-slate-700">
                      {displaySize.sidebarCollapsed ? '68px' : `${displaySize.sidebarWidthPx}px`}
                    </span>
                  </div>
                </div>
                <div className="flex items-center gap-2">
                  <input
                    type="range"
                    min={190}
                    max={340}
                    step={4}
                    disabled={displaySize.sidebarCollapsed}
                    value={displaySize.sidebarWidthPx}
                    onChange={(e) =>
                      onChangeDisplaySize({
                        ...displaySize,
                        sidebarWidthPx: Number(e.target.value),
                      })
                    }
                    className="flex-1 accent-blue-700 disabled:opacity-45"
                  />
                  <button
                    type="button"
                    onClick={() =>
                      onChangeDisplaySize({
                        ...displaySize,
                        sidebarWidthPx: 248,
                        sidebarCollapsed: false,
                      })
                    }
                    className="px-2 py-0.5 text-[10px] font-mono-num font-semibold bg-slate-100 border border-slate-300 rounded hover:bg-slate-200"
                  >
                    248px Actual
                  </button>
                </div>
                <p className="text-[10px] text-slate-500">
                  Tip: Sidebar ki right edge ko drag karke bhi resize kar sakte hain (double-click = 248px reset).
                </p>
              </div>

              {/* Sub-Windows (Modals) Size */}
              <div className="bg-white border border-slate-200 rounded-md p-3 space-y-2">
                <div className="flex items-center justify-between">
                  <span className="font-semibold text-slate-800 flex items-center gap-1.5">
                    <Maximize2 className="w-3.5 h-3.5 text-slate-500" />
                    Sub-Windows (Popup Modals) Size
                  </span>
                </div>
                <div className="grid grid-cols-4 gap-1.5">
                  {(
                    [
                      ['compact', 'Compact'],
                      ['standard', 'Actual (Std)'],
                      ['wide', 'Wide'],
                      ['fullscreen', 'Full 97%'],
                    ] as Array<[SubWindowSizeMode, string]>
                  ).map(([mode, label]) => (
                    <button
                      key={mode}
                      type="button"
                      onClick={() =>
                        onChangeDisplaySize({ ...displaySize, subWindowSize: mode })
                      }
                      className={`px-2 py-1.5 text-[11px] font-semibold rounded border transition-colors whitespace-nowrap ${
                        displaySize.subWindowSize === mode
                          ? 'bg-slate-900 text-white border-slate-900'
                          : 'bg-slate-50 text-slate-700 border-slate-200 hover:bg-slate-100'
                      }`}
                    >
                      {label}
                    </button>
                  ))}
                </div>
              </div>

              {/* Main Page / Sheet Container Width */}
              <div className="bg-white border border-slate-200 rounded-md p-3 space-y-2">
                <div className="flex items-center justify-between">
                  <span className="font-semibold text-slate-800 flex items-center gap-1.5">
                    <Monitor className="w-3.5 h-3.5 text-slate-500" />
                    Workspace / Sheet Width
                  </span>
                </div>
                <div className="grid grid-cols-4 gap-1.5">
                  {(
                    [
                      ['narrow', '1280px'],
                      ['standard', '1600px (Std)'],
                      ['wide', '1880px'],
                      ['full', '100% Full'],
                    ] as Array<[WorkspaceWidthMode, string]>
                  ).map(([mode, label]) => (
                    <button
                      key={mode}
                      type="button"
                      onClick={() =>
                        onChangeDisplaySize({ ...displaySize, workspaceWidth: mode })
                      }
                      className={`px-2 py-1.5 text-[11px] font-semibold rounded border transition-colors whitespace-nowrap ${
                        displaySize.workspaceWidth === mode
                          ? 'bg-slate-900 text-white border-slate-900'
                          : 'bg-slate-50 text-slate-700 border-slate-200 hover:bg-slate-100'
                      }`}
                    >
                      {label}
                    </button>
                  ))}
                </div>
              </div>

              {/* Adjustable All Screen Elements & Tab Groups Size Customizer */}
              <div className="md:col-span-2 bg-white border border-slate-200 rounded-md p-3 space-y-3">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <div>
                    <span className="font-semibold text-slate-800 block">
                      All Screen Elements &amp; Tab Groups Customizer
                    </span>
                    <span className="text-[10.5px] text-slate-500">
                      Top Tabs, Sidebar, Sub-Tabs, Top Bar, KPI Cards, Queue Strips, Mode/Action Buttons, Optimizer Chips, Inputs/Cards aur Tables sabka size customize karein.
                    </span>
                  </div>
                  <div className="flex flex-wrap items-center gap-2">
                    <button
                      type="button"
                      onClick={() =>
                        onChangeDisplaySize({
                          ...displaySize,
                          tabOrder: [],
                          hiddenTabs: [],
                          ...SCREEN_ACTUAL_PRESET,
                          hideAllKbdBadges: false,
                          showKpiStrip: true,
                          showQueueStrips: true,
                          showOptimizerStrips: true,
                          showVariantFgTable: true,
                          headerCompact: false,
                        })
                      }
                      className="px-2 py-1 text-[10.5px] font-semibold bg-slate-100 border border-slate-300 rounded hover:bg-slate-200 text-slate-700"
                    >
                      Reset Screen &amp; Tabs Default
                    </button>
                  </div>
                </div>

                {/* Section Show/Hide & Clean View Checkboxes */}
                <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-1.5 bg-slate-50 border border-slate-200 rounded-md p-2.5 text-[11px]">
                  {(
                    [
                      ['headerCompact', 'Compact Top Bar'],
                      ['hideAllKbdBadges', 'Hide All Shortcut Badges (Alt+...)'],
                      ['showKpiStrip', 'Show 4 KPI Summary Cards'],
                      ['showQueueStrips', 'Show Carry-Forward & Gate Queues'],
                      ['showOptimizerStrips', 'Show Truck Optimizer & Merger Chips'],
                      ['showVariantFgTable', 'Show Live FG Variant Matrix Table'],
                    ] as Array<[keyof DisplaySizeSettings, string]>
                  ).map(([field, label]) => (
                    <label
                      key={field}
                      className="inline-flex items-center gap-1.5 text-slate-700 cursor-pointer select-none"
                    >
                      <input
                        type="checkbox"
                        checked={Boolean(displaySize[field])}
                        onChange={(e) =>
                          onChangeDisplaySize({ ...displaySize, [field]: e.target.checked })
                        }
                        className="rounded border-slate-300 text-indigo-700"
                      />
                      <span>{label}</span>
                    </label>
                  ))}
                </div>

                {/* All Groups Quick Sync */}
                <div className="bg-slate-50 border border-slate-200 rounded-md p-2.5 flex flex-wrap items-center justify-between gap-2">
                  <div>
                    <div className="text-[11px] font-bold text-slate-800">
                      All Screen Quick Sync (Ek Click me Sabhi 8 Groups)
                    </div>
                    <div className="text-[10px] text-slate-500 font-mono-num">
                      Tabs {displaySize.tabButtonFontPx}px · Btns {displaySize.uiBtnFontPx}px · Chips{' '}
                      {displaySize.chipFontPx}px · KPI {displaySize.kpiValueFontPx}px · Inputs{' '}
                      {displaySize.inputFontPx}px · Table {displaySize.tableFontPx}px
                    </div>
                  </div>
                  <div className="grid grid-cols-2 sm:grid-cols-4 gap-1.5">
                    <button
                      type="button"
                      onClick={() =>
                        onChangeDisplaySize({
                          ...displaySize,
                          ...SCREEN_LAPTOP_PRESET,
                        })
                      }
                      className="px-2.5 py-1 rounded border text-[11px] font-bold bg-[#ebf3ff] text-[#0057c2] border-[#0070f2]/40 hover:bg-[#dbeafe]"
                    >
                      Laptop Fit
                    </button>
                    <button
                      type="button"
                      onClick={() =>
                        onChangeDisplaySize({
                          ...displaySize,
                          ...SCREEN_COMPACT_PRESET,
                        })
                      }
                      className="px-2.5 py-1 rounded border text-[11px] font-semibold bg-white text-slate-700 border-slate-300 hover:bg-slate-100"
                    >
                      All Compact
                    </button>
                    <button
                      type="button"
                      onClick={() =>
                        onChangeDisplaySize({
                          ...displaySize,
                          ...SCREEN_ACTUAL_PRESET,
                        })
                      }
                      className="px-2.5 py-1 rounded border text-[11px] font-semibold bg-slate-900 text-white border-slate-900 hover:bg-slate-800"
                    >
                      All Actual (Std)
                    </button>
                    <button
                      type="button"
                      onClick={() =>
                        onChangeDisplaySize({
                          ...displaySize,
                          ...SCREEN_LARGE_PRESET,
                        })
                      }
                      className="px-2.5 py-1 rounded border text-[11px] font-semibold bg-white text-slate-700 border-slate-300 hover:bg-slate-100"
                    >
                      All Large
                    </button>
                  </div>
                </div>

                {/* 8-Card Grid of Independent Screen Element Controls */}
                <div className="grid grid-cols-1 md:grid-cols-2 gap-2.5">
                  {/* 1. Top Sheet Tabs */}
                  <div className="border border-slate-200 rounded-md p-2.5 space-y-2 bg-slate-50/50">
                    <div className="flex items-center justify-between">
                      <span className="text-[11px] font-bold text-slate-900">1. Top Sheet Tabs</span>
                      <span className="font-mono-num text-[10px] font-bold text-blue-700">
                        {displaySize.tabButtonFontPx}px · {displaySize.tabButtonPadX}px · H {displaySize.tabBarHeightPx}px
                      </span>
                    </div>
                    <div className="grid grid-cols-2 gap-1.5">
                      <div className="grid grid-cols-3 gap-1">
                        {(
                          [
                            ['scroll', '1-Row'],
                            ['wrap', 'Wrap'],
                            ['hidden', 'Hide'],
                          ] as Array<[TabBarLayoutMode, string]>
                        ).map(([mode, lbl]) => (
                          <button
                            key={mode}
                            type="button"
                            onClick={() =>
                              onChangeDisplaySize({ ...displaySize, tabBarLayout: mode })
                            }
                            className={`py-0.5 rounded border text-[10px] font-semibold ${
                              displaySize.tabBarLayout === mode
                                ? 'bg-blue-700 text-white border-blue-700'
                                : 'bg-white text-slate-700 border-slate-200 hover:bg-slate-100'
                            }`}
                          >
                            {lbl}
                          </button>
                        ))}
                      </div>
                      <div className="grid grid-cols-2 gap-1">
                        {(
                          [
                            ['pinned', 'Pinned'],
                            ['all', 'All Sheets'],
                          ] as Array<[TabBarScopeMode, string]>
                        ).map(([mode, lbl]) => (
                          <button
                            key={mode}
                            type="button"
                            onClick={() =>
                              onChangeDisplaySize({ ...displaySize, tabBarScope: mode })
                            }
                            className={`py-0.5 rounded border text-[10px] font-semibold ${
                              displaySize.tabBarScope === mode
                                ? 'bg-slate-900 text-white border-slate-900'
                                : 'bg-white text-slate-700 border-slate-200 hover:bg-slate-100'
                            }`}
                          >
                            {lbl}
                          </button>
                        ))}
                      </div>
                    </div>
                    <div className="grid grid-cols-3 gap-2">
                      <div>
                        <div className="flex justify-between text-[10px] text-slate-600">
                          <span>Font</span>
                          <span className="font-mono-num font-bold">{displaySize.tabButtonFontPx}px</span>
                        </div>
                        <input
                          type="range"
                          min={10}
                          max={16}
                          step={1}
                          value={displaySize.tabButtonFontPx}
                          onChange={(e) =>
                            onChangeDisplaySize({
                              ...displaySize,
                              tabButtonFontPx: Number(e.target.value),
                            })
                          }
                          className="w-full accent-blue-700"
                        />
                      </div>
                      <div>
                        <div className="flex justify-between text-[10px] text-slate-600">
                          <span>Width (Pad-X)</span>
                          <span className="font-mono-num font-bold">{displaySize.tabButtonPadX}px</span>
                        </div>
                        <input
                          type="range"
                          min={4}
                          max={22}
                          step={1}
                          value={displaySize.tabButtonPadX}
                          onChange={(e) =>
                            onChangeDisplaySize({
                              ...displaySize,
                              tabButtonPadX: Number(e.target.value),
                            })
                          }
                          className="w-full accent-blue-700"
                        />
                      </div>
                      <div>
                        <div className="flex justify-between text-[10px] text-slate-600">
                          <span>Bar Height</span>
                          <span className="font-mono-num font-bold">{displaySize.tabBarHeightPx}px</span>
                        </div>
                        <input
                          type="range"
                          min={28}
                          max={64}
                          step={2}
                          value={displaySize.tabBarHeightPx}
                          onChange={(e) => {
                            const nextH = Number(e.target.value);
                            onChangeDisplaySize({
                              ...displaySize,
                              tabBarHeightPx: nextH,
                              tabBarSize: nextH <= 32 ? 'compact' : nextH >= 44 ? 'large' : 'normal',
                            });
                          }}
                          className="w-full accent-blue-700"
                        />
                      </div>
                    </div>
                  </div>

                  {/* 2. Left Sidebar Tabs */}
                  <div className="border border-slate-200 rounded-md p-2.5 space-y-2 bg-slate-50/50">
                    <div className="flex items-center justify-between">
                      <span className="text-[11px] font-bold text-slate-900">2. Left Sidebar Tabs</span>
                      <span className="font-mono-num text-[10px] font-bold text-indigo-700">
                        {displaySize.sidebarTabFontPx}px · X {displaySize.sidebarTabPadX} · Y {displaySize.sidebarTabPadY}
                      </span>
                    </div>
                    <div className="grid grid-cols-3 gap-2 pt-1">
                      <div>
                        <div className="flex justify-between text-[10px] text-slate-600">
                          <span>Font</span>
                          <span className="font-mono-num font-bold">{displaySize.sidebarTabFontPx}px</span>
                        </div>
                        <input
                          type="range"
                          min={10}
                          max={16}
                          step={1}
                          value={displaySize.sidebarTabFontPx}
                          onChange={(e) =>
                            onChangeDisplaySize({
                              ...displaySize,
                              sidebarTabFontPx: Number(e.target.value),
                            })
                          }
                          className="w-full accent-indigo-700"
                        />
                      </div>
                      <div>
                        <div className="flex justify-between text-[10px] text-slate-600">
                          <span>Pad-X</span>
                          <span className="font-mono-num font-bold">{displaySize.sidebarTabPadX}px</span>
                        </div>
                        <input
                          type="range"
                          min={6}
                          max={18}
                          step={1}
                          value={displaySize.sidebarTabPadX}
                          onChange={(e) =>
                            onChangeDisplaySize({
                              ...displaySize,
                              sidebarTabPadX: Number(e.target.value),
                            })
                          }
                          className="w-full accent-indigo-700"
                        />
                      </div>
                      <div>
                        <div className="flex justify-between text-[10px] text-slate-600">
                          <span>Height (Pad-Y)</span>
                          <span className="font-mono-num font-bold">{displaySize.sidebarTabPadY}px</span>
                        </div>
                        <input
                          type="range"
                          min={3}
                          max={14}
                          step={1}
                          value={displaySize.sidebarTabPadY}
                          onChange={(e) =>
                            onChangeDisplaySize({
                              ...displaySize,
                              sidebarTabPadY: Number(e.target.value),
                            })
                          }
                          className="w-full accent-indigo-700"
                        />
                      </div>
                    </div>
                  </div>

                  {/* 3. Inner Module Sub-Tabs */}
                  <div className="border border-slate-200 rounded-md p-2.5 space-y-2 bg-slate-50/50">
                    <div className="flex items-center justify-between">
                      <span className="text-[11px] font-bold text-slate-900">3. Inner Module Sub-Tabs</span>
                      <span className="font-mono-num text-[10px] font-bold text-emerald-700">
                        {displaySize.subTabFontPx}px · X {displaySize.subTabPadX} · Y {displaySize.subTabPadY}
                      </span>
                    </div>
                    <div className="grid grid-cols-3 gap-2">
                      <div>
                        <div className="flex justify-between text-[10px] text-slate-600">
                          <span>Font</span>
                          <span className="font-mono-num font-bold">{displaySize.subTabFontPx}px</span>
                        </div>
                        <input
                          type="range"
                          min={10}
                          max={16}
                          step={1}
                          value={displaySize.subTabFontPx}
                          onChange={(e) =>
                            onChangeDisplaySize({
                              ...displaySize,
                              subTabFontPx: Number(e.target.value),
                            })
                          }
                          className="w-full accent-emerald-700"
                        />
                      </div>
                      <div>
                        <div className="flex justify-between text-[10px] text-slate-600">
                          <span>Width (Pad-X)</span>
                          <span className="font-mono-num font-bold">{displaySize.subTabPadX}px</span>
                        </div>
                        <input
                          type="range"
                          min={6}
                          max={24}
                          step={1}
                          value={displaySize.subTabPadX}
                          onChange={(e) =>
                            onChangeDisplaySize({
                              ...displaySize,
                              subTabPadX: Number(e.target.value),
                            })
                          }
                          className="w-full accent-emerald-700"
                        />
                      </div>
                      <div>
                        <div className="flex justify-between text-[10px] text-slate-600">
                          <span>Height (Pad-Y)</span>
                          <span className="font-mono-num font-bold">{displaySize.subTabPadY}px</span>
                        </div>
                        <input
                          type="range"
                          min={3}
                          max={14}
                          step={1}
                          value={displaySize.subTabPadY}
                          onChange={(e) =>
                            onChangeDisplaySize({
                              ...displaySize,
                              subTabPadY: Number(e.target.value),
                            })
                          }
                          className="w-full accent-emerald-700"
                        />
                      </div>
                    </div>
                  </div>

                  {/* 4. Top Action Bar Buttons */}
                  <div className="border border-slate-200 rounded-md p-2.5 space-y-2 bg-slate-50/50">
                    <div className="flex items-center justify-between">
                      <span className="text-[11px] font-bold text-slate-900">4. Top Action Bar Buttons</span>
                      <span className="font-mono-num text-[10px] font-bold text-amber-700">
                        {displaySize.actionBtnFontPx}px · X {displaySize.actionBtnPadX} · Y {displaySize.actionBtnPadY}
                      </span>
                    </div>
                    <div className="grid grid-cols-3 gap-2">
                      <div>
                        <div className="flex justify-between text-[10px] text-slate-600">
                          <span>Font</span>
                          <span className="font-mono-num font-bold">{displaySize.actionBtnFontPx}px</span>
                        </div>
                        <input
                          type="range"
                          min={10}
                          max={15}
                          step={1}
                          value={displaySize.actionBtnFontPx}
                          onChange={(e) =>
                            onChangeDisplaySize({
                              ...displaySize,
                              actionBtnFontPx: Number(e.target.value),
                            })
                          }
                          className="w-full accent-amber-700"
                        />
                      </div>
                      <div>
                        <div className="flex justify-between text-[10px] text-slate-600">
                          <span>Width (Pad-X)</span>
                          <span className="font-mono-num font-bold">{displaySize.actionBtnPadX}px</span>
                        </div>
                        <input
                          type="range"
                          min={4}
                          max={18}
                          step={1}
                          value={displaySize.actionBtnPadX}
                          onChange={(e) =>
                            onChangeDisplaySize({
                              ...displaySize,
                              actionBtnPadX: Number(e.target.value),
                            })
                          }
                          className="w-full accent-amber-700"
                        />
                      </div>
                      <div>
                        <div className="flex justify-between text-[10px] text-slate-600">
                          <span>Height (Pad-Y)</span>
                          <span className="font-mono-num font-bold">{displaySize.actionBtnPadY}px</span>
                        </div>
                        <input
                          type="range"
                          min={2}
                          max={10}
                          step={1}
                          value={displaySize.actionBtnPadY}
                          onChange={(e) =>
                            onChangeDisplaySize({
                              ...displaySize,
                              actionBtnPadY: Number(e.target.value),
                            })
                          }
                          className="w-full accent-amber-700"
                        />
                      </div>
                    </div>
                  </div>

                  {/* 5. KPI Summary Cards */}
                  <div className="border border-slate-200 rounded-md p-2.5 space-y-2 bg-slate-50/50">
                    <div className="flex items-center justify-between">
                      <span className="text-[11px] font-bold text-slate-900">5. Top 4 KPI Summary Cards</span>
                      <span className="font-mono-num text-[10px] font-bold text-sky-700">
                        Lbl {displaySize.kpiLabelFontPx}px · Val {displaySize.kpiValueFontPx}px · Pad {displaySize.kpiCardPadPx}px
                      </span>
                    </div>
                    <div className="grid grid-cols-3 gap-2">
                      <div>
                        <div className="flex justify-between text-[10px] text-slate-600">
                          <span>Label</span>
                          <span className="font-mono-num font-bold">{displaySize.kpiLabelFontPx}px</span>
                        </div>
                        <input
                          type="range"
                          min={9}
                          max={15}
                          step={1}
                          value={displaySize.kpiLabelFontPx}
                          onChange={(e) =>
                            onChangeDisplaySize({ ...displaySize, kpiLabelFontPx: Number(e.target.value) })
                          }
                          className="w-full accent-sky-700"
                        />
                      </div>
                      <div>
                        <div className="flex justify-between text-[10px] text-slate-600">
                          <span>Number</span>
                          <span className="font-mono-num font-bold">{displaySize.kpiValueFontPx}px</span>
                        </div>
                        <input
                          type="range"
                          min={14}
                          max={34}
                          step={1}
                          value={displaySize.kpiValueFontPx}
                          onChange={(e) =>
                            onChangeDisplaySize({ ...displaySize, kpiValueFontPx: Number(e.target.value) })
                          }
                          className="w-full accent-sky-700"
                        />
                      </div>
                      <div>
                        <div className="flex justify-between text-[10px] text-slate-600">
                          <span>Card Pad</span>
                          <span className="font-mono-num font-bold">{displaySize.kpiCardPadPx}px</span>
                        </div>
                        <input
                          type="range"
                          min={6}
                          max={24}
                          step={1}
                          value={displaySize.kpiCardPadPx}
                          onChange={(e) =>
                            onChangeDisplaySize({ ...displaySize, kpiCardPadPx: Number(e.target.value) })
                          }
                          className="w-full accent-sky-700"
                        />
                      </div>
                    </div>
                  </div>

                  {/* 6. Workspace Action & Mode Buttons */}
                  <div className="border border-slate-200 rounded-md p-2.5 space-y-2 bg-slate-50/50">
                    <div className="flex items-center justify-between">
                      <span className="text-[11px] font-bold text-slate-900">6. Workspace &amp; Mode Buttons</span>
                      <span className="font-mono-num text-[10px] font-bold text-blue-700">
                        {displaySize.uiBtnFontPx}px · X {displaySize.uiBtnPadX} · Y {displaySize.uiBtnPadY}
                      </span>
                    </div>
                    <div className="grid grid-cols-3 gap-2">
                      <div>
                        <div className="flex justify-between text-[10px] text-slate-600">
                          <span>Font</span>
                          <span className="font-mono-num font-bold">{displaySize.uiBtnFontPx}px</span>
                        </div>
                        <input
                          type="range"
                          min={10}
                          max={16}
                          step={1}
                          value={displaySize.uiBtnFontPx}
                          onChange={(e) =>
                            onChangeDisplaySize({ ...displaySize, uiBtnFontPx: Number(e.target.value) })
                          }
                          className="w-full accent-blue-700"
                        />
                      </div>
                      <div>
                        <div className="flex justify-between text-[10px] text-slate-600">
                          <span>Width (Pad-X)</span>
                          <span className="font-mono-num font-bold">{displaySize.uiBtnPadX}px</span>
                        </div>
                        <input
                          type="range"
                          min={4}
                          max={20}
                          step={1}
                          value={displaySize.uiBtnPadX}
                          onChange={(e) =>
                            onChangeDisplaySize({ ...displaySize, uiBtnPadX: Number(e.target.value) })
                          }
                          className="w-full accent-blue-700"
                        />
                      </div>
                      <div>
                        <div className="flex justify-between text-[10px] text-slate-600">
                          <span>Height (Y)</span>
                          <span className="font-mono-num font-bold">{displaySize.uiBtnPadY}px</span>
                        </div>
                        <input
                          type="range"
                          min={2}
                          max={12}
                          step={1}
                          value={displaySize.uiBtnPadY}
                          onChange={(e) =>
                            onChangeDisplaySize({ ...displaySize, uiBtnPadY: Number(e.target.value) })
                          }
                          className="w-full accent-blue-700"
                        />
                      </div>
                    </div>
                  </div>

                  {/* 7. Queue Pills & Optimizer Chips */}
                  <div className="border border-slate-200 rounded-md p-2.5 space-y-2 bg-slate-50/50">
                    <div className="flex items-center justify-between">
                      <span className="text-[11px] font-bold text-slate-900">7. Queue Pills &amp; Optimizer Chips</span>
                      <span className="font-mono-num text-[10px] font-bold text-teal-700">
                        {displaySize.chipFontPx}px · X {displaySize.chipPadX} · Y {displaySize.chipPadY}
                      </span>
                    </div>
                    <div className="grid grid-cols-3 gap-2">
                      <div>
                        <div className="flex justify-between text-[10px] text-slate-600">
                          <span>Font</span>
                          <span className="font-mono-num font-bold">{displaySize.chipFontPx}px</span>
                        </div>
                        <input
                          type="range"
                          min={9}
                          max={15}
                          step={1}
                          value={displaySize.chipFontPx}
                          onChange={(e) =>
                            onChangeDisplaySize({ ...displaySize, chipFontPx: Number(e.target.value) })
                          }
                          className="w-full accent-teal-700"
                        />
                      </div>
                      <div>
                        <div className="flex justify-between text-[10px] text-slate-600">
                          <span>Width (Pad-X)</span>
                          <span className="font-mono-num font-bold">{displaySize.chipPadX}px</span>
                        </div>
                        <input
                          type="range"
                          min={4}
                          max={16}
                          step={1}
                          value={displaySize.chipPadX}
                          onChange={(e) =>
                            onChangeDisplaySize({ ...displaySize, chipPadX: Number(e.target.value) })
                          }
                          className="w-full accent-teal-700"
                        />
                      </div>
                      <div>
                        <div className="flex justify-between text-[10px] text-slate-600">
                          <span>Height (Y)</span>
                          <span className="font-mono-num font-bold">{displaySize.chipPadY}px</span>
                        </div>
                        <input
                          type="range"
                          min={1}
                          max={10}
                          step={1}
                          value={displaySize.chipPadY}
                          onChange={(e) =>
                            onChangeDisplaySize({ ...displaySize, chipPadY: Number(e.target.value) })
                          }
                          className="w-full accent-teal-700"
                        />
                      </div>
                    </div>
                  </div>

                  {/* 8. Inputs, Cards & Data Tables */}
                  <div className="border border-slate-200 rounded-md p-2.5 space-y-2 bg-slate-50/50">
                    <div className="flex items-center justify-between">
                      <span className="text-[11px] font-bold text-slate-900">8. Form Inputs, Cards &amp; Tables</span>
                      <span className="font-mono-num text-[10px] font-bold text-violet-700">
                        In {displaySize.inputFontPx}px · Card {displaySize.cardPadPx}px · Tbl {displaySize.tableFontPx}px
                      </span>
                    </div>
                    <div className="grid grid-cols-3 sm:grid-cols-5 gap-2">
                      <div>
                        <div className="flex justify-between text-[10px] text-slate-600">
                          <span>In Font</span>
                          <span className="font-mono-num font-bold">{displaySize.inputFontPx}</span>
                        </div>
                        <input
                          type="range"
                          min={11}
                          max={17}
                          step={1}
                          value={displaySize.inputFontPx}
                          onChange={(e) =>
                            onChangeDisplaySize({ ...displaySize, inputFontPx: Number(e.target.value) })
                          }
                          className="w-full accent-violet-700"
                        />
                      </div>
                      <div>
                        <div className="flex justify-between text-[10px] text-slate-600">
                          <span>In H</span>
                          <span className="font-mono-num font-bold">{displaySize.inputPadY}</span>
                        </div>
                        <input
                          type="range"
                          min={4}
                          max={14}
                          step={1}
                          value={displaySize.inputPadY}
                          onChange={(e) =>
                            onChangeDisplaySize({ ...displaySize, inputPadY: Number(e.target.value) })
                          }
                          className="w-full accent-violet-700"
                        />
                      </div>
                      <div>
                        <div className="flex justify-between text-[10px] text-slate-600">
                          <span>Card</span>
                          <span className="font-mono-num font-bold">{displaySize.cardPadPx}</span>
                        </div>
                        <input
                          type="range"
                          min={8}
                          max={32}
                          step={2}
                          value={displaySize.cardPadPx}
                          onChange={(e) =>
                            onChangeDisplaySize({ ...displaySize, cardPadPx: Number(e.target.value) })
                          }
                          className="w-full accent-violet-700"
                        />
                      </div>
                      <div>
                        <div className="flex justify-between text-[10px] text-slate-600">
                          <span>Tbl Font</span>
                          <span className="font-mono-num font-bold">{displaySize.tableFontPx}</span>
                        </div>
                        <input
                          type="range"
                          min={9}
                          max={16}
                          step={1}
                          value={displaySize.tableFontPx}
                          onChange={(e) =>
                            onChangeDisplaySize({ ...displaySize, tableFontPx: Number(e.target.value) })
                          }
                          className="w-full accent-slate-800"
                        />
                      </div>
                      <div>
                        <div className="flex justify-between text-[10px] text-slate-600">
                          <span>Tbl Row</span>
                          <span className="font-mono-num font-bold">{displaySize.tableCellPadY}</span>
                        </div>
                        <input
                          type="range"
                          min={2}
                          max={12}
                          step={1}
                          value={displaySize.tableCellPadY}
                          onChange={(e) =>
                            onChangeDisplaySize({ ...displaySize, tableCellPadY: Number(e.target.value) })
                          }
                          className="w-full accent-slate-800"
                        />
                      </div>
                    </div>
                  </div>
                </div>

                {orderedNavTabs.length > 0 && (
                  <div className="pt-2 border-t border-slate-100 space-y-1.5">
                    <div className="flex items-center justify-between gap-2">
                      <span className="text-[11px] font-semibold text-slate-700">
                        All Workbook Tabs Order &amp; Show/Hide ({orderedNavTabs.length - hiddenSet.size}/{orderedNavTabs.length} visible)
                      </span>
                    </div>
                    <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-1.5 max-h-44 overflow-y-auto p-1 bg-slate-50 border border-slate-200 rounded">
                      {orderedNavTabs.map((t, i) => {
                        const isHidden = hiddenSet.has(t.id);
                        return (
                          <div
                            key={t.id}
                            className={`flex items-center justify-between gap-1 px-2 py-1 rounded border text-[11px] ${
                              isHidden
                                ? 'bg-slate-100 text-slate-400 border-slate-200'
                                : 'bg-white text-slate-800 border-slate-200'
                            }`}
                          >
                            <label className="flex items-center gap-1.5 min-w-0 cursor-pointer">
                              <input
                                type="checkbox"
                                checked={!isHidden}
                                disabled={t.id === 'quick_input'}
                                onChange={() => toggleTabHidden(t.id)}
                                className="rounded border-slate-300 text-blue-600"
                              />
                              <span className="truncate font-medium">{t.label}</span>
                            </label>
                            <div className="flex items-center gap-0.5 shrink-0">
                              <button
                                type="button"
                                disabled={i === 0}
                                onClick={() => moveTab(t.id, -1)}
                                title="Move Earlier"
                                className="px-1 py-0.2 border border-slate-200 rounded hover:bg-slate-100 disabled:opacity-30 font-mono-num"
                              >
                                ←
                              </button>
                              <button
                                type="button"
                                disabled={i === orderedNavTabs.length - 1}
                                onClick={() => moveTab(t.id, 1)}
                                title="Move Later"
                                className="px-1 py-0.2 border border-slate-200 rounded hover:bg-slate-100 disabled:opacity-30 font-mono-num"
                              >
                                →
                              </button>
                            </div>
                          </div>
                        );
                      })}
                    </div>
                  </div>
                )}

                <p className="text-[10px] text-slate-500">
                  Tip: Top Tab Bar, Left Sidebar aur sabhi inner sub-tabs (FG Pipeline, Route Planner, Master Sheet, Dispatch Register, Reconciler) sab is tab setting se resize aur adjust hote hain.
                </p>
              </div>
            </div>
          </div>

          {/* Active vs Default Summary Bar */}
          <div className="bg-slate-50 border border-slate-200 rounded-md px-4 py-3 flex flex-wrap items-center justify-between gap-3">
            <div className="text-xs space-y-0.5">
              <div className="text-slate-700">
                Active Theme: <strong className="text-slate-900">{activeDef.name}</strong>
              </div>
              <div className="text-slate-500">
                Startup Default: <strong className="text-slate-800">{defaultDef.name}</strong>
              </div>
            </div>

            <div className="flex flex-wrap items-center gap-2">
              {activeThemeId !== defaultThemeId ? (
                <>
                  <button
                    type="button"
                    onClick={() => onSelectTheme(defaultThemeId)}
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-100 rounded-md transition-colors whitespace-nowrap"
                  >
                    <RotateCcw className="w-3.5 h-3.5" />
                    Restore Default ({defaultDef.name})
                  </button>
                  <button
                    type="button"
                    onClick={() => onSetDefaultTheme(activeThemeId)}
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md transition-colors whitespace-nowrap"
                  >
                    <Star className="w-3.5 h-3.5" />
                    Set &ldquo;{activeDef.name}&rdquo; as Default
                  </button>
                </>
              ) : (
                <span className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-emerald-700 bg-emerald-50 border border-emerald-200 rounded-md whitespace-nowrap">
                  <Check className="w-3.5 h-3.5" />
                  Current Theme Is Default
                </span>
              )}

              {defaultThemeId !== 'classic_slate' && (
                <button
                  type="button"
                  onClick={() => {
                    onSelectTheme('classic_slate');
                    onSetDefaultTheme('classic_slate');
                  }}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-100 rounded-md transition-colors whitespace-nowrap"
                >
                  <RotateCcw className="w-3.5 h-3.5" />
                  Reset Classic Default
                </button>
              )}
            </div>
          </div>

          {/* Theme Cards Grid */}
          <div>
            <div className="text-xs font-semibold uppercase tracking-wide text-slate-600 mb-2.5">
              Choose Software Interface Theme
            </div>
            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-3">
              {APP_THEMES.map((theme: AppThemeDefinition) => {
                const isActive = theme.id === activeThemeId;
                const isDefault = theme.id === defaultThemeId;
                return (
                  <div
                    key={theme.id}
                    className={`border rounded-lg p-3 flex flex-col justify-between gap-2.5 transition-all cursor-pointer ${
                      isActive
                        ? 'border-blue-600 ring-2 ring-blue-600/25 bg-blue-50/30'
                        : 'border-slate-200 hover:border-slate-300 bg-white'
                    }`}
                    onClick={() => onSelectTheme(theme.id)}
                  >
                    <div>
                      {/* Mini App Preview Thumbnail */}
                      <div
                        className="h-16 rounded border border-black/10 overflow-hidden flex mb-2.5"
                        style={{ backgroundColor: theme.swatches.canvas }}
                      >
                        <div
                          className="w-8 h-full flex flex-col gap-1 p-1.5"
                          style={{ backgroundColor: theme.swatches.sidebar }}
                        >
                          <div className="h-1.5 rounded-xs bg-white/40 w-full" />
                          <div
                            className="h-1.5 rounded-xs w-full"
                            style={{ backgroundColor: theme.swatches.accent }}
                          />
                          <div className="h-1 rounded-xs bg-white/25 w-4/5" />
                          <div className="h-1 rounded-xs bg-white/20 w-3/5" />
                        </div>
                        <div className="flex-1 flex flex-col">
                          <div
                            className="h-4 border-b border-black/10 px-2 flex items-center justify-end"
                            style={{ backgroundColor: theme.swatches.surface }}
                          >
                            <div
                              className="w-5 h-1.5 rounded-xs"
                              style={{ backgroundColor: theme.swatches.accent }}
                            />
                          </div>
                          <div className="flex-1 p-1.5 flex flex-col gap-1">
                            <div
                              className="h-3 rounded-xs border border-black/10 w-full"
                              style={{ backgroundColor: theme.swatches.surface }}
                            />
                            <div className="flex gap-1 flex-1">
                              <div
                                className="flex-1 rounded-xs border border-black/10"
                                style={{ backgroundColor: theme.swatches.surface }}
                              />
                              <div
                                className="w-6 rounded-xs border border-black/10"
                                style={{ backgroundColor: theme.swatches.surface }}
                              />
                            </div>
                          </div>
                        </div>
                      </div>

                      <div className="flex items-start justify-between gap-2">
                        <div>
                          <div className="text-xs font-semibold text-slate-900">
                            {theme.name}
                          </div>
                          <div className="text-[11px] text-slate-500">{theme.softwareStyle}</div>
                        </div>
                        {isActive && <Check className="w-4 h-4 text-blue-700 shrink-0 mt-0.5" />}
                      </div>

                      <p className="text-[11px] text-slate-600 mt-1.5 leading-snug">
                        {theme.description}
                      </p>
                    </div>

                    <div className="pt-2 border-t border-slate-200/80 flex items-center justify-between gap-2 text-[11px]">
                      <span className="font-medium text-slate-500">
                        {isDefault ? (
                          <span className="text-emerald-700 font-semibold">★ Default</span>
                        ) : isActive ? (
                          <span className="text-blue-700 font-semibold">Active</span>
                        ) : theme.isDark ? (
                          'Dark Mode'
                        ) : (
                          'Light ERP'
                        )}
                      </span>

                      {!isDefault && (
                        <button
                          type="button"
                          onClick={(e) => {
                            e.stopPropagation();
                            onSelectTheme(theme.id);
                            onSetDefaultTheme(theme.id);
                          }}
                          className="font-semibold text-blue-700 hover:underline whitespace-nowrap"
                        >
                          Make Default
                        </button>
                      )}
                    </div>
                  </div>
                );
              })}
            </div>
          </div>

          {/* Auto Day/Night Theme Scheduler */}
          {themeSchedule && onChangeThemeSchedule && (
            <div className="border-t border-slate-200 pt-4 space-y-3">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div>
                  <div className="text-xs font-semibold text-slate-900 flex items-center gap-1.5">
                    <Clock className="w-3.5 h-3.5 text-amber-600" />
                    Auto Day / Night Theme Scheduler
                  </div>
                  <p className="text-[11px] text-slate-500 mt-0.5">
                    Subah light ERP aur shaam/raat ko dark console theme automatically switch karein.
                  </p>
                </div>
                <label className="inline-flex items-center gap-2 cursor-pointer px-3 py-1.5 rounded-md border border-slate-300 bg-slate-50 text-xs font-semibold text-slate-800">
                  <input
                    type="checkbox"
                    checked={themeSchedule.enabled}
                    onChange={(e) =>
                      onChangeThemeSchedule({
                        ...themeSchedule,
                        enabled: e.target.checked,
                      })
                    }
                    className="rounded border-slate-300 text-blue-700"
                  />
                  <span>{themeSchedule.enabled ? 'Auto Switch ON' : 'Manual Theme'}</span>
                </label>
              </div>

              {themeSchedule.enabled && (
                <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-2.5 bg-slate-50 border border-slate-200 rounded-md p-3 text-xs">
                  <label className="space-y-1">
                    <span className="flex items-center gap-1 text-[11px] font-semibold text-slate-700">
                      <Sun className="w-3 h-3 text-amber-600" />
                      Day Theme
                    </span>
                    <select
                      value={themeSchedule.dayThemeId}
                      onChange={(e) =>
                        onChangeThemeSchedule({
                          ...themeSchedule,
                          dayThemeId: e.target.value as AppThemeId,
                        })
                      }
                      className="w-full px-2 py-1.5 text-xs border border-slate-300 rounded bg-white"
                    >
                      {APP_THEMES.map((t) => (
                        <option key={t.id} value={t.id}>
                          {t.name}
                        </option>
                      ))}
                    </select>
                  </label>
                  <label className="space-y-1">
                    <span className="text-[11px] font-semibold text-slate-700 block">
                      Day Start Time
                    </span>
                    <select
                      value={themeSchedule.dayStartHour}
                      onChange={(e) =>
                        onChangeThemeSchedule({
                          ...themeSchedule,
                          dayStartHour: Number(e.target.value),
                        })
                      }
                      className="w-full px-2 py-1.5 text-xs font-mono-num border border-slate-300 rounded bg-white"
                    >
                      {Array.from({ length: 24 }, (_, h) => (
                        <option key={h} value={h}>
                          {String(h).padStart(2, '0')}:00
                        </option>
                      ))}
                    </select>
                  </label>
                  <label className="space-y-1">
                    <span className="flex items-center gap-1 text-[11px] font-semibold text-slate-700">
                      <Moon className="w-3 h-3 text-indigo-600" />
                      Night Theme
                    </span>
                    <select
                      value={themeSchedule.nightThemeId}
                      onChange={(e) =>
                        onChangeThemeSchedule({
                          ...themeSchedule,
                          nightThemeId: e.target.value as AppThemeId,
                        })
                      }
                      className="w-full px-2 py-1.5 text-xs border border-slate-300 rounded bg-white"
                    >
                      {APP_THEMES.map((t) => (
                        <option key={t.id} value={t.id}>
                          {t.name}
                        </option>
                      ))}
                    </select>
                  </label>
                  <label className="space-y-1">
                    <span className="text-[11px] font-semibold text-slate-700 block">
                      Night Start Time
                    </span>
                    <select
                      value={themeSchedule.nightStartHour}
                      onChange={(e) =>
                        onChangeThemeSchedule({
                          ...themeSchedule,
                          nightStartHour: Number(e.target.value),
                        })
                      }
                      className="w-full px-2 py-1.5 text-xs font-mono-num border border-slate-300 rounded bg-white"
                    >
                      {Array.from({ length: 24 }, (_, h) => (
                        <option key={h} value={h}>
                          {String(h).padStart(2, '0')}:00
                        </option>
                      ))}
                    </select>
                  </label>
                </div>
              )}
            </div>
          )}

          {/* Table Row Density Option */}
          <div className="border-t border-slate-200 pt-4 flex flex-wrap items-center justify-between gap-3">
            <div>
              <div className="text-xs font-semibold text-slate-900 flex items-center gap-1.5">
                <Monitor className="w-3.5 h-3.5 text-slate-500" />
                Table Row Density
              </div>
              <p className="text-[11px] text-slate-500 mt-0.5">
                Compact ERP mode fits more rows on screen with tighter padding for fast scanning.
              </p>
            </div>

            <div className="flex items-center gap-1 p-1 bg-slate-100 rounded-md">
              {(
                [
                  ['comfortable', 'Comfortable'],
                  ['compact', 'Compact ERP'],
                ] as const
              ).map(([mode, label]) => (
                <button
                  key={mode}
                  type="button"
                  onClick={() => onChangeDensity(mode)}
                  className={`px-3 py-1.5 text-xs font-medium rounded transition-colors whitespace-nowrap ${
                    tableDensity === mode
                      ? 'bg-white text-slate-900 shadow-xs'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  {label}
                </button>
              ))}
            </div>
          </div>
        </div>

        <div className="px-5 py-3 border-t border-slate-200 bg-slate-50 flex flex-wrap items-center justify-between gap-2 shrink-0">
          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={onResetActualSize}
              disabled={isActualNative}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-slate-700 bg-white border border-slate-300 hover:bg-slate-100 rounded-md disabled:opacity-45"
            >
              <RotateCcw className="w-3.5 h-3.5" />
              Reset Actual Size (100%)
            </button>
            <button
              type="button"
              onClick={onApplyDefaultDisplaySize}
              disabled={isSavedDefaultMatch}
              title="Revert changes back to previously saved default"
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-slate-700 bg-white border border-slate-300 hover:bg-slate-100 rounded-md disabled:opacity-45"
            >
              Restore Default
            </button>
          </div>
          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={() => {
                onChangeDisplaySize(displaySize);
                onSaveDefaultDisplaySize(displaySize);
                onClose();
              }}
              className="inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-semibold text-blue-900 bg-blue-50 border border-blue-300 hover:bg-blue-100 rounded-md transition-colors"
            >
              <Star className="w-3.5 h-3.5 text-blue-700" />
              Save Default &amp; Apply
            </button>
            <button
              type="button"
              onClick={() => {
                onChangeDisplaySize(displaySize);
                onClose();
              }}
              className="inline-flex items-center gap-1.5 px-4 py-1.5 text-xs font-semibold text-white bg-emerald-700 hover:bg-emerald-800 rounded-md transition-colors"
            >
              <Check className="w-3.5 h-3.5" />
              Apply &amp; Close
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};

