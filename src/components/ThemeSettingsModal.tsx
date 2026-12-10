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
  SubWindowSizeMode,
  TableDensityMode,
  ThemeScheduleSettings,
  WorkspaceWidthMode,
} from '../utils/appThemes';

interface ThemeSettingsModalProps {
  activeThemeId: AppThemeId;
  defaultThemeId: AppThemeId;
  tableDensity: TableDensityMode;
  displaySize: DisplaySizeSettings;
  defaultDisplaySize: DisplaySizeSettings;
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
    displaySize.uiScalePct === ACTUAL_NATIVE_DISPLAY_SIZE.uiScalePct &&
    displaySize.sidebarWidthPx === ACTUAL_NATIVE_DISPLAY_SIZE.sidebarWidthPx &&
    displaySize.sidebarCollapsed === ACTUAL_NATIVE_DISPLAY_SIZE.sidebarCollapsed &&
    displaySize.subWindowSize === ACTUAL_NATIVE_DISPLAY_SIZE.subWindowSize &&
    displaySize.workspaceWidth === ACTUAL_NATIVE_DISPLAY_SIZE.workspaceWidth &&
    tableDensity === 'comfortable';

  const isSavedDefaultMatch =
    displaySize.uiScalePct === defaultDisplaySize.uiScalePct &&
    displaySize.sidebarWidthPx === defaultDisplaySize.sidebarWidthPx &&
    displaySize.sidebarCollapsed === defaultDisplaySize.sidebarCollapsed &&
    displaySize.subWindowSize === defaultDisplaySize.subWindowSize &&
    displaySize.workspaceWidth === defaultDisplaySize.workspaceWidth;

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
                  · Modals <strong className="uppercase">{displaySize.subWindowSize}</strong> · Page{' '}
                  <strong className="uppercase">{displaySize.workspaceWidth}</strong>
                </p>
              </div>
              <div className="flex flex-wrap items-center gap-1.5">
                {!isSavedDefaultMatch && (
                  <button
                    type="button"
                    onClick={onApplyDefaultDisplaySize}
                    className="inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md whitespace-nowrap"
                  >
                    <RotateCcw className="w-3.5 h-3.5" />
                    Apply Default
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
                    Apply Default ({defaultDef.name})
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
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-blue-800 bg-blue-50 border border-blue-200 hover:bg-blue-100 rounded-md disabled:opacity-45"
            >
              Apply Default
            </button>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="px-4 py-1.5 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md transition-colors"
          >
            Done
          </button>
        </div>
      </div>
    </div>
  );
};

