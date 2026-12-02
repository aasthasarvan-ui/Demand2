import React from 'react';
import { Check, Monitor, Palette, RotateCcw, Star, X } from 'lucide-react';
import {
  APP_THEMES,
  AppThemeDefinition,
  AppThemeId,
  TableDensityMode,
} from '../utils/appThemes';

interface ThemeSettingsModalProps {
  activeThemeId: AppThemeId;
  defaultThemeId: AppThemeId;
  tableDensity: TableDensityMode;
  onSelectTheme: (themeId: AppThemeId) => void;
  onSetDefaultTheme: (themeId: AppThemeId) => void;
  onChangeDensity: (density: TableDensityMode) => void;
  onClose: () => void;
}

export const ThemeSettingsModal: React.FC<ThemeSettingsModalProps> = ({
  activeThemeId,
  defaultThemeId,
  tableDensity,
  onSelectTheme,
  onSetDefaultTheme,
  onChangeDensity,
  onClose,
}) => {
  const activeDef = APP_THEMES.find((t) => t.id === activeThemeId) || APP_THEMES[0];
  const defaultDef = APP_THEMES.find((t) => t.id === defaultThemeId) || APP_THEMES[0];

  return (
    <div
      className="no-print fixed inset-0 z-50 bg-slate-900/55 flex items-center justify-center p-4"
      onClick={onClose}
    >
      <div
        className="bg-white border border-slate-200 rounded-lg shadow-xl max-w-3xl w-full max-h-[90vh] flex flex-col overflow-hidden"
        onClick={(e) => e.stopPropagation()}
      >
        <div className="px-5 py-4 border-b border-slate-200 flex items-center justify-between gap-4">
          <div className="min-w-0">
            <h2 className="text-base font-semibold text-slate-900 flex items-center gap-2">
              <Palette className="w-4 h-4 text-blue-700" />
              Software Themes &amp; Display Settings
            </h2>
            <p className="text-xs text-slate-500 mt-0.5">
              Original Classic Slate stays available anytime. Pick any ERP/software look and save your startup default.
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

        <div className="p-5 overflow-y-auto space-y-5">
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

        <div className="px-5 py-3 border-t border-slate-200 bg-slate-50 flex items-center justify-end gap-2">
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
