import React from 'react';
import {
  ACTUAL_NATIVE_DISPLAY_SIZE,
  DisplaySizeSettings,
  TabBarLayoutMode,
  TabBarScopeMode,
} from '../utils/appThemes';

export type ScreenGroupTabId =
  | 'all'
  | 'top_tabs'
  | 'sidebar'
  | 'sub_tabs'
  | 'actions'
  | 'buttons_chips'
  | 'cards_inputs'
  | 'kpi_table'
  | 'sections';

export const SCREEN_COMPACT_PRESET: Partial<DisplaySizeSettings> = {
  uiScalePct: 95,
  tabBarSize: 'compact',
  tabBarHeightPx: 30,
  tabButtonFontPx: 11,
  tabButtonPadX: 6,
  sidebarTabFontPx: 11,
  sidebarTabPadX: 8,
  sidebarTabPadY: 5,
  subTabFontPx: 11,
  subTabPadX: 8,
  subTabPadY: 4,
  actionBtnFontPx: 11,
  actionBtnPadX: 6,
  actionBtnPadY: 4,
  kpiLabelFontPx: 10,
  kpiValueFontPx: 18,
  kpiCardPadPx: 10,
  uiBtnFontPx: 11,
  uiBtnPadX: 8,
  uiBtnPadY: 4,
  chipFontPx: 10,
  chipPadX: 6,
  chipPadY: 2,
  inputFontPx: 12,
  inputPadY: 6,
  cardPadPx: 14,
  tableFontPx: 10,
  tableCellPadY: 3,
};

export const SCREEN_ACTUAL_PRESET: Partial<DisplaySizeSettings> = {
  uiScalePct: ACTUAL_NATIVE_DISPLAY_SIZE.uiScalePct,
  tabBarSize: ACTUAL_NATIVE_DISPLAY_SIZE.tabBarSize,
  tabBarHeightPx: ACTUAL_NATIVE_DISPLAY_SIZE.tabBarHeightPx,
  tabButtonFontPx: ACTUAL_NATIVE_DISPLAY_SIZE.tabButtonFontPx,
  tabButtonPadX: ACTUAL_NATIVE_DISPLAY_SIZE.tabButtonPadX,
  sidebarTabFontPx: ACTUAL_NATIVE_DISPLAY_SIZE.sidebarTabFontPx,
  sidebarTabPadX: ACTUAL_NATIVE_DISPLAY_SIZE.sidebarTabPadX,
  sidebarTabPadY: ACTUAL_NATIVE_DISPLAY_SIZE.sidebarTabPadY,
  subTabFontPx: ACTUAL_NATIVE_DISPLAY_SIZE.subTabFontPx,
  subTabPadX: ACTUAL_NATIVE_DISPLAY_SIZE.subTabPadX,
  subTabPadY: ACTUAL_NATIVE_DISPLAY_SIZE.subTabPadY,
  actionBtnFontPx: ACTUAL_NATIVE_DISPLAY_SIZE.actionBtnFontPx,
  actionBtnPadX: ACTUAL_NATIVE_DISPLAY_SIZE.actionBtnPadX,
  actionBtnPadY: ACTUAL_NATIVE_DISPLAY_SIZE.actionBtnPadY,
  kpiLabelFontPx: ACTUAL_NATIVE_DISPLAY_SIZE.kpiLabelFontPx,
  kpiValueFontPx: ACTUAL_NATIVE_DISPLAY_SIZE.kpiValueFontPx,
  kpiCardPadPx: ACTUAL_NATIVE_DISPLAY_SIZE.kpiCardPadPx,
  uiBtnFontPx: ACTUAL_NATIVE_DISPLAY_SIZE.uiBtnFontPx,
  uiBtnPadX: ACTUAL_NATIVE_DISPLAY_SIZE.uiBtnPadX,
  uiBtnPadY: ACTUAL_NATIVE_DISPLAY_SIZE.uiBtnPadY,
  chipFontPx: ACTUAL_NATIVE_DISPLAY_SIZE.chipFontPx,
  chipPadX: ACTUAL_NATIVE_DISPLAY_SIZE.chipPadX,
  chipPadY: ACTUAL_NATIVE_DISPLAY_SIZE.chipPadY,
  inputFontPx: ACTUAL_NATIVE_DISPLAY_SIZE.inputFontPx,
  inputPadY: ACTUAL_NATIVE_DISPLAY_SIZE.inputPadY,
  cardPadPx: ACTUAL_NATIVE_DISPLAY_SIZE.cardPadPx,
  tableFontPx: ACTUAL_NATIVE_DISPLAY_SIZE.tableFontPx,
  tableCellPadY: ACTUAL_NATIVE_DISPLAY_SIZE.tableCellPadY,
};

export const SCREEN_LAPTOP_PRESET: Partial<DisplaySizeSettings> = {
  uiScalePct: 100,
  sidebarWidthPx: 216,
  workspaceWidth: 'full',
  headerCompact: true,
  tabBarSize: 'normal',
  tabBarHeightPx: 34,
  tabButtonFontPx: 12,
  tabButtonPadX: 8,
  sidebarTabFontPx: 12,
  sidebarTabPadX: 9,
  sidebarTabPadY: 6,
  subTabFontPx: 12,
  subTabPadX: 11,
  subTabPadY: 6,
  actionBtnFontPx: 12,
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
};

export const SCREEN_LARGE_PRESET: Partial<DisplaySizeSettings> = {
  uiScalePct: 105,
  tabBarSize: 'large',
  tabBarHeightPx: 46,
  tabButtonFontPx: 14,
  tabButtonPadX: 12,
  sidebarTabFontPx: 14,
  sidebarTabPadX: 13,
  sidebarTabPadY: 9,
  subTabFontPx: 14,
  subTabPadX: 16,
  subTabPadY: 8,
  actionBtnFontPx: 13,
  actionBtnPadX: 11,
  actionBtnPadY: 7,
  kpiLabelFontPx: 13,
  kpiValueFontPx: 28,
  kpiCardPadPx: 20,
  uiBtnFontPx: 14,
  uiBtnPadX: 16,
  uiBtnPadY: 8,
  chipFontPx: 13,
  chipPadX: 11,
  chipPadY: 5,
  inputFontPx: 15,
  inputPadY: 12,
  cardPadPx: 28,
  tableFontPx: 14,
  tableCellPadY: 7,
};

interface DisplayElementCustomizerProps {
  displaySize: DisplaySizeSettings;
  onChangeDisplaySize: (next: DisplaySizeSettings) => void;
  activeGroup: ScreenGroupTabId;
  onChangeActiveGroup: (next: ScreenGroupTabId) => void;
  showScopeToggle?: boolean;
}

export const DisplayElementCustomizer: React.FC<DisplayElementCustomizerProps> = ({
  displaySize,
  onChangeDisplaySize,
  activeGroup,
  onChangeActiveGroup,
  showScopeToggle = false,
}) => {
  const tabs: Array<[ScreenGroupTabId, string]> = [
    ['all', 'All Screen'],
    ['top_tabs', 'Top Tabs'],
    ['sidebar', 'Sidebar'],
    ['sub_tabs', 'Sub-Tabs'],
    ['actions', 'Top Bar'],
    ['buttons_chips', 'Btns & Chips'],
    ['cards_inputs', 'Inputs/Cards'],
    ['kpi_table', 'KPI & Table'],
    ['sections', 'Show/Hide'],
  ];

  const renderSlider = (
    label: string,
    val: number,
    unit: string,
    min: number,
    max: number,
    step: number,
    accentClass: string,
    onSet: (n: number) => void
  ) => (
    <div>
      <div className="flex justify-between text-[10px] text-slate-600">
        <span className="truncate">{label}</span>
        <span className="font-mono-num font-bold shrink-0">
          {val}
          {unit}
        </span>
      </div>
      <input
        type="range"
        min={min}
        max={max}
        step={step}
        value={val}
        onChange={(e) => onSet(Number(e.target.value))}
        className={`w-full ${accentClass}`}
      />
    </div>
  );

  return (
    <div className="space-y-2">
      <div className="grid grid-cols-3 gap-1">
        {tabs.map(([gid, lbl]) => (
          <button
            key={gid}
            type="button"
            onClick={() => onChangeActiveGroup(gid)}
            className={`py-1 px-1 rounded border text-[10px] font-semibold transition-colors whitespace-nowrap truncate ${
              activeGroup === gid
                ? 'bg-indigo-700 text-white border-indigo-700'
                : 'bg-slate-50 text-slate-700 border-slate-200 hover:bg-slate-100'
            }`}
          >
            {lbl}
          </button>
        ))}
      </div>

      {activeGroup === 'all' && (
        <div className="space-y-2 p-2 bg-slate-50 border border-slate-200 rounded">
          <div className="grid grid-cols-2 gap-1.5">
            <button
              type="button"
              onClick={() =>
                onChangeDisplaySize({
                  ...displaySize,
                  ...SCREEN_LAPTOP_PRESET,
                })
              }
              className="col-span-2 py-1 rounded border text-[10.5px] font-bold bg-[#eaf4ff] text-[#0057c2] border-[#0070f2]/40 hover:bg-[#dbeafe]"
            >
              Laptop Comfort (1366px / 1440px)
            </button>
            <button
              type="button"
              onClick={() =>
                onChangeDisplaySize({
                  ...displaySize,
                  ...SCREEN_COMPACT_PRESET,
                })
              }
              className="py-1 rounded border text-[10.5px] font-semibold bg-white text-slate-700 border-slate-300 hover:bg-slate-100"
            >
              Compact All
            </button>
            <button
              type="button"
              onClick={() =>
                onChangeDisplaySize({
                  ...displaySize,
                  ...SCREEN_ACTUAL_PRESET,
                })
              }
              className="py-1 rounded border text-[10.5px] font-semibold bg-slate-900 text-white border-slate-900 hover:bg-slate-800"
            >
              Std 100%
            </button>
            <button
              type="button"
              onClick={() =>
                onChangeDisplaySize({
                  ...displaySize,
                  ...SCREEN_LARGE_PRESET,
                })
              }
              className="col-span-2 py-1 rounded border text-[10.5px] font-semibold bg-white text-slate-700 border-slate-300 hover:bg-slate-100"
            >
              Large All
            </button>
          </div>
          {renderSlider(
            'Overall Screen Zoom (%)',
            displaySize.uiScalePct,
            '%',
            85,
            115,
            5,
            'accent-blue-700',
            (pct) =>
              onChangeDisplaySize({
                ...displaySize,
                uiScalePct: pct,
              })
          )}
          {renderSlider(
            'Sync All Element Fonts (Tabs, Btns, Chips, Table)',
            displaySize.tabButtonFontPx,
            'px',
            10,
            15,
            1,
            'accent-indigo-700',
            (f) =>
              onChangeDisplaySize({
                ...displaySize,
                tabButtonFontPx: f,
                sidebarTabFontPx: f,
                subTabFontPx: f,
                actionBtnFontPx: Math.min(15, f),
                uiBtnFontPx: f,
                chipFontPx: Math.max(9, f - 1),
                tableFontPx: f,
                kpiLabelFontPx: Math.min(15, f),
                inputFontPx: Math.min(17, f + 2),
              })
          )}
          <div className="grid grid-cols-2 gap-1.5 pt-0.5 text-[10.5px]">
            <label className="inline-flex items-center gap-1.5 text-slate-700 cursor-pointer">
              <input
                type="checkbox"
                checked={displaySize.hideAllKbdBadges}
                onChange={(e) =>
                  onChangeDisplaySize({ ...displaySize, hideAllKbdBadges: e.target.checked })
                }
                className="rounded border-slate-300 text-indigo-700"
              />
              Hide All Key Badges
            </label>
            <label className="inline-flex items-center gap-1.5 text-slate-700 cursor-pointer">
              <input
                type="checkbox"
                checked={displaySize.headerCompact}
                onChange={(e) =>
                  onChangeDisplaySize({ ...displaySize, headerCompact: e.target.checked })
                }
                className="rounded border-slate-300 text-blue-600"
              />
              Compact Top Bar
            </label>
          </div>
        </div>
      )}

      {activeGroup === 'top_tabs' && (
        <div className="space-y-2 p-2 bg-slate-50 border border-slate-200 rounded">
          <div className="grid grid-cols-3 gap-1">
            {(
              [
                ['scroll', '1-Row'],
                ['wrap', 'Multi-Row'],
                ['hidden', 'Hide Bar'],
              ] as Array<[TabBarLayoutMode, string]>
            ).map(([mode, lbl]) => (
              <button
                key={mode}
                type="button"
                onClick={() => onChangeDisplaySize({ ...displaySize, tabBarLayout: mode })}
                className={`py-1 rounded border text-[10px] font-semibold ${
                  displaySize.tabBarLayout === mode
                    ? 'bg-blue-700 text-white border-blue-700'
                    : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-100'
                }`}
              >
                {lbl}
              </button>
            ))}
          </div>
          {showScopeToggle && (
            <div className="grid grid-cols-2 gap-1">
              {(
                [
                  ['all', 'All Sheets'],
                  ['pinned', 'Pinned Only'],
                ] as Array<[TabBarScopeMode, string]>
              ).map(([sc, lbl]) => (
                <button
                  key={sc}
                  type="button"
                  onClick={() => onChangeDisplaySize({ ...displaySize, tabBarScope: sc })}
                  className={`py-1 rounded border text-[10px] font-semibold ${
                    displaySize.tabBarScope === sc
                      ? 'bg-slate-900 text-white border-slate-900'
                      : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-100'
                  }`}
                >
                  {lbl}
                </button>
              ))}
            </div>
          )}
          <div className="grid grid-cols-3 gap-2">
            {renderSlider('Font', displaySize.tabButtonFontPx, 'px', 10, 16, 1, 'accent-blue-700', (n) =>
              onChangeDisplaySize({ ...displaySize, tabButtonFontPx: n })
            )}
            {renderSlider('Pad-X', displaySize.tabButtonPadX, 'px', 4, 22, 1, 'accent-blue-700', (n) =>
              onChangeDisplaySize({ ...displaySize, tabButtonPadX: n })
            )}
            {renderSlider('Bar H', displaySize.tabBarHeightPx, 'px', 28, 64, 2, 'accent-blue-700', (n) =>
              onChangeDisplaySize({
                ...displaySize,
                tabBarHeightPx: n,
                tabBarSize: n <= 32 ? 'compact' : n >= 44 ? 'large' : 'normal',
              })
            )}
          </div>
        </div>
      )}

      {activeGroup === 'sidebar' && (
        <div className="grid grid-cols-3 gap-2 p-2 bg-slate-50 border border-slate-200 rounded">
          {renderSlider('Font', displaySize.sidebarTabFontPx, 'px', 10, 16, 1, 'accent-indigo-700', (n) =>
            onChangeDisplaySize({ ...displaySize, sidebarTabFontPx: n })
          )}
          {renderSlider('Pad-X', displaySize.sidebarTabPadX, 'px', 6, 18, 1, 'accent-indigo-700', (n) =>
            onChangeDisplaySize({ ...displaySize, sidebarTabPadX: n })
          )}
          {renderSlider('Height (Y)', displaySize.sidebarTabPadY, 'px', 3, 14, 1, 'accent-indigo-700', (n) =>
            onChangeDisplaySize({ ...displaySize, sidebarTabPadY: n })
          )}
        </div>
      )}

      {activeGroup === 'sub_tabs' && (
        <div className="grid grid-cols-3 gap-2 p-2 bg-slate-50 border border-slate-200 rounded">
          {renderSlider('Font', displaySize.subTabFontPx, 'px', 10, 16, 1, 'accent-emerald-700', (n) =>
            onChangeDisplaySize({ ...displaySize, subTabFontPx: n })
          )}
          {renderSlider('Pad-X', displaySize.subTabPadX, 'px', 6, 24, 1, 'accent-emerald-700', (n) =>
            onChangeDisplaySize({ ...displaySize, subTabPadX: n })
          )}
          {renderSlider('Height (Y)', displaySize.subTabPadY, 'px', 3, 14, 1, 'accent-emerald-700', (n) =>
            onChangeDisplaySize({ ...displaySize, subTabPadY: n })
          )}
        </div>
      )}

      {activeGroup === 'actions' && (
        <div className="grid grid-cols-3 gap-2 p-2 bg-slate-50 border border-slate-200 rounded">
          {renderSlider('Font', displaySize.actionBtnFontPx, 'px', 10, 15, 1, 'accent-amber-700', (n) =>
            onChangeDisplaySize({ ...displaySize, actionBtnFontPx: n })
          )}
          {renderSlider('Pad-X', displaySize.actionBtnPadX, 'px', 4, 18, 1, 'accent-amber-700', (n) =>
            onChangeDisplaySize({ ...displaySize, actionBtnPadX: n })
          )}
          {renderSlider('Height (Y)', displaySize.actionBtnPadY, 'px', 2, 10, 1, 'accent-amber-700', (n) =>
            onChangeDisplaySize({ ...displaySize, actionBtnPadY: n })
          )}
        </div>
      )}

      {activeGroup === 'buttons_chips' && (
        <div className="space-y-2 p-2 bg-slate-50 border border-slate-200 rounded">
          <div className="text-[10px] font-bold text-slate-700">
            Action &amp; Mode Buttons (Master Sheet, Demand Mode, Generate)
          </div>
          <div className="grid grid-cols-3 gap-2">
            {renderSlider('Font', displaySize.uiBtnFontPx, 'px', 10, 16, 1, 'accent-blue-700', (n) =>
              onChangeDisplaySize({ ...displaySize, uiBtnFontPx: n })
            )}
            {renderSlider('Pad-X', displaySize.uiBtnPadX, 'px', 4, 20, 1, 'accent-blue-700', (n) =>
              onChangeDisplaySize({ ...displaySize, uiBtnPadX: n })
            )}
            {renderSlider('Pad-Y', displaySize.uiBtnPadY, 'px', 2, 12, 1, 'accent-blue-700', (n) =>
              onChangeDisplaySize({ ...displaySize, uiBtnPadY: n })
            )}
          </div>
          <div className="text-[10px] font-bold text-slate-700 pt-1 border-t border-slate-200">
            Queue Pills &amp; Optimizer Chips (Truck 9T-25T, Mergers, Queues)
          </div>
          <div className="grid grid-cols-3 gap-2">
            {renderSlider('Font', displaySize.chipFontPx, 'px', 9, 15, 1, 'accent-teal-700', (n) =>
              onChangeDisplaySize({ ...displaySize, chipFontPx: n })
            )}
            {renderSlider('Pad-X', displaySize.chipPadX, 'px', 4, 16, 1, 'accent-teal-700', (n) =>
              onChangeDisplaySize({ ...displaySize, chipPadX: n })
            )}
            {renderSlider('Pad-Y', displaySize.chipPadY, 'px', 1, 10, 1, 'accent-teal-700', (n) =>
              onChangeDisplaySize({ ...displaySize, chipPadY: n })
            )}
          </div>
        </div>
      )}

      {activeGroup === 'cards_inputs' && (
        <div className="grid grid-cols-3 gap-2 p-2 bg-slate-50 border border-slate-200 rounded">
          {renderSlider('Input Font', displaySize.inputFontPx, 'px', 11, 17, 1, 'accent-violet-700', (n) =>
            onChangeDisplaySize({ ...displaySize, inputFontPx: n })
          )}
          {renderSlider('Input Height', displaySize.inputPadY, 'px', 4, 14, 1, 'accent-violet-700', (n) =>
            onChangeDisplaySize({ ...displaySize, inputPadY: n })
          )}
          {renderSlider('Card Pad', displaySize.cardPadPx, 'px', 8, 32, 2, 'accent-violet-700', (n) =>
            onChangeDisplaySize({ ...displaySize, cardPadPx: n })
          )}
        </div>
      )}

      {activeGroup === 'kpi_table' && (
        <div className="space-y-2 p-2 bg-slate-50 border border-slate-200 rounded">
          <div className="text-[10px] font-bold text-slate-700">
            Top 4 KPI Summary Cards (SAP Open, Unplanned, Archived, Vehicles)
          </div>
          <div className="grid grid-cols-3 gap-2">
            {renderSlider('Label', displaySize.kpiLabelFontPx, 'px', 9, 15, 1, 'accent-sky-700', (n) =>
              onChangeDisplaySize({ ...displaySize, kpiLabelFontPx: n })
            )}
            {renderSlider('Number', displaySize.kpiValueFontPx, 'px', 14, 34, 1, 'accent-sky-700', (n) =>
              onChangeDisplaySize({ ...displaySize, kpiValueFontPx: n })
            )}
            {renderSlider('Card Pad', displaySize.kpiCardPadPx, 'px', 6, 24, 1, 'accent-sky-700', (n) =>
              onChangeDisplaySize({ ...displaySize, kpiCardPadPx: n })
            )}
          </div>
          <div className="text-[10px] font-bold text-slate-700 pt-1 border-t border-slate-200">
            Tables &amp; Live Variant Matrix
          </div>
          <div className="grid grid-cols-2 gap-2">
            {renderSlider('Table Font', displaySize.tableFontPx, 'px', 9, 16, 1, 'accent-slate-800', (n) =>
              onChangeDisplaySize({ ...displaySize, tableFontPx: n })
            )}
            {renderSlider('Row Pad-Y', displaySize.tableCellPadY, 'px', 2, 12, 1, 'accent-slate-800', (n) =>
              onChangeDisplaySize({ ...displaySize, tableCellPadY: n })
            )}
          </div>
        </div>
      )}

      {activeGroup === 'sections' && (
        <div className="grid grid-cols-1 gap-1.5 p-2 bg-slate-50 border border-slate-200 rounded text-[11px]">
          {(
            [
              ['showKpiStrip', 'Show 4 KPI Summary Cards'],
              ['showQueueStrips', 'Show Carry-Forward & Gate Queues'],
              ['showOptimizerStrips', 'Show Target Truck / Merger / Top-up Chips'],
              ['showVariantFgTable', 'Show Variant-Wise Live FG Table'],
              ['hideAllKbdBadges', 'Hide All Keyboard Shortcut Badges (Alt+...)'],
              ['headerCompact', 'Compact Top Bar'],
            ] as Array<[keyof DisplaySizeSettings, string]>
          ).map(([field, label]) => (
            <label
              key={field}
              className="flex items-center gap-2 text-slate-700 cursor-pointer select-none"
            >
              <input
                type="checkbox"
                checked={Boolean(displaySize[field])}
                onChange={(e) =>
                  onChangeDisplaySize({
                    ...displaySize,
                    [field]: e.target.checked,
                  })
                }
                className="rounded border-slate-300 text-indigo-700"
              />
              <span>{label}</span>
            </label>
          ))}
        </div>
      )}
    </div>
  );
};
