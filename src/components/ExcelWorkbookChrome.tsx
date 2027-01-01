import React, { useCallback, useEffect, useRef, useState } from 'react';
import {
  AlertTriangle,
  Archive,
  ArrowLeft,
  BarChart3,
  BookOpen,
  Bot,
  Calculator,
  CheckCircle2,
  ChevronDown,
  ChevronLeft,
  ChevronRight,
  ChevronUp,
  ClipboardList,
  Cloud,
  Code2,
  Command,
  Copy,
  DatabaseBackup,
  FileCode2,
  FileSpreadsheet,
  FileText,
  Focus,
  FolderSync,
  Grid3X3,
  History,
  KeyRound,
  Layers,
  LayoutGrid,
  Maximize2,
  Minimize2,
  Package,
  Palette,
  Plus,
  Printer,
  QrCode,
  Receipt,
  RefreshCw,
  RotateCcw,
  Save,
  ScanLine,
  Search,
  ShieldAlert,
  ShieldCheck,
  SlidersHorizontal,
  Stamp,
  Table2,
  TrendingUp,
  Undo2,
  Upload,
  UserCheck,
  ZoomIn,
  ZoomOut,
} from 'lucide-react';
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
import { OfflineIndicator } from './PWAInstallControls';
import { SoundControlsPopover } from './VisualEffects';
import { copyTextToClipboard } from '../utils/clipboard';
import {
  TableBoxHeightMap,
  UniversalGridFlexSurface,
} from './GridFlexSurface';

export type ExcelRibbonTabId =
  | 'file'
  | 'home'
  | 'data'
  | 'sap'
  | 'reports'
  | 'tools'
  | 'view';

export interface ExcelSheetNavItem {
  id: SheetTabId;
  label: string;
  sheetCode: string;
  shortcut: string;
  icon: React.ComponentType<{ className?: string }>;
}

export interface ExcelFocusedCellInfo {
  ref: string;
  label: string;
  value: string;
}

export interface ExcelSheetLayoutPrefs {
  rowHeightPx: number;
  colPaddingPx: number;
  colFontPx: number;
}

export const DEFAULT_EXCEL_SHEET_LAYOUT: ExcelSheetLayoutPrefs = {
  rowHeightPx: 26,
  colPaddingPx: 7,
  colFontPx: 11.5,
};

const EXCEL_LAYOUT_STORAGE_KEY = 'gaadidispatch_v24_excel_sheet_layout';
const EXCEL_COL_WIDTHS_STORAGE_KEY = 'gaadidispatch_v24_excel_col_widths';

export function loadExcelSheetLayout(): ExcelSheetLayoutPrefs {
  try {
    const raw = localStorage.getItem(EXCEL_LAYOUT_STORAGE_KEY);
    if (!raw) return DEFAULT_EXCEL_SHEET_LAYOUT;
    const parsed = JSON.parse(raw) as Partial<ExcelSheetLayoutPrefs>;
    return {
      rowHeightPx: Math.min(52, Math.max(19, Number(parsed.rowHeightPx) || 26)),
      colPaddingPx: Math.min(16, Math.max(3, Number(parsed.colPaddingPx) || 7)),
      colFontPx: Math.min(14, Math.max(9.5, Number(parsed.colFontPx) || 11.5)),
    };
  } catch {
    return DEFAULT_EXCEL_SHEET_LAYOUT;
  }
}

export function saveExcelSheetLayout(next: ExcelSheetLayoutPrefs): void {
  try {
    localStorage.setItem(EXCEL_LAYOUT_STORAGE_KEY, JSON.stringify(next));
  } catch {
    // ignore storage errors
  }
}

export type ExcelTableColWidthMap = Record<string, Record<number, number>>;

export function loadExcelTableColWidths(): ExcelTableColWidthMap {
  try {
    const raw = localStorage.getItem(EXCEL_COL_WIDTHS_STORAGE_KEY);
    if (!raw) return {};
    const parsed = JSON.parse(raw) as ExcelTableColWidthMap;
    return parsed && typeof parsed === 'object' ? parsed : {};
  } catch {
    return {};
  }
}

export function saveExcelTableColWidths(next: ExcelTableColWidthMap): void {
  try {
    localStorage.setItem(EXCEL_COL_WIDTHS_STORAGE_KEY, JSON.stringify(next));
  } catch {
    // ignore storage errors
  }
}

interface ExcelTopRibbonProps {
  appBrandTitle: string;
  activeTab: SheetTabId;
  activeSheetMeta: ExcelSheetNavItem;
  navItems: ExcelSheetNavItem[];
  onSelectTab: (tabId: SheetTabId) => void;
  ribbonTab: ExcelRibbonTabId;
  onChangeRibbonTab: (tab: ExcelRibbonTabId) => void;
  ribbonCollapsed: boolean;
  onToggleRibbonCollapsed: () => void;
  focusedCell: ExcelFocusedCellInfo;
  deskMode: DeskMode;
  onCycleDeskMode: () => void;
  onSelectDeskMode: (mode: DeskMode) => void;
  userRolePreset: UserRolePreset;
  onSelectRolePreset: (preset: UserRolePreset) => void;
  rolePresetLabels: Array<{ id: UserRolePreset; label: string }>;
  showAllDeskTabs: boolean;
  onToggleShowAllDeskTabs: () => void;
  // Live counts
  distinctDemandCount: number;
  pendingRowCount: number;
  archiveRowCount: number;
  backupsCount: number;
  auditIssueCount: number;
  hasAuditError: boolean;
  hasActiveDemand: boolean;
  hasSingleDemand: boolean;
  // Auth / Cloud / Watch
  userDisplayName: string | null;
  userRoleLabel: string;
  isCurrentUserAdmin: boolean;
  cloudWorkspace: CloudWorkspaceInfo | null;
  watchActive: boolean;
  watchNeedsResume: boolean;
  watchFolderLabel?: string;
  hasActiveSupervisorPin: boolean;
  lastSapRecoSnapshot: PersistedSapBillingRecoSnapshot | null;
  undoSnapshots: UndoActionSnapshot[];
  // Quick toggles / states
  tableDensity: TableDensityMode;
  uiScalePct: number;
  focusMode: boolean;
  showSapStrip: boolean;
  showCalcWidget: boolean;
  isDemoData: boolean;
  colorCounter: number;
  // Actions
  onExitExcelMode: () => void;
  onSwitchToSapMode?: () => void;
  onSwitchToOsMode?: () => void;
  onSwitchToAppleOsMode?: () => void;
  onSwitchToColorOsMode?: () => void;
  onSwitchToWindowsOsMode?: () => void;
  onApplyLaptopComfort?: () => void;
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
  sheetLayoutPrefs?: ExcelSheetLayoutPrefs;
  onChangeSheetLayoutPrefs?: (next: ExcelSheetLayoutPrefs) => void;
  onResetExcelGridSizing?: () => void;
  customResizedColCount?: number;
  defaultBoxMaxHeightPx?: number;
  onChangeDefaultBoxMaxHeightPx?: (px: number) => void;
  canGoBack?: boolean;
  onGoBack?: () => void;
  onOpenRemoteBot?: () => void;
  remoteBotRunning?: boolean;
  remotePcOnline?: boolean;
}

const RIBBON_TABS: Array<{ id: ExcelRibbonTabId; label: string }> = [
  { id: 'file', label: 'File' },
  { id: 'home', label: 'Home' },
  { id: 'data', label: 'Data & Masters' },
  { id: 'sap', label: 'SAP / VL06O' },
  { id: 'reports', label: 'Reports & MIS' },
  { id: 'tools', label: 'Tools & Admin' },
  { id: 'view', label: 'View' },
];

export const ExcelTopRibbon: React.FC<ExcelTopRibbonProps> = ({
  appBrandTitle,
  activeTab,
  activeSheetMeta,
  navItems,
  onSelectTab,
  ribbonTab,
  onChangeRibbonTab,
  ribbonCollapsed,
  onToggleRibbonCollapsed,
  focusedCell,
  deskMode,
  onCycleDeskMode,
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
  focusMode,
  showSapStrip,
  showCalcWidget,
  isDemoData,
  colorCounter,
  onExitExcelMode,
  onSwitchToSapMode,
  onSwitchToOsMode,
  onSwitchToAppleOsMode,
  onSwitchToColorOsMode,
  onSwitchToWindowsOsMode,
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
  sheetLayoutPrefs = DEFAULT_EXCEL_SHEET_LAYOUT,
  onChangeSheetLayoutPrefs,
  onResetExcelGridSizing,
  customResizedColCount = 0,
  defaultBoxMaxHeightPx = 0,
  onChangeDefaultBoxMaxHeightPx,
  canGoBack = false,
  onGoBack,
  onOpenRemoteBot,
  remoteBotRunning = false,
  remotePcOnline = false,
}) => {
  const formulaDisplay = focusedCell.value
    ? `${focusedCell.label ? `[${focusedCell.label}] ` : ''}${focusedCell.value}`
    : `=WORKBOOK("${activeSheetMeta.sheetCode}", Demands:${distinctDemandCount}, Pending:${pendingRowCount}, Archive:${archiveRowCount})`;

  const RibbonBtn: React.FC<{
    onClick: () => void;
    icon: React.ComponentType<{ className?: string }>;
    label: string;
    title?: string;
    active?: boolean;
    tone?: 'default' | 'green' | 'blue' | 'amber' | 'rose' | 'purple';
    badge?: string | number;
    disabled?: boolean;
  }> = ({ onClick, icon: Icon, label, title, active, tone = 'default', badge, disabled }) => {
    const toneClass = active
      ? 'bg-[#d9eadf] text-[#145331] border-[#217346] font-semibold'
      : tone === 'green'
      ? 'bg-[#eaf4ee] text-[#145331] border-[#a9d1ba] hover:bg-[#d9eadf]'
      : tone === 'blue'
      ? 'bg-[#eff6ff] text-[#1e3a8a] border-[#bfdbfe] hover:bg-[#dbeafe]'
      : tone === 'amber'
      ? 'bg-[#fffbeb] text-[#78350f] border-[#fde68a] hover:bg-[#fef3c7]'
      : tone === 'rose'
      ? 'bg-[#fef2f2] text-[#991b1b] border-[#fecaca] hover:bg-[#fee2e2]'
      : tone === 'purple'
      ? 'bg-[#faf5ff] text-[#581c87] border-[#e9d5ff] hover:bg-[#f3e8ff]'
      : 'bg-white text-[#262626] border-[#d4d4d4] hover:bg-[#f3f2f1]';

    return (
      <button
        type="button"
        onClick={onClick}
        disabled={disabled}
        title={title || label}
        className={`inline-flex items-center gap-1.5 px-2.5 py-1 text-[11.5px] border rounded-[2px] transition-colors whitespace-nowrap shrink-0 disabled:opacity-45 ${toneClass}`}
      >
        <Icon className="w-3.5 h-3.5 shrink-0" />
        <span>{label}</span>
        {badge !== undefined && badge !== '' && (
          <span className="font-mono-num text-[10px] px-1 py-0 bg-black/10 rounded-[2px] font-bold">
            {badge}
          </span>
        )}
      </button>
    );
  };

  return (
    <header className="no-print gd-excel-header sticky top-0 z-30 w-full max-w-full bg-[#f3f2f1] border-b border-[#bfbfbf] select-none">
      {/* Row 1: Classic Excel Forest Green Title Bar + Quick Access Toolbar */}
      <div className="bg-[#217346] text-white px-2.5 lg:px-3.5 py-1 flex flex-wrap items-center justify-between gap-2 min-h-[36px]">
        <div className="flex items-center gap-1.5 min-w-0">
          {canGoBack && onGoBack && (
            <button
              type="button"
              onClick={onGoBack}
              title="Wapas pichhli screen par jayein"
              className="inline-flex items-center gap-1 px-2 py-1 rounded-[2px] bg-white/15 hover:bg-white/25 text-white text-[11px] font-bold whitespace-nowrap shrink-0"
            >
              <ArrowLeft className="w-3.5 h-3.5" />
              <span>Back</span>
            </button>
          )}
          <div className="inline-flex items-center gap-1.5 pr-2 border-r border-white/25 shrink-0">
            <FileSpreadsheet className="w-4 h-4 text-white shrink-0" />
            <span className="font-bold text-xs tracking-tight whitespace-nowrap">
              {appBrandTitle}
            </span>
            <span className="hidden md:inline font-mono-num text-[11px] text-emerald-100/90 whitespace-nowrap">
              — {activeSheetMeta.sheetCode}.xlsx
            </span>
          </div>

          {/* Quick Access Toolbar (QAT) */}
          <div className="flex items-center gap-0.5 shrink-0">
            <button
              type="button"
              onClick={hasActiveDemand ? onSaveDemand : onApplyAllAndSync}
              title={hasActiveDemand ? 'Save Current Demand [Ctrl+S]' : 'Apply All & Sync [Alt+A]'}
              className="p-1.5 rounded-[2px] hover:bg-white/15 text-white transition-colors"
            >
              <Save className="w-3.5 h-3.5" />
            </button>
            {undoSnapshots.length > 0 && (
              <button
                type="button"
                onClick={() => onUndoSnapshot(undoSnapshots[0].id)}
                title={`Undo: ${undoSnapshots[0].label}`}
                className="inline-flex items-center gap-0.5 px-1.5 py-1 rounded-[2px] hover:bg-white/15 text-amber-200 text-[11px] font-mono-num transition-colors"
              >
                <Undo2 className="w-3.5 h-3.5" />
                <span>{undoSnapshots.length}</span>
              </button>
            )}
            <button
              type="button"
              onClick={onExportWorkbook}
              title="Export Full Excel Workbook (.xlsx) [Alt+E]"
              className="p-1.5 rounded-[2px] hover:bg-white/15 text-white transition-colors"
            >
              <FileSpreadsheet className="w-3.5 h-3.5" />
            </button>
            <button
              type="button"
              onClick={onPrintCurrent}
              title="Print Active Sheet"
              className="hidden sm:inline-flex p-1.5 rounded-[2px] hover:bg-white/15 text-white transition-colors"
            >
              <Printer className="w-3.5 h-3.5" />
            </button>
            <button
              type="button"
              onClick={onOpenQuickPopup}
              title="Quick Demand Popup [F4]"
              className="inline-flex items-center gap-1 px-2 py-1 rounded-[2px] bg-white/15 hover:bg-white/25 text-white text-[11px] font-semibold transition-colors whitespace-nowrap"
            >
              <Plus className="w-3 h-3" />
              <span className="hidden sm:inline">Quick Demand</span>
            </button>
          </div>
        </div>

        {/* Center: Excel Tell-Me / Command Search Bar */}
        <button
          type="button"
          onClick={onOpenSpotlight}
          title="Spotlight Command, T-Code & Sheet Search [Ctrl+Space or /]"
          className="hidden lg:flex items-center justify-between gap-3 flex-1 max-w-md px-2.5 py-1 bg-[#185c37] hover:bg-[#144d2e] border border-white/20 rounded-[2px] text-[11.5px] text-emerald-100 transition-colors min-w-0"
        >
          <span className="flex items-center gap-1.5 truncate">
            <Search className="w-3.5 h-3.5 text-emerald-200 shrink-0" />
            <span className="truncate">Search T-Code (/), sheets, vehicles, or commands...</span>
          </span>
          <span className="font-mono-num text-[10px] text-emerald-200 shrink-0">Ctrl+Space · /</span>
        </button>

        {/* Right: Desk, User & 1-Click Standard UI Switcher */}
        <div className="flex items-center gap-1.5 shrink-0">
          <div className="hidden md:inline-flex items-center gap-1 bg-white/10 rounded-[2px] px-1 py-0.5 text-white">
            <SoundControlsPopover />
            <OfflineIndicator />
          </div>

          <button
            type="button"
            onClick={onCycleDeskMode}
            title="Cycle Role Desk (Billing / Godown / Gate) [Ctrl+Alt+K]"
            className="hidden sm:inline-flex items-center gap-1 px-2 py-1 rounded-[2px] bg-white/15 hover:bg-white/25 text-[11px] font-semibold whitespace-nowrap transition-colors"
          >
            <span>Desk: {deskMode}</span>
          </button>

          <button
            type="button"
            onClick={onOpenAuthModal}
            title="User Account / Login"
            className="inline-flex items-center gap-1 px-2 py-1 rounded-[2px] bg-white/15 hover:bg-white/25 text-[11px] font-semibold whitespace-nowrap transition-colors"
          >
            {userDisplayName ? (
              <UserCheck className="w-3.5 h-3.5 text-emerald-200" />
            ) : (
              <KeyRound className="w-3.5 h-3.5 text-emerald-200" />
            )}
            <span className="hidden sm:inline truncate max-w-[110px]">
              {userDisplayName || 'Login'}
            </span>
            {userDisplayName && (
              <span className="font-mono-num text-[9.5px] px-1 bg-black/25 rounded-[2px]">
                {isCurrentUserAdmin ? 'ADMIN' : userRoleLabel}
              </span>
            )}
          </button>

          {onOpenRemoteBot && (
            <button
              type="button"
              onClick={onOpenRemoteBot}
              title="Phone ↔ PC Remote SAP Bot Control"
              className={`inline-flex items-center gap-1 px-2 py-1 rounded-[2px] font-bold text-[11.5px] whitespace-nowrap transition-colors ${
                remoteBotRunning
                  ? 'bg-emerald-500 text-white hover:bg-emerald-400'
                  : remotePcOnline
                  ? 'bg-emerald-100 text-emerald-950 hover:bg-white'
                  : 'bg-indigo-600 text-white hover:bg-indigo-500'
              }`}
            >
              <Bot className="w-3.5 h-3.5" />
              <span>Bot</span>
            </button>
          )}

          {onSwitchToSapMode && (
            <button
              type="button"
              onClick={onSwitchToSapMode}
              title="Switch directly to Latest SAP S/4HANA Fiori Look [F8]"
              className="inline-flex items-center gap-1 px-2 py-1 rounded-[2px] bg-[#0070f2] text-white hover:bg-[#0057c2] font-bold text-[11.5px] whitespace-nowrap transition-colors"
            >
              <Command className="w-3.5 h-3.5" />
              <span className="hidden sm:inline">SAP Latest</span>
            </button>
          )}
          {onSwitchToAppleOsMode && (
            <button
              type="button"
              onClick={onSwitchToAppleOsMode}
              title="Switch to Apple macOS Look View"
              className="inline-flex items-center gap-1 px-2 py-1 rounded-[2px] bg-[#007aff] text-white hover:bg-[#0062cc] font-bold text-[11.5px] whitespace-nowrap transition-colors"
            >
              <span className="hidden sm:inline">Apple OS</span>
              <span className="sm:hidden">Apple</span>
            </button>
          )}
          {onSwitchToColorOsMode && (
            <button
              type="button"
              onClick={onSwitchToColorOsMode}
              title="Switch to ColorOS Aquamorphic View"
              className="inline-flex items-center gap-1 px-2 py-1 rounded-[2px] bg-[#00a884] text-white hover:bg-[#008a6c] font-bold text-[11.5px] whitespace-nowrap transition-colors"
            >
              <span className="hidden sm:inline">ColorOS</span>
              <span className="sm:hidden">Aqua</span>
            </button>
          )}
          {onSwitchToWindowsOsMode && (
            <button
              type="button"
              onClick={onSwitchToWindowsOsMode}
              title="Switch to Windows 11 Pro Desktop View"
              className="inline-flex items-center gap-1 px-2 py-1 rounded-[2px] bg-[#0078d4] text-white hover:bg-[#005a9e] font-bold text-[11.5px] whitespace-nowrap transition-colors"
            >
              <span className="hidden sm:inline">Win 11</span>
              <span className="sm:hidden">W11</span>
            </button>
          )}
          {onSwitchToOsMode && !onSwitchToAppleOsMode && (
            <button
              type="button"
              onClick={onSwitchToOsMode}
              title="Switch to GaadiOS Desktop Mode [Ctrl+Alt+O]"
              className="inline-flex items-center gap-1 px-2 py-1 rounded-[2px] bg-slate-900 text-sky-200 hover:bg-slate-800 border border-slate-700 font-bold text-[11.5px] whitespace-nowrap transition-colors"
            >
              <LayoutGrid className="w-3.5 h-3.5 text-sky-400" />
              <span className="hidden sm:inline">OS View</span>
            </button>
          )}
          <button
            type="button"
            onClick={onExitExcelMode}
            title="Switch back to Standard Modern App UI [Ctrl+Alt+X]"
            className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-[2px] bg-white text-[#145331] hover:bg-emerald-50 border border-white font-bold text-[11.5px] whitespace-nowrap shadow-xs transition-colors"
          >
            <LayoutGrid className="w-3.5 h-3.5 text-[#217346]" />
            <span>Standard View</span>
          </button>
        </div>
      </div>

      {/* Row 2: Excel Ribbon Menu Tabs + Quick Status Pills */}
      <div className="bg-[#f3f2f1] border-b border-[#d4d4d4] px-2 lg:px-3.5 flex flex-wrap items-center justify-between gap-2">
        <div className="flex items-center gap-0.5 overflow-x-auto max-w-full">
          {RIBBON_TABS.map((rt) => {
            const isFile = rt.id === 'file';
            const isActive = ribbonTab === rt.id && !ribbonCollapsed;
            return (
              <button
                key={rt.id}
                type="button"
                onClick={() => {
                  if (ribbonTab === rt.id && ribbonCollapsed) {
                    onToggleRibbonCollapsed();
                  } else {
                    onChangeRibbonTab(rt.id);
                    if (ribbonCollapsed) onToggleRibbonCollapsed();
                  }
                }}
                className={`px-3 py-1.5 text-[12px] whitespace-nowrap shrink-0 transition-colors border-b-2 ${
                  isFile
                    ? isActive
                      ? 'bg-[#217346] text-white border-[#217346] font-semibold'
                      : 'bg-[#185c37] text-white border-transparent hover:bg-[#144d2e] font-semibold'
                    : isActive
                    ? 'bg-white text-[#217346] border-[#217346] font-bold'
                    : 'bg-transparent text-[#323130] border-transparent hover:bg-[#e1dfdd] font-medium'
                }`}
              >
                {rt.label}
              </button>
            );
          })}
        </div>

        <div className="flex items-center gap-1.5 py-0.5 shrink-0">
          {watchNeedsResume && watchFolderLabel && (
            <button
              type="button"
              onClick={onResumeWatchPermission}
              className="inline-flex items-center gap-1 px-2 py-0.5 text-[11px] font-semibold bg-amber-100 text-amber-950 border border-amber-400 rounded-[2px] whitespace-nowrap"
            >
              <FolderSync className="w-3 h-3" />
              Resume Watch
            </button>
          )}
          {lastSapRecoSnapshot && (
            <button
              type="button"
              onClick={onOpenVl06oSnapshot}
              className={`inline-flex items-center gap-1 px-2 py-0.5 text-[11px] font-semibold border rounded-[2px] whitespace-nowrap ${
                lastSapRecoSnapshot.result.mismatches.length > 0
                  ? 'bg-red-50 text-red-900 border-red-300'
                  : 'bg-emerald-50 text-emerald-900 border-emerald-300'
              }`}
            >
              <FileSpreadsheet className="w-3 h-3" />
              <span>VL06O Reco</span>
              {lastSapRecoSnapshot.result.mismatches.length > 0 && (
                <span className="font-mono-num text-[10px] font-bold">
                  ({lastSapRecoSnapshot.result.mismatches.length})
                </span>
              )}
            </button>
          )}
          <button
            type="button"
            onClick={onOpenDailyAudit}
            className={`inline-flex items-center gap-1 px-2 py-0.5 text-[11px] font-semibold border rounded-[2px] whitespace-nowrap ${
              hasAuditError
                ? 'bg-red-50 text-red-900 border-red-300'
                : auditIssueCount > 0
                ? 'bg-amber-50 text-amber-900 border-amber-300'
                : 'bg-emerald-50 text-emerald-900 border-emerald-300'
            }`}
          >
            <ShieldCheck className="w-3 h-3" />
            <span>Audit ({auditIssueCount})</span>
          </button>
          <button
            type="button"
            onClick={onImportPending}
            title="Import Pending Order Excel / CSV [Alt+I]"
            className="inline-flex items-center gap-1 px-2.5 py-0.5 text-[11px] font-bold bg-[#217346] hover:bg-[#185c37] text-white rounded-[2px] whitespace-nowrap"
          >
            <Upload className="w-3 h-3" />
            <span>Import Pending</span>
          </button>
          <button
            type="button"
            onClick={onToggleRibbonCollapsed}
            title={ribbonCollapsed ? 'Expand Ribbon Toolbar' : 'Collapse Ribbon Toolbar'}
            className="p-1 text-[#4b5563] hover:bg-[#e1dfdd] rounded-[2px]"
          >
            {ribbonCollapsed ? <ChevronDown className="w-3.5 h-3.5" /> : <ChevronUp className="w-3.5 h-3.5" />}
          </button>
        </div>
      </div>

      {/* Row 3: Active Ribbon Command Strip */}
      {!ribbonCollapsed && (
        <div className="bg-white border-b border-[#d4d4d4] px-2.5 lg:px-3.5 py-1.5 flex flex-wrap items-center gap-2 overflow-x-auto">
          {ribbonTab === 'file' && (
            <>
              <RibbonBtn onClick={onImportPending} icon={Upload} label="Open Pending (.xlsx)" tone="green" />
              <RibbonBtn onClick={onExportWorkbook} icon={FileSpreadsheet} label="Save Workbook (.xlsx)" tone="green" />
              <RibbonBtn
                onClick={onExportCurrentSheet}
                icon={Table2}
                label="Export Active Demand"
                disabled={!hasActiveDemand}
              />
              <RibbonBtn onClick={onExportWorkspaceJson} icon={Code2} label="Backup JSON" />
              <div className="h-5 w-px bg-[#d4d4d4] mx-0.5" />
              <RibbonBtn onClick={onOpenBackupModal} icon={DatabaseBackup} label="Archive Backups" badge={backupsCount} />
              <RibbonBtn onClick={onOpenCloudModal} icon={Cloud} label={cloudWorkspace ? `Cloud (${cloudWorkspace.joinCode})` : 'Multi-PC Cloud'} tone="blue" />
              <RibbonBtn onClick={onOpenOfflinePortable} icon={FileCode2} label="Offline / .exe Kit" />
              <RibbonBtn onClick={onOpenUserGuide} icon={BookOpen} label="User Guide PDF" tone="amber" />
              <div className="h-5 w-px bg-[#d4d4d4] mx-0.5" />
              <RibbonBtn onClick={onRemoveDemoOrReset} icon={RotateCcw} label={isDemoData ? 'Remove Demo' : 'Clear Data'} tone="rose" />
              <RibbonBtn onClick={onHardReset} icon={AlertTriangle} label={`Hard Reset (#${colorCounter})`} tone="rose" />
            </>
          )}

          {ribbonTab === 'home' && (
            <>
              <RibbonBtn onClick={onOpenQuickPopup} icon={Layers} label="Quick Popup [F4]" tone="blue" />
              <RibbonBtn onClick={() => onSelectTab('quick_input')} icon={LayoutGrid} label="Quick Input" active={activeTab === 'quick_input'} />
              <RibbonBtn onClick={() => onSelectTab('demand_view')} icon={Table2} label="Demand View" active={activeTab === 'demand_view'} />
              <RibbonBtn onClick={() => onSelectTab('route_planner')} icon={Grid3X3} label="Route Plan" active={activeTab === 'route_planner'} />
              <RibbonBtn onClick={() => onSelectTab('fg_pipeline')} icon={Package} label="FG & Ops" active={activeTab === 'fg_pipeline'} />
              <div className="h-5 w-px bg-[#d4d4d4] mx-0.5" />
              <RibbonBtn onClick={onSaveDemand} icon={Save} label="Save Demand" disabled={!hasActiveDemand} tone="green" />
              <RibbonBtn onClick={onApplyAllAndSync} icon={RefreshCw} label="Apply All & Sync" />
              <RibbonBtn onClick={onExportWorkbook} icon={FileSpreadsheet} label="Export .xlsx" tone="green" />
              <RibbonBtn onClick={onOpenDeliveryBilling} icon={Receipt} label="Challan & Bill" tone="blue" />
              <div className="h-5 w-px bg-[#d4d4d4] mx-0.5" />
              <div className="inline-flex items-center gap-1 border border-[#d4d4d4] bg-[#f8f9fa] rounded-[2px] p-0.5">
                {(['BILLING', 'GODOWN', 'GATE'] as DeskMode[]).map((m) => (
                  <button
                    key={m}
                    type="button"
                    onClick={() => onSelectDeskMode(m)}
                    className={`px-2 py-0.5 text-[11px] rounded-[2px] font-semibold ${
                      deskMode === m
                        ? 'bg-[#217346] text-white'
                        : 'text-[#374151] hover:bg-[#e5e7eb]'
                    }`}
                  >
                    {m}
                  </button>
                ))}
              </div>
              <select
                value={userRolePreset}
                onChange={(e) => onSelectRolePreset(e.target.value as UserRolePreset)}
                title="Staff Role Preset"
                className="border border-[#d4d4d4] bg-white text-[#1f2937] text-[11px] font-semibold px-2 py-1 rounded-[2px]"
              >
                {rolePresetLabels.map((rp) => (
                  <option key={rp.id} value={rp.id}>
                    Role: {rp.label}
                  </option>
                ))}
              </select>
              {(deskMode !== 'BILLING' || userRolePreset !== 'FULL_ADMIN') && (
                <RibbonBtn
                  onClick={onToggleShowAllDeskTabs}
                  icon={Layers}
                  label={showAllDeskTabs ? 'Focused Tabs' : 'Show All Tabs'}
                  active={showAllDeskTabs}
                />
              )}
              {onChangeSheetLayoutPrefs && (
                <>
                  <div className="h-5 w-px bg-[#d4d4d4] mx-0.5" />
                  <div
                    title="Adjust Global Excel Row Height (ya table row border drag karein)"
                    className="inline-flex items-center gap-0.5 border border-[#d4d4d4] bg-[#f8f9fa] rounded-[2px] px-1 py-0.5 text-[11px]"
                  >
                    <span className="font-semibold text-[#374151] px-1">Row Ht:</span>
                    <button
                      type="button"
                      onClick={() =>
                        onChangeSheetLayoutPrefs({
                          ...sheetLayoutPrefs,
                          rowHeightPx: Math.max(19, sheetLayoutPrefs.rowHeightPx - 2),
                        })
                      }
                      className="px-1.5 py-0.5 bg-white border border-[#d4d4d4] hover:bg-[#e5e7eb] rounded-[1px] font-bold"
                    >
                      −
                    </button>
                    <span className="font-mono-num font-bold text-[#145331] px-1.5 min-w-[38px] text-center">
                      {sheetLayoutPrefs.rowHeightPx}px
                    </span>
                    <button
                      type="button"
                      onClick={() =>
                        onChangeSheetLayoutPrefs({
                          ...sheetLayoutPrefs,
                          rowHeightPx: Math.min(52, sheetLayoutPrefs.rowHeightPx + 2),
                        })
                      }
                      className="px-1.5 py-0.5 bg-white border border-[#d4d4d4] hover:bg-[#e5e7eb] rounded-[1px] font-bold"
                    >
                      +
                    </button>
                  </div>
                  <div
                    title="Adjust Column Cell Width Padding"
                    className="inline-flex items-center gap-0.5 border border-[#d4d4d4] bg-[#f8f9fa] rounded-[2px] p-0.5 text-[10.5px]"
                  >
                    {[
                      { label: 'Tight', pad: 4 },
                      { label: 'Med', pad: 7 },
                      { label: 'Wide', pad: 12 },
                    ].map((preset) => (
                      <button
                        key={preset.label}
                        type="button"
                        onClick={() =>
                          onChangeSheetLayoutPrefs({
                            ...sheetLayoutPrefs,
                            colPaddingPx: preset.pad,
                          })
                        }
                        className={`px-1.5 py-0.5 rounded-[1px] font-semibold ${
                          sheetLayoutPrefs.colPaddingPx === preset.pad
                            ? 'bg-[#217346] text-white'
                            : 'text-[#374151] hover:bg-[#e5e7eb]'
                        }`}
                      >
                        {preset.label}
                      </button>
                    ))}
                  </div>
                  {onResetExcelGridSizing && (
                    <RibbonBtn
                      onClick={onResetExcelGridSizing}
                      icon={RotateCcw}
                      label="Reset Grid"
                      badge={customResizedColCount > 0 ? customResizedColCount : undefined}
                      title="Reset Row Height & All Dragged Column Widths to Auto-Fit"
                    />
                  )}
                </>
              )}
            </>
          )}

          {ribbonTab === 'data' && (
            <>
              <RibbonBtn onClick={() => onSelectTab('cleaned_data')} icon={ClipboardList} label="Pending Orders" badge={pendingRowCount} active={activeTab === 'cleaned_data'} />
              <RibbonBtn onClick={() => onSelectTab('demand_archive')} icon={Archive} label="Demand Archive" badge={distinctDemandCount} active={activeTab === 'demand_archive'} />
              <RibbonBtn onClick={() => onSelectTab('remaining_balance')} icon={SlidersHorizontal} label="Remaining Balance" active={activeTab === 'remaining_balance'} />
              <RibbonBtn onClick={() => onSelectTab('partial_materials')} icon={AlertTriangle} label="Partial Materials" active={activeTab === 'partial_materials'} />
              <RibbonBtn onClick={() => onSelectTab('master_sheet')} icon={FileText} label="Master Sheet (Veh/DR)" active={activeTab === 'master_sheet'} />
              <RibbonBtn onClick={() => onSelectTab('row_wise')} icon={Table2} label="Row-Wise Demand" active={activeTab === 'row_wise'} />
              <RibbonBtn onClick={() => onSelectTab('all_merged')} icon={Layers} label="All Merged" active={activeTab === 'all_merged'} />
              <RibbonBtn onClick={() => onSelectTab('all_individual')} icon={Layers} label="All Individual" active={activeTab === 'all_individual'} />
              <div className="h-5 w-px bg-[#d4d4d4] mx-0.5" />
              <RibbonBtn onClick={onOpenSkippedOrders} icon={ClipboardList} label="Skipped Orders" tone="amber" />
              <RibbonBtn onClick={() => onSelectTab('self_builder')} icon={Grid3X3} label="Self-Builder Studio" active={activeTab === 'self_builder'} />
            </>
          )}

          {ribbonTab === 'sap' && (
            <>
              {onOpenRemoteBot && (
                <RibbonBtn
                  onClick={onOpenRemoteBot}
                  icon={Bot}
                  label="Remote SAP Bot"
                  tone={remoteBotRunning || remotePcOnline ? 'green' : 'purple'}
                  active={remoteBotRunning}
                />
              )}
              <RibbonBtn onClick={onOpenMultiSapDrop} icon={Layers} label="Multi-Drop SAP" tone="blue" />
              <RibbonBtn onClick={() => onSelectTab('vl06o_reco')} icon={FileSpreadsheet} label="VL06O Reco Tab" active={activeTab === 'vl06o_reco'} tone="green" />
              {lastSapRecoSnapshot && (
                <RibbonBtn
                  onClick={onOpenVl06oSnapshot}
                  icon={ShieldCheck}
                  label="Last VL06O Result"
                  badge={lastSapRecoSnapshot.result.mismatches.length}
                  tone={lastSapRecoSnapshot.result.mismatches.length > 0 ? 'rose' : 'green'}
                />
              )}
              <RibbonBtn onClick={() => onSelectTab('sap_punch')} icon={ClipboardList} label="SAP Punch List" active={activeTab === 'sap_punch'} />
              <RibbonBtn onClick={onOpenBulkObd} icon={CheckCircle2} label="Bulk OBD Punch" tone="blue" />
              <div className="h-5 w-px bg-[#d4d4d4] mx-0.5" />
              <RibbonBtn
                onClick={onOpenWatchFolder}
                icon={FolderSync}
                label={watchActive ? 'Watch Folder: LIVE' : 'Watch Folder'}
                active={watchActive}
                tone="green"
              />
              <RibbonBtn
                onClick={onToggleSapStrip}
                icon={ClipboardList}
                label="Floating SAP Strip"
                active={showSapStrip}
              />
            </>
          )}

          {ribbonTab === 'reports' && (
            <>
              <RibbonBtn onClick={() => onSelectTab('ops_radar')} icon={TrendingUp} label="Ops Radar & MIS (360°)" active={activeTab === 'ops_radar'} tone="green" />
              <RibbonBtn onClick={() => onSelectTab('dispatch_register')} icon={BarChart3} label="Dispatch Register" active={activeTab === 'dispatch_register'} />
              <RibbonBtn onClick={() => onSelectTab('product_tally')} icon={Package} label="Product Tally" active={activeTab === 'product_tally'} />
              <RibbonBtn onClick={() => onSelectTab('daily_summary')} icon={FileSpreadsheet} label="Daily Summary" active={activeTab === 'daily_summary'} />
              <RibbonBtn onClick={() => onSelectTab('freight_ledger')} icon={Receipt} label="Freight & Billing" active={activeTab === 'freight_ledger'} />
              <RibbonBtn onClick={() => onSelectTab('loading_floor')} icon={CheckCircle2} label="Loading Floor" active={activeTab === 'loading_floor'} />
              <RibbonBtn onClick={() => onSelectTab('loading_sequence')} icon={Layers} label="Bay Sequence" active={activeTab === 'loading_sequence'} />
              <div className="h-5 w-px bg-[#d4d4d4] mx-0.5" />
              <RibbonBtn
                onClick={onOpenDailyAudit}
                icon={ShieldCheck}
                label="Daily Audit"
                badge={auditIssueCount}
                tone={hasAuditError ? 'rose' : 'green'}
              />
            </>
          )}

          {ribbonTab === 'tools' && (
            <>
              <RibbonBtn onClick={onOpenDeliveryBilling} icon={FileText} label="Challan & Billing" tone="blue" />
              <RibbonBtn onClick={onOpenBrandStamp} icon={Stamp} label="Brand, Stamp & Sign" tone="purple" />
              <RibbonBtn onClick={onOpenEodWizard} icon={CheckCircle2} label="EOD Closing Wizard" tone="green" />
              <RibbonBtn onClick={onOpenExcelMacro} icon={Code2} label="Excel + VBA Kit" tone="green" />
              <div className="h-5 w-px bg-[#d4d4d4] mx-0.5" />
              <RibbonBtn onClick={onOpenQrScanner} icon={ScanLine} label="Scan QR" />
              <RibbonBtn onClick={onToggleCalcWidget} icon={Calculator} label="Freight Calc" active={showCalcWidget} />
              <RibbonBtn onClick={onOpenGlobalSearch} icon={Search} label="Quick Search [Ctrl+K]" />
              <RibbonBtn onClick={onOpenSpotlight} icon={Command} label="Spotlight" />
              <div className="h-5 w-px bg-[#d4d4d4] mx-0.5" />
              <RibbonBtn
                onClick={onOpenSupervisorPin}
                icon={ShieldCheck}
                label={hasActiveSupervisorPin ? 'PIN Guard: ON' : 'PIN Guard'}
                active={hasActiveSupervisorPin}
              />
              <RibbonBtn onClick={onOpenAdminModal} icon={ShieldAlert} label="Admin & Health" tone="purple" />
              <RibbonBtn onClick={onOpenShortcuts} icon={QrCode} label="Shortcuts [F1]" />
            </>
          )}

          {ribbonTab === 'view' && (
            <>
              <RibbonBtn onClick={onExitExcelMode} icon={LayoutGrid} label="Switch to Standard UI" tone="green" />
              {onSwitchToSapMode && (
                <RibbonBtn onClick={onSwitchToSapMode} icon={Command} label="SAP Latest Look [F8]" tone="blue" />
              )}
              {onSwitchToOsMode && (
                <RibbonBtn onClick={onSwitchToOsMode} icon={LayoutGrid} label="OS Desktop View [Ctrl+Alt+O]" tone="blue" />
              )}
              {onApplyLaptopComfort && (
                <RibbonBtn onClick={onApplyLaptopComfort} icon={SlidersHorizontal} label="Laptop Comfort [Ctrl+Alt+7]" tone="blue" />
              )}
              <RibbonBtn
                onClick={onToggleDensity}
                icon={Grid3X3}
                label={`Grid Density: ${tableDensity === 'compact' ? 'Compact' : 'Comfortable'}`}
                active={tableDensity === 'compact'}
              />
              {onChangeSheetLayoutPrefs && (
                <>
                  <div className="h-5 w-px bg-[#d4d4d4] mx-0.5" />
                  <div className="inline-flex items-center gap-1 border border-[#d4d4d4] bg-[#f8f9fa] rounded-[2px] px-1.5 py-0.5 text-[11px]">
                    <span className="font-semibold text-[#374151]">Row Ht:</span>
                    <input
                      type="range"
                      min={19}
                      max={48}
                      step={1}
                      value={sheetLayoutPrefs.rowHeightPx}
                      onChange={(e) =>
                        onChangeSheetLayoutPrefs({
                          ...sheetLayoutPrefs,
                          rowHeightPx: Number(e.target.value) || 26,
                        })
                      }
                      className="w-20 accent-[#217346] cursor-pointer"
                    />
                    <span className="font-mono-num font-bold text-[#145331] w-8 text-right">
                      {sheetLayoutPrefs.rowHeightPx}px
                    </span>
                  </div>
                  <div className="inline-flex items-center gap-1 border border-[#d4d4d4] bg-[#f8f9fa] rounded-[2px] px-1.5 py-0.5 text-[11px]">
                    <span className="font-semibold text-[#374151]">Col Pad:</span>
                    <input
                      type="range"
                      min={3}
                      max={15}
                      step={1}
                      value={sheetLayoutPrefs.colPaddingPx}
                      onChange={(e) =>
                        onChangeSheetLayoutPrefs({
                          ...sheetLayoutPrefs,
                          colPaddingPx: Number(e.target.value) || 7,
                        })
                      }
                      className="w-16 accent-[#217346] cursor-pointer"
                    />
                    <span className="font-mono-num font-bold text-[#145331] w-7 text-right">
                      {sheetLayoutPrefs.colPaddingPx}px
                    </span>
                  </div>
                  {onChangeDefaultBoxMaxHeightPx && (
                    <div
                      title="Global Table Container Scroll Box Height (ya kisi bhi table box bottom border ko drag karein)"
                      className="inline-flex items-center gap-0.5 border border-[#d4d4d4] bg-[#f8f9fa] rounded-[2px] p-0.5 text-[10.5px]"
                    >
                      <span className="font-semibold text-[#374151] px-1">Box Ht:</span>
                      {[
                        { label: 'Auto', px: 0 },
                        { label: '280', px: 280 },
                        { label: '420', px: 420 },
                        { label: '600', px: 600 },
                      ].map((b) => (
                        <button
                          key={b.label}
                          type="button"
                          onClick={() => onChangeDefaultBoxMaxHeightPx(b.px)}
                          className={`px-1.5 py-0.5 rounded-[1px] font-semibold ${
                            defaultBoxMaxHeightPx === b.px
                              ? 'bg-[#217346] text-white'
                              : 'text-[#374151] hover:bg-[#e5e7eb]'
                          }`}
                        >
                          {b.label}
                        </button>
                      ))}
                    </div>
                  )}
                  {onResetExcelGridSizing && (
                    <RibbonBtn
                      onClick={onResetExcelGridSizing}
                      icon={RotateCcw}
                      label="Auto-Fit All Cols/Rows"
                      badge={customResizedColCount > 0 ? customResizedColCount : undefined}
                      tone="amber"
                    />
                  )}
                </>
              )}
              <RibbonBtn onClick={() => onAdjustZoom(-5)} icon={ZoomOut} label="Zoom −" />
              <RibbonBtn onClick={onResetZoom100} icon={Minimize2} label={`Zoom ${uiScalePct}% (Reset 100%)`} />
              <RibbonBtn onClick={() => onAdjustZoom(5)} icon={ZoomIn} label="Zoom +" />
              <div className="h-5 w-px bg-[#d4d4d4] mx-0.5" />
              <RibbonBtn onClick={onToggleFocusMode} icon={Focus} label={focusMode ? 'Exit Focus' : 'Focus Mode'} active={focusMode} />
              <RibbonBtn onClick={onOpenThemeModal} icon={Palette} label="Themes & Display Size" />
              <RibbonBtn
                onClick={onToggleRibbonCollapsed}
                icon={Maximize2}
                label="Auto-Hide Ribbon"
              />
            </>
          )}
        </div>
      )}

      {/* Row 4: Authentic Excel Formula Bar (Name Box + Sheet Switcher + fx Bar) */}
      <div className="bg-white border-b border-[#bfbfbf] px-2 lg:px-3.5 py-1 flex items-center gap-1.5 text-xs">
        <div
          title="Active Cell Coordinate (Click any table cell or input to inspect)"
          className="w-20 sm:w-24 shrink-0 px-2 py-0.5 bg-white border border-[#d4d4d4] rounded-[2px] font-mono-num text-[11px] font-semibold text-[#1f2937] text-center truncate"
        >
          {focusedCell.ref || 'A1'}
        </div>

        <select
          value={activeTab}
          onChange={(e) => onSelectTab(e.target.value as SheetTabId)}
          title="Jump to any Workbook Sheet"
          className="w-36 sm:w-48 shrink-0 px-1.5 py-0.5 bg-[#f8f9fa] border border-[#d4d4d4] rounded-[2px] text-[11px] font-semibold text-[#145331]"
        >
          {navItems.map((item) => (
            <option key={item.id} value={item.id}>
              {item.sheetCode} ({item.label})
            </option>
          ))}
        </select>

        <div className="px-2 py-0.5 border-x border-[#e5e7eb] text-[#4b5563] font-serif italic font-bold text-[12px] shrink-0">
          fx
        </div>

        <input
          type="text"
          readOnly
          value={formulaDisplay}
          aria-label="Excel Formula Bar"
          className="flex-1 min-w-0 px-2 py-0.5 bg-white border border-[#e5e7eb] rounded-[2px] font-mono-num text-[11.5px] text-[#111827] focus:outline-none focus:border-[#217346]"
        />

        <button
          type="button"
          onClick={() => void copyTextToClipboard(focusedCell.value || formulaDisplay, 'Formula Bar Value')}
          title="Copy Formula / Cell Value"
          className="inline-flex items-center gap-1 px-2 py-0.5 text-[11px] font-medium text-[#374151] bg-[#f3f2f1] hover:bg-[#e5e7eb] border border-[#d4d4d4] rounded-[2px] shrink-0"
        >
          <Copy className="w-3 h-3" />
          <span className="hidden sm:inline">Copy</span>
        </button>
      </div>
    </header>
  );
};

interface ExcelBottomSheetBarProps {
  navItems: ExcelSheetNavItem[];
  activeTab: SheetTabId;
  activeSheetMeta: ExcelSheetNavItem;
  onSelectTab: (tabId: SheetTabId) => void;
  getTabCountLabel: (tabId: SheetTabId) => string;
  onOpenQuickPopup: () => void;
  deskMode: DeskMode;
  distinctDemandCount: number;
  pendingRowCount: number;
  focusedCell: ExcelFocusedCellInfo;
  tableDensity: TableDensityMode;
  onToggleDensity: () => void;
  uiScalePct: number;
  onAdjustZoom: (delta: number) => void;
  onResetZoom100: () => void;
  onExitExcelMode: () => void;
  onSwitchToSapMode?: () => void;
  onSwitchToOsMode?: () => void;
  onSwitchToAppleOsMode?: () => void;
  onSwitchToColorOsMode?: () => void;
  onSwitchToWindowsOsMode?: () => void;
}

export const ExcelBottomSheetBar: React.FC<ExcelBottomSheetBarProps> = ({
  navItems,
  activeTab,
  activeSheetMeta,
  onSelectTab,
  getTabCountLabel,
  onOpenQuickPopup,
  deskMode,
  distinctDemandCount,
  pendingRowCount,
  focusedCell,
  tableDensity,
  onToggleDensity,
  uiScalePct,
  onAdjustZoom,
  onResetZoom100,
  onExitExcelMode,
  onSwitchToSapMode,
  onSwitchToOsMode,
  onSwitchToAppleOsMode,
  onSwitchToColorOsMode,
  onSwitchToWindowsOsMode,
}) => {
  const tabsScrollRef = useRef<HTMLDivElement | null>(null);
  const [showSheetListMenu, setShowSheetListMenu] = useState(false);

  const scrollTabsBy = (dx: number) => {
    tabsScrollRef.current?.scrollBy({ left: dx, behavior: 'smooth' });
  };

  return (
    <footer className="no-print gd-excel-bottom sticky bottom-0 z-30 w-full max-w-full select-none">
      {/* Row 1: Bottom Excel Worksheet Tabs */}
      <div className="bg-[#e6e6e6] border-t border-[#bfbfbf] px-1.5 flex items-end gap-1 min-h-[30px] relative">
        <div className="flex items-center gap-0.5 py-1 pr-1 border-r border-[#c6c6c6] shrink-0">
          <button
            type="button"
            onClick={() => scrollTabsBy(-240)}
            title="Scroll Worksheet Tabs Left"
            className="p-0.5 text-[#4b5563] hover:bg-[#d4d4d4] rounded-[2px]"
          >
            <ChevronLeft className="w-3.5 h-3.5" />
          </button>
          <button
            type="button"
            onClick={() => scrollTabsBy(240)}
            title="Scroll Worksheet Tabs Right"
            className="p-0.5 text-[#4b5563] hover:bg-[#d4d4d4] rounded-[2px]"
          >
            <ChevronRight className="w-3.5 h-3.5" />
          </button>
          <button
            type="button"
            onClick={() => setShowSheetListMenu((v) => !v)}
            title="All Sheets Navigator"
            className="px-1 py-0.5 text-[10px] font-bold text-[#374151] hover:bg-[#d4d4d4] rounded-[2px]"
          >
            ☰
          </button>
        </div>

        {showSheetListMenu && (
          <div className="absolute bottom-9 left-2 z-50 w-64 max-h-72 overflow-y-auto bg-white border border-[#bfbfbf] shadow-xl rounded-[2px] py-1 text-xs">
            <div className="px-2.5 py-1 font-bold text-[#145331] border-b border-[#e5e7eb] flex items-center justify-between">
              <span>Activate Workbook Sheet</span>
              <button
                type="button"
                onClick={() => setShowSheetListMenu(false)}
                className="text-slate-400 hover:text-slate-700"
              >
                ✕
              </button>
            </div>
            {navItems.map((item) => {
              const cnt = getTabCountLabel(item.id);
              return (
                <button
                  key={item.id}
                  type="button"
                  onClick={() => {
                    onSelectTab(item.id);
                    setShowSheetListMenu(false);
                  }}
                  className={`w-full px-2.5 py-1.5 text-left flex items-center justify-between hover:bg-[#eaf4ee] ${
                    activeTab === item.id ? 'bg-[#d9eadf] font-bold text-[#145331]' : 'text-[#1f2937]'
                  }`}
                >
                  <span className="truncate">{item.sheetCode}</span>
                  <span className="font-mono-num text-[10px] text-slate-500">
                    {cnt || item.shortcut}
                  </span>
                </button>
              );
            })}
          </div>
        )}

        <div
          ref={tabsScrollRef}
          className="flex-1 min-w-0 flex items-end gap-0.5 overflow-x-auto no-scrollbar pt-0.5"
        >
          {navItems.map((item) => {
            const isActive = activeTab === item.id;
            const countLabel = getTabCountLabel(item.id);
            const accentColor = SHEET_TAB_COLORS[item.id] || '#217346';
            return (
              <button
                key={item.id}
                type="button"
                title={`${item.label} [${item.shortcut}]`}
                onClick={() => onSelectTab(item.id)}
                className={`relative px-2.5 py-1 text-[11px] whitespace-nowrap shrink-0 border-x border-t transition-colors flex items-center gap-1.5 ${
                  isActive
                    ? 'bg-white text-[#217346] font-bold border-[#bfbfbf] z-10 -mb-px pb-1.5'
                    : 'bg-[#ededed] text-[#374151] border-[#d0d0d0] hover:bg-[#f7f7f7] font-medium'
                }`}
                style={{
                  borderBottom: isActive ? `2.5px solid ${accentColor}` : `2px solid ${accentColor}55`,
                }}
              >
                <span>{item.sheetCode}</span>
                {countLabel && (
                  <span className="font-mono-num text-[9.5px] text-[#4b5563] opacity-85">
                    ({countLabel})
                  </span>
                )}
              </button>
            );
          })}
          <button
            type="button"
            onClick={onOpenQuickPopup}
            title="New Truck Demand [F4]"
            className="ml-1 mb-0.5 p-1 rounded-full bg-[#d9d9d9] hover:bg-[#c6c6c6] text-[#1f2937] shrink-0"
          >
            <Plus className="w-3 h-3" />
          </button>
        </div>
      </div>

      {/* Row 2: Excel Green Bottom Status Bar */}
      <div className="bg-[#217346] text-white px-2.5 lg:px-3.5 py-0.5 flex flex-wrap items-center justify-between gap-2 text-[11px] min-h-[24px]">
        <div className="flex flex-wrap items-center gap-2 font-mono-num min-w-0">
          <span className="font-bold tracking-wide">READY</span>
          <span className="opacity-50">|</span>
          <span className="truncate">Sheet: {activeSheetMeta.sheetCode}</span>
          <span className="opacity-50 hidden sm:inline">|</span>
          <span className="hidden sm:inline">Desk: {deskMode}</span>
          <span className="opacity-50 hidden md:inline">|</span>
          <span className="hidden md:inline">Demands: {distinctDemandCount}</span>
          <span className="opacity-50 hidden md:inline">|</span>
          <span className="hidden md:inline">Pending SOs: {pendingRowCount}</span>
          {focusedCell.value && (
            <>
              <span className="opacity-50 hidden lg:inline">|</span>
              <span className="hidden lg:inline truncate max-w-[260px]">
                {focusedCell.ref}: {focusedCell.value}
              </span>
            </>
          )}
        </div>

        <div className="flex items-center gap-2 shrink-0">
          <button
            type="button"
            onClick={onToggleDensity}
            title="Toggle Grid Row Density (Compact / Normal)"
            className="px-1.5 py-0 rounded-[2px] hover:bg-white/15 font-medium whitespace-nowrap"
          >
            {tableDensity === 'compact' ? 'Dense Grid' : 'Normal Grid'}
          </button>

          <div className="inline-flex items-center gap-1 border-l border-white/25 pl-2">
            <button
              type="button"
              onClick={() => onAdjustZoom(-5)}
              title="Zoom Out"
              className="p-0.5 hover:bg-white/15 rounded-[2px]"
            >
              <ZoomOut className="w-3 h-3" />
            </button>
            <button
              type="button"
              onClick={onResetZoom100}
              title="Reset Zoom to 100%"
              className="font-mono-num px-1 hover:bg-white/15 rounded-[2px]"
            >
              {uiScalePct}%
            </button>
            <button
              type="button"
              onClick={() => onAdjustZoom(5)}
              title="Zoom In"
              className="p-0.5 hover:bg-white/15 rounded-[2px]"
            >
              <ZoomIn className="w-3 h-3" />
            </button>
          </div>

          {onSwitchToSapMode && (
            <button
              type="button"
              onClick={onSwitchToSapMode}
              title="Switch to Latest SAP Fiori Mode [F8]"
              className="hidden md:inline-flex items-center gap-1 px-2 py-0 bg-[#0070f2] hover:bg-[#0057c2] rounded-[2px] font-semibold whitespace-nowrap"
            >
              <Command className="w-3 h-3" />
              <span>SAP Latest</span>
            </button>
          )}
          {onSwitchToAppleOsMode && (
            <button
              type="button"
              onClick={onSwitchToAppleOsMode}
              title="Switch to Apple macOS Look View"
              className="hidden md:inline-flex items-center gap-1 px-2 py-0 bg-[#007aff] hover:bg-[#0062cc] rounded-[2px] font-semibold whitespace-nowrap"
            >
              <span>Apple OS</span>
            </button>
          )}
          {onSwitchToColorOsMode && (
            <button
              type="button"
              onClick={onSwitchToColorOsMode}
              title="Switch to ColorOS Aquamorphic View"
              className="hidden md:inline-flex items-center gap-1 px-2 py-0 bg-[#00a884] hover:bg-[#008a6c] rounded-[2px] font-semibold whitespace-nowrap"
            >
              <span>ColorOS</span>
            </button>
          )}
          {onSwitchToWindowsOsMode && (
            <button
              type="button"
              onClick={onSwitchToWindowsOsMode}
              title="Switch to Windows 11 Pro Desktop View"
              className="hidden md:inline-flex items-center gap-1 px-2 py-0 bg-[#0078d4] hover:bg-[#005a9e] rounded-[2px] font-semibold whitespace-nowrap"
            >
              <span>Win 11</span>
            </button>
          )}
          {onSwitchToOsMode && !onSwitchToAppleOsMode && (
            <button
              type="button"
              onClick={onSwitchToOsMode}
              title="Switch to GaadiOS Desktop Mode [Ctrl+Alt+O]"
              className="hidden md:inline-flex items-center gap-1 px-2 py-0 bg-slate-900 hover:bg-slate-800 rounded-[2px] font-semibold whitespace-nowrap"
            >
              <LayoutGrid className="w-3 h-3 text-sky-300" />
              <span>OS View</span>
            </button>
          )}
          <button
            type="button"
            onClick={onExitExcelMode}
            title="Exit Excel Mode back to Standard App UI [Ctrl+Alt+X]"
            className="hidden sm:inline-flex items-center gap-1 px-2 py-0 bg-white/15 hover:bg-white/25 rounded-[2px] font-semibold whitespace-nowrap"
          >
            <History className="w-3 h-3" />
            <span>Standard View</span>
          </button>
        </div>
      </div>
    </footer>
  );
};

const EXCEL_SHEET_COLUMNS = ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L'] as const;
const EXCEL_RULER_ROWS = Array.from({ length: 75 }, (_, i) => i + 1);

export const ExcelSheetCanvasFrame: React.FC<{
  activeCellRef?: string;
  activeTab: SheetTabId;
  layoutPrefs: ExcelSheetLayoutPrefs;
  onChangeLayoutPrefs: (next: ExcelSheetLayoutPrefs) => void;
  tableColWidths: ExcelTableColWidthMap;
  onUpdateTableColWidths: (next: ExcelTableColWidthMap) => void;
  tableBoxHeights: TableBoxHeightMap;
  onUpdateTableBoxHeights: (next: TableBoxHeightMap) => void;
  defaultBoxMaxHeightPx: number;
  onResetAllGridSizing?: () => void;
  children: React.ReactNode;
}> = ({
  activeCellRef = 'A1',
  activeTab,
  layoutPrefs,
  onChangeLayoutPrefs,
  tableColWidths,
  onUpdateTableColWidths,
  tableBoxHeights,
  onUpdateTableBoxHeights,
  defaultBoxMaxHeightPx,
  onResetAllGridSizing,
  children,
}) => {
  const colMatch = (activeCellRef || '').match(/^([A-Z]+)/i);
  const activeColLetter = (colMatch?.[1] || 'A').toUpperCase();
  const rowMatch = (activeCellRef || '').match(/(\d+)$/);
  const activeRowNum = rowMatch ? Number(rowMatch[1]) : 1;

  const activeSheetCustomCols = Object.entries(tableColWidths)
    .filter(([k]) => k.startsWith(`${activeTab}::`))
    .reduce((sum, [, cols]) => sum + Object.keys(cols).length, 0);
  const activeSheetCustomBoxes = Object.keys(tableBoxHeights).filter((k) =>
    k.startsWith(`${activeTab}::`)
  ).length;
  const totalCustomSheetTweaks = activeSheetCustomCols + activeSheetCustomBoxes;

  return (
    <div className="w-full max-w-full border border-[#bfbfbf] bg-[#f2f2f2] flex flex-col relative">
      {/* Global Excel Sheet Column Letter Bar (A | B | C | ... | L) + Live Resize Hint */}
      <div className="no-print hidden sm:flex items-stretch bg-[#f3f2f1] border-b border-[#a6a6a6] select-none">
        <div
          title="Select All Worksheet Cells · Kisi bhi table column/row/box border ko drag karke resize karein"
          className="w-7 shrink-0 border-r border-[#a6a6a6] flex items-end justify-end pr-1 pb-0.5 bg-[#e6e6e6]"
        >
          <span className="inline-block w-0 h-0 border-b-[7px] border-l-[7px] border-b-[#9ca3af] border-l-transparent" />
        </div>
        <div className="flex-1 grid grid-cols-12 min-w-0">
          {EXCEL_SHEET_COLUMNS.map((col) => {
            const isHot = activeColLetter === col;
            return (
              <div
                key={col}
                className={`px-1 py-0.5 text-center font-mono-num text-[10.5px] border-r last:border-r-0 border-[#c6c6c6] transition-colors ${
                  isHot
                    ? 'bg-[#d9eadf] text-[#145331] font-bold border-b-2 border-b-[#217346]'
                    : 'text-[#323130] font-semibold'
                }`}
              >
                {col}
              </div>
            );
          })}
        </div>
        {(totalCustomSheetTweaks > 0 ||
          layoutPrefs.rowHeightPx !== 26 ||
          defaultBoxMaxHeightPx > 0) &&
          onResetAllGridSizing && (
            <button
              type="button"
              onClick={onResetAllGridSizing}
              title="Reset custom dragged column widths, box heights & row height for this sheet"
              className="px-2 py-0.5 text-[10px] font-semibold bg-[#eaf4ee] hover:bg-[#d9eadf] text-[#145331] border-l border-[#a6a6a6] whitespace-nowrap shrink-0"
            >
              Auto-Fit ({totalCustomSheetTweaks} custom · {layoutPrefs.rowHeightPx}px)
            </button>
          )}
      </div>

      {/* Left Row Number Ruler + Active Sheet Content */}
      <div className="relative flex-1 min-w-0 sm:pl-7">
        <div
          aria-hidden="true"
          className="no-print hidden sm:flex flex-col absolute inset-y-0 left-0 w-7 bg-[#f3f2f1] border-r border-[#a6a6a6] overflow-hidden select-none pointer-events-none"
        >
          {EXCEL_RULER_ROWS.map((rn) => {
            const isRowHot = activeRowNum === rn;
            return (
              <div
                key={rn}
                style={{ height: `${layoutPrefs.rowHeightPx}px` }}
                className={`shrink-0 flex items-center justify-center font-mono-num text-[10px] border-b border-[#d4d4d4] ${
                  isRowHot
                    ? 'bg-[#d9eadf] text-[#145331] font-bold border-r-2 border-r-[#217346]'
                    : 'text-[#605e5c]'
                }`}
              >
                {rn}
              </div>
            );
          })}
        </div>
        <UniversalGridFlexSurface
          activeTab={activeTab}
          excelMode={true}
          layoutPrefs={layoutPrefs}
          hasCustomRowStyle={true}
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
    </div>
  );
};
