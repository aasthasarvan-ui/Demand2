import React, { useMemo, useRef, useState } from 'react';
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
  Laptop,
  Layers,
  LayoutGrid,
  Maximize2,
  Minimize2,
  Monitor,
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
  Terminal,
  TrendingUp,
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
import { OfflineIndicator } from './PWAInstallControls';
import { SoundControlsPopover } from './VisualEffects';
import {
  ExcelFocusedCellInfo,
  ExcelSheetLayoutPrefs,
  ExcelSheetNavItem,
  ExcelTableColWidthMap,
} from './ExcelWorkbookChrome';
import {
  TableBoxHeightMap,
  UniversalGridFlexSurface,
} from './GridFlexSurface';
import { copyTextToClipboard } from '../utils/clipboard';

export type SapFloorplanTabId =
  | 'dispatch'
  | 'billing'
  | 'godown'
  | 'reports'
  | 'tools'
  | 'view';

export interface SapTCodeEntry {
  tcode: string;
  label: string;
  module: string;
  shortcut?: string;
  tabId?: SheetTabId;
  actionId?:
    | 'import_pending'
    | 'export_workbook'
    | 'quick_popup'
    | 'backup_modal'
    | 'daily_audit'
    | 'skipped_orders'
    | 'laptop_comfort'
    | 'excel_mode'
    | 'standard_mode'
    | 'sap_mode'
    | 'os_mode'
    | 'apple_os_mode'
    | 'color_os_mode'
    | 'windows_os_mode'
    | 'shortcuts_help';
}

export const SHEET_TO_SAP_TCODE: Record<SheetTabId, string> = {
  quick_input: 'ZQI01',
  route_planner: 'ZRP02',
  fg_pipeline: 'MB52',
  demand_view: 'VL01N',
  row_wise: 'VA05',
  all_merged: 'ZMRG',
  all_individual: 'ZIND',
  sap_punch: 'VL10B',
  vl06o_reco: 'VL06O',
  product_tally: 'MB51',
  partial_materials: 'CO09',
  dispatch_register: 'VF05N',
  loading_floor: 'VL02N',
  loading_sequence: 'ZSEQ',
  freight_ledger: 'VF04',
  ops_radar: 'MC.9',
  master_sheet: 'XD03',
  self_builder: 'SE80',
  demand_archive: 'VF05',
  daily_summary: 'ZDAY',
  remaining_balance: 'VA02',
  cleaned_data: 'VA05N',
};

export const SAP_TCODE_CATALOG: SapTCodeEntry[] = [
  { tcode: 'ZQI01', label: 'Quick Dispatch Entry Desk', module: 'SD', shortcut: 'Alt+1', tabId: 'quick_input' },
  { tcode: 'ZRP02', label: 'Route Allocation & FG Plan', module: 'LE', shortcut: 'Alt+2', tabId: 'route_planner' },
  { tcode: 'MB52', label: 'FG Warehouse Stock & Mill', module: 'MM', shortcut: 'Alt+3', tabId: 'fg_pipeline' },
  { tcode: 'VL01N', label: 'Outbound Demand Matrix', module: 'LE', shortcut: 'Alt+4', tabId: 'demand_view' },
  { tcode: 'VL10B', label: 'SAP OBD Punch Worklist', module: 'LE', shortcut: 'Alt+6', tabId: 'sap_punch' },
  { tcode: 'VL06O', label: 'OBD Delivery & Billing Reco', module: 'LE', shortcut: 'Alt+V', tabId: 'vl06o_reco' },
  { tcode: 'VA05N', label: 'Pending SAP Sales Orders', module: 'SD', shortcut: 'Alt+8', tabId: 'cleaned_data' },
  { tcode: 'VA05', label: 'Row-Wise Sales Orders', module: 'SD', shortcut: 'Alt+5', tabId: 'row_wise' },
  { tcode: 'VF05', label: 'Demand Archive Register', module: 'SD', shortcut: 'Alt+7', tabId: 'demand_archive' },
  { tcode: 'VL02N', label: 'Loading Floor & Gate Queue', module: 'WM', shortcut: 'Alt+9', tabId: 'loading_floor' },
  { tcode: 'ZSEQ', label: 'LIFO Bay Loading Sequence', module: 'WM', shortcut: 'Ctrl+Alt+J', tabId: 'loading_sequence' },
  { tcode: 'VF04', label: 'Freight & Billing Settlement', module: 'FI', shortcut: 'Alt+0', tabId: 'freight_ledger' },
  { tcode: 'MC.9', label: '360° Ops Radar & Analytics', module: 'BI', shortcut: 'Ctrl+Alt+8', tabId: 'ops_radar' },
  { tcode: 'XD03', label: 'Master Sheet (Veh / DR / AG)', module: 'MD', shortcut: 'Ctrl+Alt+V', tabId: 'master_sheet' },
  { tcode: 'MB51', label: 'Product Godown Dispatch Tally', module: 'MM', shortcut: 'Alt+⇧+P', tabId: 'product_tally' },
  { tcode: 'CO09', label: 'Partial & Short Materials', module: 'MM', shortcut: 'Alt+⇧+M', tabId: 'partial_materials' },
  { tcode: 'VF05N', label: 'Combined Dispatch Register', module: 'SD', shortcut: 'Alt+⇧+D', tabId: 'dispatch_register' },
  { tcode: 'ZMRG', label: 'All Demands Merged Sheet', module: 'SD', shortcut: 'Alt+⇧+G', tabId: 'all_merged' },
  { tcode: 'ZIND', label: 'All Demands Individual', module: 'SD', shortcut: 'Alt+⇧+I', tabId: 'all_individual' },
  { tcode: 'ZDAY', label: 'Daily Vehicle Summary', module: 'LE', shortcut: 'Alt+Y', tabId: 'daily_summary' },
  { tcode: 'VA02', label: 'Remaining Open Balance', module: 'SD', shortcut: 'Alt+R', tabId: 'remaining_balance' },
  { tcode: 'SE80', label: 'Self-Builder Studio', module: 'BASIS', shortcut: 'Ctrl+Alt+U', tabId: 'self_builder' },
  { tcode: 'VA01', label: 'Import Pending SAP Excel', module: 'ACT', shortcut: 'Alt+I', actionId: 'import_pending' },
  { tcode: 'ZEXP', label: 'Export Multi-Sheet .xlsx', module: 'ACT', shortcut: 'Alt+E', actionId: 'export_workbook' },
  { tcode: 'ZPOP', label: 'Quick Input Popup Window', module: 'ACT', shortcut: 'F4', actionId: 'quick_popup' },
  { tcode: 'ZSKP', label: 'Fast Skipped Orders Drawer', module: 'ACT', shortcut: 'Ctrl+Alt+S', actionId: 'skipped_orders' },
  { tcode: 'ZAUD', label: 'Daily Audit Monitor', module: 'ACT', actionId: 'daily_audit' },
  { tcode: 'ZBAK', label: 'Archive Snapshots & JSON', module: 'ACT', shortcut: 'Alt+B', actionId: 'backup_modal' },
  { tcode: 'ZFIT', label: 'Laptop Comfort Fit (1366px)', module: 'UI', shortcut: 'Ctrl+Alt+7', actionId: 'laptop_comfort' },
  { tcode: 'EXCEL', label: 'Switch to Excel Mode', module: 'UI', shortcut: 'Ctrl+Alt+X', actionId: 'excel_mode' },
  { tcode: 'STD', label: 'Switch to Standard App UI', module: 'UI', shortcut: 'F8', actionId: 'standard_mode' },
  { tcode: 'SAP', label: 'Switch to SAP Fiori Horizon Mode', module: 'UI', shortcut: 'F8', actionId: 'sap_mode' },
  { tcode: 'OS', label: 'Switch to GaadiOS Desktop Mode', module: 'UI', shortcut: 'Ctrl+Alt+O', actionId: 'os_mode' },
  { tcode: 'APPLE', label: 'Switch to Apple macOS View', module: 'UI', actionId: 'apple_os_mode' },
  { tcode: 'COLOROS', label: 'Switch to ColorOS Aquamorphic View', module: 'UI', actionId: 'color_os_mode' },
  { tcode: 'WIN11', label: 'Switch to Windows 11 Pro View', module: 'UI', actionId: 'windows_os_mode' },
  { tcode: 'HELP', label: 'Complete Keyboard Shortcuts', module: 'UI', shortcut: 'F1', actionId: 'shortcuts_help' },
];

export interface SapTopShellBarProps {
  appBrandTitle: string;
  activeTab: SheetTabId;
  activeSheetMeta: ExcelSheetNavItem;
  navItems: ExcelSheetNavItem[];
  onSelectTab: (tabId: SheetTabId) => void;
  floorplanTab: SapFloorplanTabId;
  onChangeFloorplanTab: (tab: SapFloorplanTabId) => void;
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
  focusMode: boolean;
  showSapStrip: boolean;
  showCalcWidget: boolean;
  isDemoData: boolean;
  colorCounter: number;
  onExitSapMode: () => void;
  onSwitchToExcelMode: () => void;
  onSwitchToOsMode?: () => void;
  onSwitchToAppleOsMode?: () => void;
  onSwitchToColorOsMode?: () => void;
  onSwitchToWindowsOsMode?: () => void;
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
  sheetLayoutPrefs?: ExcelSheetLayoutPrefs;
  onChangeSheetLayoutPrefs?: (next: ExcelSheetLayoutPrefs) => void;
  onResetGridSizing?: () => void;
  customResizedColCount?: number;
  defaultBoxMaxHeightPx?: number;
  onChangeDefaultBoxMaxHeightPx?: (px: number) => void;
  onNotifyInvalidTCode?: (code: string) => void;
  canGoBack?: boolean;
  onGoBack?: () => void;
  onOpenRemoteBot?: () => void;
  remoteBotRunning?: boolean;
  remotePcOnline?: boolean;
}

const SAP_FLOORPLAN_TABS: Array<{ id: SapFloorplanTabId; label: string }> = [
  { id: 'dispatch', label: 'Dispatch Entry' },
  { id: 'billing', label: 'SD / VL01N & VL06O' },
  { id: 'godown', label: 'WM / Godown & Gate' },
  { id: 'reports', label: 'MIS & Analytics' },
  { id: 'tools', label: 'Basis & Tools' },
  { id: 'view', label: 'View & Laptop Fit' },
];

export const SapTopShellBar: React.FC<SapTopShellBarProps> = ({
  appBrandTitle,
  activeTab,
  activeSheetMeta,
  onSelectTab,
  floorplanTab,
  onChangeFloorplanTab,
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
  onExitSapMode,
  onSwitchToExcelMode,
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
  sheetLayoutPrefs,
  onChangeSheetLayoutPrefs,
  onResetGridSizing,
  customResizedColCount = 0,
  defaultBoxMaxHeightPx = 0,
  onChangeDefaultBoxMaxHeightPx,
  onNotifyInvalidTCode,
  canGoBack = false,
  onGoBack,
  onOpenRemoteBot,
  remoteBotRunning = false,
  remotePcOnline = false,
}) => {
  const [tcodeQuery, setTcodeQuery] = useState('');
  const [tcodeOpen, setTcodeOpen] = useState(false);
  const [activeDropdownIdx, setActiveDropdownIdx] = useState(0);
  const currentTCode = SHEET_TO_SAP_TCODE[activeTab] || 'ZQI01';

  const matchingTCodes = useMemo(() => {
    const clean = tcodeQuery.trim().replace(/^\/[no]/i, '').toLowerCase();
    if (!clean) return SAP_TCODE_CATALOG.slice(0, 12);
    return SAP_TCODE_CATALOG.filter(
      (item) =>
        item.tcode.toLowerCase().includes(clean) ||
        item.label.toLowerCase().includes(clean) ||
        item.module.toLowerCase().includes(clean)
    ).slice(0, 12);
  }, [tcodeQuery]);

  const executeTCodeEntry = (entry: SapTCodeEntry) => {
    setTcodeOpen(false);
    setTcodeQuery('');
    setActiveDropdownIdx(0);
    if (entry.tabId) {
      onSelectTab(entry.tabId);
      return;
    }
    switch (entry.actionId) {
      case 'import_pending':
        onImportPending();
        break;
      case 'export_workbook':
        onExportWorkbook();
        break;
      case 'quick_popup':
        onOpenQuickPopup();
        break;
      case 'backup_modal':
        onOpenBackupModal();
        break;
      case 'daily_audit':
        onOpenDailyAudit();
        break;
      case 'skipped_orders':
        onOpenSkippedOrders();
        break;
      case 'laptop_comfort':
        onApplyLaptopComfort();
        break;
      case 'excel_mode':
        onSwitchToExcelMode();
        break;
      case 'standard_mode':
        onExitSapMode();
        break;
      case 'sap_mode':
        break;
      case 'os_mode':
        onSwitchToOsMode?.();
        break;
      case 'apple_os_mode':
        onSwitchToAppleOsMode?.();
        break;
      case 'color_os_mode':
        onSwitchToColorOsMode?.();
        break;
      case 'windows_os_mode':
        onSwitchToWindowsOsMode?.();
        break;
      case 'shortcuts_help':
        onOpenShortcuts();
        break;
      default:
        break;
    }
  };

  const handleTCodeSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    const cleaned = tcodeQuery.trim().replace(/^\/[no]/i, '').toUpperCase();
    if (cleaned) {
      const exact = SAP_TCODE_CATALOG.find((item) => item.tcode.toUpperCase() === cleaned);
      if (exact) {
        executeTCodeEntry(exact);
        return;
      }
      if (matchingTCodes.length > 0) {
        const picked = matchingTCodes[activeDropdownIdx] || matchingTCodes[0];
        executeTCodeEntry(picked);
        return;
      }
      onNotifyInvalidTCode?.(cleaned);
      return;
    }
    if (tcodeOpen && matchingTCodes[activeDropdownIdx]) {
      executeTCodeEntry(matchingTCodes[activeDropdownIdx]);
    }
  };

  const FioriBtn: React.FC<{
    onClick: () => void;
    icon: React.ComponentType<{ className?: string }>;
    label: string;
    title?: string;
    active?: boolean;
    tone?: 'default' | 'primary' | 'success' | 'warning' | 'danger' | 'neutral';
    badge?: string | number;
    disabled?: boolean;
  }> = ({ onClick, icon: Icon, label, title, active, tone = 'default', badge, disabled }) => {
    const toneClass = active
      ? 'bg-[#0070f2] text-white border-[#0057c2] font-semibold'
      : tone === 'primary'
      ? 'bg-[#ebf3ff] text-[#0057c2] border-[#b6d4fe] hover:bg-[#dbeafe] font-semibold'
      : tone === 'success'
      ? 'bg-[#edf7f1] text-[#18683a] border-[#b7dfc6] hover:bg-[#dcf2e4] font-semibold'
      : tone === 'warning'
      ? 'bg-[#fff8eb] text-[#8d4c05] border-[#fcd594] hover:bg-[#ffefd1] font-semibold'
      : tone === 'danger'
      ? 'bg-[#fff1f2] text-[#b91c1c] border-[#fecdd3] hover:bg-[#ffe4e6] font-semibold'
      : 'bg-white text-[#1d2d3e] border-[#d9e0e7] hover:bg-[#f5f6f7] hover:border-[#89919a]';

    return (
      <button
        type="button"
        onClick={onClick}
        disabled={disabled}
        title={title || label}
        className={`inline-flex items-center gap-1.5 px-2.5 py-1.5 text-[12px] border rounded-md transition-colors whitespace-nowrap shrink-0 disabled:opacity-45 ${toneClass}`}
      >
        <Icon className="w-3.5 h-3.5 shrink-0" />
        <span>{label}</span>
        {badge !== undefined && badge !== '' && (
          <span className="font-mono-num text-[10px] px-1.5 py-0 bg-black/10 rounded font-bold">
            {badge}
          </span>
        )}
      </button>
    );
  };

  return (
    <header className="no-print gd-sap-header sticky top-0 z-30 w-full max-w-full bg-white border-b border-[#d9e0e7] select-none">
      {/* Row 1: SAP S/4HANA Fiori Morning Horizon Shell Bar */}
      <div className="bg-[#1d2d3e] text-white px-2.5 lg:px-4 py-1.5 flex flex-wrap items-center justify-between gap-2 min-h-[42px]">
        <div className="flex items-center gap-2 min-w-0">
          {canGoBack && onGoBack && (
            <button
              type="button"
              onClick={onGoBack}
              title="Wapas pichhli screen par jayein"
              className="inline-flex items-center gap-1 px-2 py-1 rounded-md bg-white/15 hover:bg-white/25 text-white text-[11px] font-bold whitespace-nowrap shrink-0"
            >
              <ArrowLeft className="w-3.5 h-3.5" />
              <span>Back</span>
            </button>
          )}
          <div className="inline-flex items-center gap-2 pr-2.5 border-r border-white/20 shrink-0">
            <span className="px-1.5 py-0.5 bg-[#0070f2] text-white font-bold text-[10.5px] tracking-wide rounded">
              SAP
            </span>
            <span className="font-semibold text-xs tracking-tight text-white whitespace-nowrap">
              {appBrandTitle}
            </span>
            <button
              type="button"
              onClick={() => {
                const el = document.getElementById('gd-sap-tcode-input') as HTMLInputElement | null;
                el?.focus();
                el?.select();
                setTcodeOpen(true);
              }}
              title="Focus SAP T-Code Search Box [F9 or /]"
              className="hidden xl:inline font-mono-num text-[11px] px-1.5 py-0.5 rounded bg-white/10 hover:bg-white/20 text-[#a9c8f5] whitespace-nowrap transition-colors"
            >
              TA: {currentTCode}
            </button>
          </div>

          {/* Interactive SAP OK-Code / T-Code Command Field */}
          <form onSubmit={handleTCodeSubmit} className="relative flex items-center">
            <div className="flex items-center bg-[#283b4f] border border-white/20 focus-within:border-[#62a8ff] focus-within:bg-[#162332] rounded-md px-2 py-1 text-xs transition-colors">
              <Terminal className="w-3.5 h-3.5 text-[#7cc4ff] mr-1.5 shrink-0" />
              <input
                id="gd-sap-tcode-input"
                type="text"
                value={tcodeQuery}
                onFocus={() => {
                  setTcodeOpen(true);
                  setActiveDropdownIdx(0);
                }}
                onBlur={() => setTimeout(() => setTcodeOpen(false), 180)}
                onChange={(e) => {
                  setTcodeQuery(e.target.value);
                  setTcodeOpen(true);
                  setActiveDropdownIdx(0);
                }}
                onKeyDown={(e) => {
                  if (e.key === 'Escape') {
                    e.preventDefault();
                    setTcodeOpen(false);
                    (e.currentTarget as HTMLInputElement).blur();
                  } else if (e.key === 'ArrowDown') {
                    e.preventDefault();
                    setTcodeOpen(true);
                    if (matchingTCodes.length > 0) {
                      setActiveDropdownIdx((i) => (i + 1) % matchingTCodes.length);
                    }
                  } else if (e.key === 'ArrowUp') {
                    e.preventDefault();
                    setTcodeOpen(true);
                    if (matchingTCodes.length > 0) {
                      setActiveDropdownIdx((i) => (i - 1 + matchingTCodes.length) % matchingTCodes.length);
                    }
                  }
                }}
                placeholder={`T-Code (${currentTCode}) · /nVL06O [F9 or /]`}
                aria-label="SAP Transaction Code Command Box"
                className="w-44 sm:w-56 bg-transparent text-white placeholder-[#9db3c9] text-[11.5px] font-mono-num focus:outline-none"
              />
              <kbd className="hidden md:inline ml-1 px-1 py-0 text-[9.5px] font-mono-num bg-white/10 text-[#cbd9e6] rounded">
                F9 · /
              </kbd>
            </div>

            {tcodeOpen && (
              <div className="absolute left-0 top-full mt-1 w-80 max-h-80 overflow-y-auto bg-white text-[#1d2d3e] border border-[#d9e0e7] rounded-lg shadow-xl py-1.5 z-50 text-xs">
                <div className="px-3 py-1 border-b border-[#eff2f5] flex items-center justify-between text-[10.5px] font-bold text-[#556b82]">
                  <span>SAP TRANSACTIONS &amp; FAST LAUNCH</span>
                  <span className="font-mono-num">↑↓ · Enter</span>
                </div>
                {matchingTCodes.length === 0 ? (
                  <div className="px-3 py-2 text-[11px] text-[#556b82]">
                    Koi matching T-Code nahi mila — try ZQI01, VL01N, VL10B, VL06O, VA05N, MB52, VF04
                  </div>
                ) : (
                  matchingTCodes.map((item, idx) => (
                    <button
                      key={item.tcode}
                      type="button"
                      onMouseEnter={() => setActiveDropdownIdx(idx)}
                      onMouseDown={(ev) => {
                        ev.preventDefault();
                        executeTCodeEntry(item);
                      }}
                      className={`w-full px-3 py-1.5 text-left flex items-center justify-between gap-2 transition-colors ${
                        idx === activeDropdownIdx ? 'bg-[#e6f0ff]' : 'hover:bg-[#eff5ff]'
                      }`}
                    >
                      <div className="flex items-center gap-2 min-w-0">
                        <span className="font-mono-num font-bold text-[#0070f2] w-14 shrink-0">
                          {item.tcode}
                        </span>
                        <span className="truncate font-medium text-[#1d2d3e]">{item.label}</span>
                      </div>
                      <span className="font-mono-num text-[10px] text-[#556b82] shrink-0">
                        {item.shortcut || item.module}
                      </span>
                    </button>
                  ))
                )}
              </div>
            )}
          </form>

          {/* SAP GUI Standard Action Strip */}
          <div className="hidden md:flex items-center gap-1 shrink-0">
            <button
              type="button"
              onClick={hasActiveDemand ? onSaveDemand : onApplyAllAndSync}
              title={hasActiveDemand ? 'Post / Save Active Demand [Ctrl+S]' : 'Apply All & Sync [Alt+A]'}
              className="p-1.5 rounded-md hover:bg-white/15 text-white transition-colors"
            >
              <Save className="w-3.5 h-3.5" />
            </button>
            {undoSnapshots.length > 0 && (
              <button
                type="button"
                onClick={() => onUndoSnapshot(undoSnapshots[0].id)}
                title={`Undo: ${undoSnapshots[0].label}`}
                className="inline-flex items-center gap-0.5 px-1.5 py-1 rounded-md hover:bg-white/15 text-amber-200 text-[11px] font-mono-num transition-colors"
              >
                <Undo2Icon />
                <span>{undoSnapshots.length}</span>
              </button>
            )}
            <button
              type="button"
              onClick={onOpenSpotlight}
              title="SAP Global Finder / Spotlight [Ctrl+Space]"
              className="p-1.5 rounded-md hover:bg-white/15 text-white transition-colors"
            >
              <Search className="w-3.5 h-3.5" />
            </button>
            <button
              type="button"
              onClick={onPrintCurrent}
              title="Print Current Document [Ctrl+P]"
              className="p-1.5 rounded-md hover:bg-white/15 text-white transition-colors"
            >
              <Printer className="w-3.5 h-3.5" />
            </button>
            <button
              type="button"
              onClick={onOpenQuickPopup}
              title="Quick Demand Popup Window [F4]"
              className="inline-flex items-center gap-1 px-2.5 py-1 rounded-md bg-[#0070f2] hover:bg-[#0057c2] text-white text-[11.5px] font-semibold transition-colors whitespace-nowrap"
            >
              <Plus className="w-3.5 h-3.5" />
              <span>Quick Entry [F4]</span>
            </button>
          </div>
        </div>

        {/* Right Shell Controls: Laptop Comfort, Desk, User, Excel View, Standard View */}
        <div className="flex items-center gap-1.5 shrink-0">
          <div className="hidden lg:inline-flex items-center gap-1 bg-white/10 rounded-md px-1.5 py-0.5 text-white">
            <SoundControlsPopover />
            <OfflineIndicator />
          </div>

          <button
            type="button"
            onClick={onApplyLaptopComfort}
            title="1-Click Laptop Comfort Fit (1366px / 1440px comfortable buttons & tables) [Ctrl+Alt+7]"
            className="hidden sm:inline-flex items-center gap-1 px-2 py-1 rounded-md bg-white/10 hover:bg-white/20 text-[11px] font-semibold text-[#d2e5fc] whitespace-nowrap transition-colors"
          >
            <Laptop className="w-3.5 h-3.5" />
            <span>Laptop Fit</span>
          </button>

          <button
            type="button"
            onClick={onCycleDeskMode}
            title="Cycle Role Desk (BILLING / GODOWN / GATE) [Ctrl+Alt+K]"
            className="hidden sm:inline-flex items-center gap-1 px-2 py-1 rounded-md bg-white/10 hover:bg-white/20 text-[11px] font-semibold whitespace-nowrap transition-colors"
          >
            <span>Desk: {deskMode}</span>
          </button>

          <button
            type="button"
            onClick={onOpenAuthModal}
            title="SAP User Profile / Account"
            className="inline-flex items-center gap-1 px-2 py-1 rounded-md bg-white/10 hover:bg-white/20 text-[11px] font-semibold whitespace-nowrap transition-colors"
          >
            {userDisplayName ? (
              <UserCheck className="w-3.5 h-3.5 text-[#7cc4ff]" />
            ) : (
              <KeyRound className="w-3.5 h-3.5 text-[#7cc4ff]" />
            )}
            <span className="hidden md:inline truncate max-w-[100px]">
              {userDisplayName || 'SAP User'}
            </span>
            {userDisplayName && (
              <span className="font-mono-num text-[9.5px] px-1 bg-black/25 rounded">
                {isCurrentUserAdmin ? 'ADMIN' : userRoleLabel}
              </span>
            )}
          </button>

          {onOpenRemoteBot && (
            <button
              type="button"
              onClick={onOpenRemoteBot}
              title="Phone ↔ PC Remote SAP Bot Control"
              className={`inline-flex items-center gap-1 px-2.5 py-1 rounded-md font-bold text-[11.5px] whitespace-nowrap transition-colors ${
                remoteBotRunning
                  ? 'bg-emerald-600 text-white hover:bg-emerald-500'
                  : remotePcOnline
                  ? 'bg-emerald-100 text-emerald-950 hover:bg-white'
                  : 'bg-indigo-600 text-white hover:bg-indigo-500'
              }`}
            >
              <Bot className="w-3.5 h-3.5" />
              <span>Bot</span>
            </button>
          )}

          <button
            type="button"
            onClick={onSwitchToExcelMode}
            title="Switch directly to Excel Workbook Mode [Ctrl+Alt+X]"
            className="inline-flex items-center gap-1 px-2.5 py-1 rounded-md bg-[#eaf4ee] hover:bg-[#d9eadf] text-[#145331] font-bold text-[11.5px] whitespace-nowrap transition-colors"
          >
            <FileSpreadsheet className="w-3.5 h-3.5 text-[#217346]" />
            <span className="hidden sm:inline">Excel View</span>
          </button>

          {onSwitchToAppleOsMode && (
            <button
              type="button"
              onClick={onSwitchToAppleOsMode}
              title="Switch directly to Apple macOS Look View"
              className="inline-flex items-center gap-1 px-2.5 py-1 rounded-md bg-[#007aff] hover:bg-[#0062cc] text-white font-bold text-[11.5px] whitespace-nowrap transition-colors"
            >
              <span className="hidden sm:inline">Apple OS</span>
              <span className="sm:hidden">Apple</span>
            </button>
          )}

          {onSwitchToColorOsMode && (
            <button
              type="button"
              onClick={onSwitchToColorOsMode}
              title="Switch directly to ColorOS Aquamorphic View"
              className="inline-flex items-center gap-1 px-2.5 py-1 rounded-md bg-[#00a884] hover:bg-[#008a6c] text-white font-bold text-[11.5px] whitespace-nowrap transition-colors"
            >
              <span className="hidden sm:inline">ColorOS</span>
              <span className="sm:hidden">Aqua</span>
            </button>
          )}

          {onSwitchToWindowsOsMode && (
            <button
              type="button"
              onClick={onSwitchToWindowsOsMode}
              title="Switch directly to Windows 11 Pro View"
              className="inline-flex items-center gap-1 px-2.5 py-1 rounded-md bg-[#0078d4] hover:bg-[#005a9e] text-white font-bold text-[11.5px] whitespace-nowrap transition-colors"
            >
              <span className="hidden sm:inline">Win 11</span>
              <span className="sm:hidden">W11</span>
            </button>
          )}

          {onSwitchToOsMode && !onSwitchToAppleOsMode && (
            <button
              type="button"
              onClick={onSwitchToOsMode}
              title="Switch directly to GaadiOS Desktop Mode [Ctrl+Alt+O]"
              className="inline-flex items-center gap-1 px-2.5 py-1 rounded-md bg-slate-900 hover:bg-slate-800 text-sky-200 border border-slate-700 font-bold text-[11.5px] whitespace-nowrap transition-colors"
            >
              <LayoutGrid className="w-3.5 h-3.5 text-sky-400" />
              <span className="hidden sm:inline">OS View</span>
            </button>
          )}

          <button
            type="button"
            onClick={onExitSapMode}
            title="Exit SAP Horizon Mode back to Standard App UI [F8]"
            className="inline-flex items-center gap-1 px-2.5 py-1 rounded-md bg-white hover:bg-[#eff5ff] text-[#1d2d3e] font-bold text-[11.5px] whitespace-nowrap transition-colors"
          >
            <LayoutGrid className="w-3.5 h-3.5 text-[#0070f2]" />
            <span>Standard UI</span>
          </button>
        </div>
      </div>

      {/* Row 2: Fiori Floorplan Navigation Tabs + Quick Status */}
      <div className="bg-[#f5f6f7] border-b border-[#d9e0e7] px-2.5 lg:px-4 flex flex-wrap items-center justify-between gap-2">
        <div className="flex items-center gap-1 overflow-x-auto max-w-full">
          {SAP_FLOORPLAN_TABS.map((ft) => {
            const isActive = floorplanTab === ft.id && !ribbonCollapsed;
            return (
              <button
                key={ft.id}
                type="button"
                onClick={() => {
                  if (floorplanTab === ft.id && ribbonCollapsed) {
                    onToggleRibbonCollapsed();
                  } else {
                    onChangeFloorplanTab(ft.id);
                    if (ribbonCollapsed) onToggleRibbonCollapsed();
                  }
                }}
                className={`px-3 py-2 text-[12px] whitespace-nowrap shrink-0 border-b-2 transition-colors ${
                  isActive
                    ? 'text-[#0070f2] border-[#0070f2] font-bold bg-white/80'
                    : 'text-[#475b70] border-transparent hover:text-[#1d2d3e] hover:bg-white/50 font-medium'
                }`}
              >
                {ft.label}
              </button>
            );
          })}
        </div>

        <div className="flex items-center gap-1.5 py-1 shrink-0">
          {watchNeedsResume && watchFolderLabel && (
            <button
              type="button"
              onClick={onResumeWatchPermission}
              className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold bg-amber-100 text-amber-950 border border-amber-300 rounded-md whitespace-nowrap"
            >
              <FolderSync className="w-3.5 h-3.5" />
              <span>Resume Watch</span>
            </button>
          )}
          {lastSapRecoSnapshot && (
            <button
              type="button"
              onClick={onOpenVl06oSnapshot}
              className={`inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold border rounded-md whitespace-nowrap ${
                lastSapRecoSnapshot.result.mismatches.length > 0
                  ? 'bg-[#fff1f2] text-[#b91c1c] border-[#fecdd3]'
                  : 'bg-[#edf7f1] text-[#18683a] border-[#b7dfc6]'
              }`}
            >
              <FileSpreadsheet className="w-3.5 h-3.5" />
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
            className={`inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold border rounded-md whitespace-nowrap ${
              hasAuditError
                ? 'bg-[#fff1f2] text-[#b91c1c] border-[#fecdd3]'
                : auditIssueCount > 0
                ? 'bg-[#fff8eb] text-[#8d4c05] border-[#fcd594]'
                : 'bg-[#edf7f1] text-[#18683a] border-[#b7dfc6]'
            }`}
          >
            <ShieldCheck className="w-3.5 h-3.5" />
            <span>Audit ({auditIssueCount})</span>
          </button>
          <button
            type="button"
            onClick={onImportPending}
            title="Import SAP Pending Sales Order File [Alt+I]"
            className="inline-flex items-center gap-1 px-2.5 py-1 text-[11.5px] font-bold bg-[#0070f2] hover:bg-[#0057c2] text-white rounded-md whitespace-nowrap transition-colors"
          >
            <Upload className="w-3.5 h-3.5" />
            <span>Import Pending</span>
          </button>
          <button
            type="button"
            onClick={onOpenShortcuts}
            title="Keyboard & SAP T-Code Shortcuts [F1 / Alt+H]"
            className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold text-[#1d2d3e] bg-white border border-[#d9e0e7] hover:bg-[#eff2f5] rounded-md whitespace-nowrap"
          >
            <QrCode className="w-3.5 h-3.5 text-[#0070f2]" />
            <span className="hidden sm:inline">F1 Help</span>
          </button>
          <button
            type="button"
            onClick={onToggleRibbonCollapsed}
            title={ribbonCollapsed ? 'Expand Fiori Action Toolbar' : 'Collapse Action Toolbar'}
            className="p-1 text-[#475b70] hover:bg-[#e5eaef] rounded-md"
          >
            {ribbonCollapsed ? <ChevronDown className="w-4 h-4" /> : <ChevronUp className="w-4 h-4" />}
          </button>
        </div>
      </div>

      {/* Row 3: Fiori Action Strip (Comfortable Laptop Button Spacing) */}
      {!ribbonCollapsed && (
        <div className="bg-white border-b border-[#d9e0e7] px-2.5 lg:px-4 py-1.5 flex flex-wrap items-center gap-1.5 overflow-x-auto">
          {floorplanTab === 'dispatch' && (
            <>
              <FioriBtn onClick={onOpenQuickPopup} icon={Layers} label="Quick Popup [F4]" tone="primary" />
              <FioriBtn onClick={() => onSelectTab('quick_input')} icon={LayoutGrid} label="ZQI01 · Quick Input" active={activeTab === 'quick_input'} />
              <FioriBtn onClick={() => onSelectTab('demand_view')} icon={Table2} label="VL01N · Demand View" active={activeTab === 'demand_view'} />
              <FioriBtn onClick={() => onSelectTab('route_planner')} icon={Grid3X3} label="ZRP02 · Route Plan" active={activeTab === 'route_planner'} />
              <FioriBtn onClick={() => onSelectTab('cleaned_data')} icon={ClipboardList} label="VA05N · Pending SO" badge={pendingRowCount} active={activeTab === 'cleaned_data'} />
              <div className="h-5 w-px bg-[#d9e0e7] mx-0.5" />
              <FioriBtn onClick={onSaveDemand} icon={Save} label="Post Save [Ctrl+S]" disabled={!hasActiveDemand} tone="success" />
              <FioriBtn onClick={onApplyAllAndSync} icon={RefreshCw} label="Sync All [Alt+A]" />
              <FioriBtn onClick={onExportWorkbook} icon={FileSpreadsheet} label="Export .xlsx [Alt+E]" tone="success" />
              <FioriBtn onClick={onOpenSkippedOrders} icon={ClipboardList} label="Skipped [Ctrl+Alt+S]" tone="warning" />
            </>
          )}

          {floorplanTab === 'billing' && (
            <>
              {onOpenRemoteBot && (
                <FioriBtn
                  onClick={onOpenRemoteBot}
                  icon={Bot}
                  label="Remote SAP Bot"
                  tone={remoteBotRunning || remotePcOnline ? 'success' : 'primary'}
                  active={remoteBotRunning}
                />
              )}
              <FioriBtn onClick={() => onSelectTab('sap_punch')} icon={ClipboardList} label="VL10B · OBD Worklist" active={activeTab === 'sap_punch'} tone="primary" />
              <FioriBtn onClick={() => onSelectTab('vl06o_reco')} icon={FileSpreadsheet} label="VL06O · Billing Reco" active={activeTab === 'vl06o_reco'} tone="success" />
              <FioriBtn onClick={onOpenBulkObd} icon={CheckCircle2} label="Bulk OBD Mark [Alt+⇧+B]" tone="primary" />
              <FioriBtn onClick={onOpenMultiSapDrop} icon={Layers} label="Multi-Drop SAP" />
              {lastSapRecoSnapshot && (
                <FioriBtn
                  onClick={onOpenVl06oSnapshot}
                  icon={ShieldCheck}
                  label="Last VL06O Match"
                  badge={lastSapRecoSnapshot.result.mismatches.length}
                  tone={lastSapRecoSnapshot.result.mismatches.length > 0 ? 'danger' : 'success'}
                />
              )}
              <div className="h-5 w-px bg-[#d9e0e7] mx-0.5" />
              <FioriBtn onClick={onOpenDeliveryBilling} icon={Receipt} label="Challan & Billing" tone="primary" />
              <FioriBtn onClick={onToggleSapStrip} icon={Terminal} label="Floating SAP Strip" active={showSapStrip} />
              <FioriBtn
                onClick={onOpenWatchFolder}
                icon={FolderSync}
                label={watchActive ? 'Watch Folder: LIVE' : 'Watch Folder'}
                active={watchActive}
                tone="success"
              />
            </>
          )}

          {floorplanTab === 'godown' && (
            <>
              <FioriBtn onClick={() => onSelectTab('fg_pipeline')} icon={Package} label="MB52 · FG & Mill" active={activeTab === 'fg_pipeline'} />
              <FioriBtn onClick={() => onSelectTab('loading_floor')} icon={CheckCircle2} label="VL02N · Loading Floor" active={activeTab === 'loading_floor'} />
              <FioriBtn onClick={() => onSelectTab('loading_sequence')} icon={Layers} label="ZSEQ · Bay Sequence" active={activeTab === 'loading_sequence'} />
              <FioriBtn onClick={() => onSelectTab('product_tally')} icon={Package} label="MB51 · Product Tally" active={activeTab === 'product_tally'} />
              <FioriBtn onClick={() => onSelectTab('partial_materials')} icon={AlertTriangle} label="CO09 · Short Cuts" active={activeTab === 'partial_materials'} />
              <div className="h-5 w-px bg-[#d9e0e7] mx-0.5" />
              <FioriBtn onClick={() => onSelectTab('master_sheet')} icon={FileText} label="XD03 · Master Sheet" active={activeTab === 'master_sheet'} />
              <FioriBtn onClick={onOpenQrScanner} icon={ScanLine} label="Scan QR [Alt+⇧+Q]" />
            </>
          )}

          {floorplanTab === 'reports' && (
            <>
              <FioriBtn onClick={() => onSelectTab('ops_radar')} icon={TrendingUp} label="MC.9 · 360° Ops Radar" active={activeTab === 'ops_radar'} tone="primary" />
              <FioriBtn onClick={() => onSelectTab('demand_archive')} icon={Archive} label="VF05 · Archive" badge={distinctDemandCount} active={activeTab === 'demand_archive'} />
              <FioriBtn onClick={() => onSelectTab('freight_ledger')} icon={Receipt} label="VF04 · Freight & MIS" active={activeTab === 'freight_ledger'} />
              <FioriBtn onClick={() => onSelectTab('dispatch_register')} icon={BarChart3} label="VF05N · Dispatch Reg" active={activeTab === 'dispatch_register'} />
              <FioriBtn onClick={() => onSelectTab('daily_summary')} icon={FileSpreadsheet} label="ZDAY · Daily Summary" active={activeTab === 'daily_summary'} />
              <FioriBtn onClick={() => onSelectTab('row_wise')} icon={Table2} label="VA05 · Row-Wise" active={activeTab === 'row_wise'} />
              <FioriBtn onClick={() => onSelectTab('all_merged')} icon={Layers} label="All Merged" active={activeTab === 'all_merged'} />
              <FioriBtn onClick={() => onSelectTab('all_individual')} icon={Layers} label="All Individual" active={activeTab === 'all_individual'} />
            </>
          )}

          {floorplanTab === 'tools' && (
            <>
              <FioriBtn onClick={onOpenBackupModal} icon={DatabaseBackup} label="Backups" badge={backupsCount} />
              <FioriBtn onClick={onExportCurrentSheet} icon={Table2} label="Export Active Sheet" disabled={!hasActiveDemand} />
              <FioriBtn onClick={onExportWorkspaceJson} icon={Code2} label="JSON Snapshot" />
              <FioriBtn onClick={onOpenCloudModal} icon={Cloud} label={cloudWorkspace ? `Cloud (${cloudWorkspace.joinCode})` : 'Multi-PC Cloud'} tone="primary" />
              <FioriBtn onClick={onOpenBrandStamp} icon={Stamp} label="Stamp & Brand" />
              <FioriBtn onClick={onOpenEodWizard} icon={CheckCircle2} label="EOD Closing" tone="success" />
              <FioriBtn onClick={onOpenExcelMacro} icon={Code2} label="Excel + VBA" />
              <FioriBtn onClick={onToggleCalcWidget} icon={Calculator} label="Freight Calc" active={showCalcWidget} />
              <FioriBtn onClick={onOpenGlobalSearch} icon={Search} label="Search [Ctrl+K]" />
              <FioriBtn onClick={onOpenSpotlight} icon={Command} label="Spotlight" />
              <FioriBtn onClick={onOpenSupervisorPin} icon={ShieldCheck} label={hasActiveSupervisorPin ? 'PIN: ON' : 'PIN Guard'} active={hasActiveSupervisorPin} />
              <FioriBtn onClick={onOpenAdminModal} icon={ShieldAlert} label="Admin" />
              <FioriBtn onClick={onOpenOfflinePortable} icon={FileCode2} label="Offline Kit" />
              <FioriBtn onClick={onOpenUserGuide} icon={BookOpen} label="User Guide" />
              <FioriBtn onClick={onRemoveDemoOrReset} icon={RotateCcw} label={isDemoData ? 'Remove Demo' : 'Clear Data'} tone="danger" />
              <FioriBtn onClick={onHardReset} icon={AlertTriangle} label={`Hard Reset (#${colorCounter})`} tone="danger" />
            </>
          )}

          {floorplanTab === 'view' && (
            <>
              <FioriBtn onClick={onApplyLaptopComfort} icon={Laptop} label="Laptop Comfort Fit [Ctrl+Alt+7]" tone="primary" />
              <FioriBtn onClick={onResetZoom100} icon={Minimize2} label={`Zoom ${uiScalePct}% (Reset 100%)`} />
              <FioriBtn onClick={() => onAdjustZoom(-5)} icon={ZoomOut} label="Zoom −" />
              <FioriBtn onClick={() => onAdjustZoom(5)} icon={ZoomIn} label="Zoom +" />
              <FioriBtn
                onClick={onToggleDensity}
                icon={Monitor}
                label={`Table Rows: ${tableDensity === 'compact' ? 'Compact' : 'Comfortable'}`}
                active={tableDensity === 'comfortable'}
              />
              {sheetLayoutPrefs && onChangeSheetLayoutPrefs && (
                <div className="inline-flex items-center gap-1 border border-[#d9e0e7] bg-[#f5f6f7] rounded-md px-2 py-1 text-[11px]">
                  <span className="font-semibold text-[#1d2d3e]">Row Ht:</span>
                  <button
                    type="button"
                    onClick={() =>
                      onChangeSheetLayoutPrefs({
                        ...sheetLayoutPrefs,
                        rowHeightPx: Math.max(22, sheetLayoutPrefs.rowHeightPx - 2),
                      })
                    }
                    className="px-1.5 py-0.5 bg-white border border-[#d9e0e7] hover:bg-[#e5eaef] rounded font-bold"
                  >
                    −
                  </button>
                  <span className="font-mono-num font-bold text-[#0057c2] px-1">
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
                    className="px-1.5 py-0.5 bg-white border border-[#d9e0e7] hover:bg-[#e5eaef] rounded font-bold"
                  >
                    +
                  </button>
                </div>
              )}
              {onChangeDefaultBoxMaxHeightPx && (
                <div className="inline-flex items-center gap-0.5 border border-[#d9e0e7] bg-[#f5f6f7] rounded-md p-0.5 text-[11px]">
                  <span className="font-semibold text-[#1d2d3e] px-1.5">Box Ht:</span>
                  {[
                    { label: 'Auto', px: 0 },
                    { label: '320', px: 320 },
                    { label: '460', px: 460 },
                  ].map((b) => (
                    <button
                      key={b.label}
                      type="button"
                      onClick={() => onChangeDefaultBoxMaxHeightPx(b.px)}
                      className={`px-2 py-0.5 rounded font-semibold ${
                        defaultBoxMaxHeightPx === b.px
                          ? 'bg-[#0070f2] text-white'
                          : 'text-[#475b70] hover:bg-[#e5eaef]'
                      }`}
                    >
                      {b.label}
                    </button>
                  ))}
                </div>
              )}
              {onResetGridSizing && (
                <FioriBtn
                  onClick={onResetGridSizing}
                  icon={RotateCcw}
                  label="Auto-Fit Tables"
                  badge={customResizedColCount > 0 ? customResizedColCount : undefined}
                />
              )}
              <div className="h-5 w-px bg-[#d9e0e7] mx-0.5" />
              <div className="inline-flex items-center gap-1 border border-[#d9e0e7] bg-[#f5f6f7] rounded-md p-0.5">
                {(['BILLING', 'GODOWN', 'GATE'] as DeskMode[]).map((m) => (
                  <button
                    key={m}
                    type="button"
                    onClick={() => onSelectDeskMode(m)}
                    className={`px-2 py-1 text-[11px] rounded font-semibold ${
                      deskMode === m ? 'bg-[#0070f2] text-white' : 'text-[#475b70] hover:bg-[#e5eaef]'
                    }`}
                  >
                    {m}
                  </button>
                ))}
              </div>
              <select
                value={userRolePreset}
                onChange={(e) => onSelectRolePreset(e.target.value as UserRolePreset)}
                title="SAP Role Profile"
                className="border border-[#d9e0e7] bg-white text-[#1d2d3e] text-[11.5px] font-semibold px-2 py-1.5 rounded-md"
              >
                {rolePresetLabels.map((rp) => (
                  <option key={rp.id} value={rp.id}>
                    Role: {rp.label}
                  </option>
                ))}
              </select>
              {(deskMode !== 'BILLING' || userRolePreset !== 'FULL_ADMIN') && (
                <FioriBtn
                  onClick={onToggleShowAllDeskTabs}
                  icon={Layers}
                  label={showAllDeskTabs ? 'Focused Role Tabs' : 'All Transactions'}
                  active={showAllDeskTabs}
                />
              )}
              <FioriBtn onClick={onToggleFocusMode} icon={Focus} label={focusMode ? 'Exit Focus' : 'Focus Mode'} active={focusMode} />
              <FioriBtn onClick={onOpenThemeModal} icon={Palette} label="Themes & Display" />
              <FioriBtn onClick={onSwitchToExcelMode} icon={FileSpreadsheet} label="Excel View [Ctrl+Alt+X]" tone="success" />
              {onSwitchToOsMode && (
                <FioriBtn onClick={onSwitchToOsMode} icon={LayoutGrid} label="OS Desktop View [Ctrl+Alt+O]" tone="primary" />
              )}
              <FioriBtn onClick={onExitSapMode} icon={LayoutGrid} label="Standard View [F8]" />
            </>
          )}
        </div>
      )}

      {/* Row 4: Fiori Object Header Context Strip */}
      <div className="bg-[#fafbfc] border-b border-[#e5eaef] px-2.5 lg:px-4 py-1 flex flex-wrap items-center justify-between gap-2 text-[11.5px] text-[#556b82]">
        <div className="flex items-center gap-2 min-w-0">
          <span className="font-mono-num font-bold text-[#0057c2] bg-[#ebf3ff] border border-[#c8dffd] px-1.5 py-0.5 rounded">
            {currentTCode}
          </span>
          <span className="font-semibold text-[#1d2d3e] truncate">{activeSheetMeta.label}</span>
          <span className="hidden sm:inline text-[#89919a]">|</span>
          <span className="hidden sm:inline font-mono-num text-[11px]">
            Demands: <strong className="text-[#1d2d3e]">{distinctDemandCount}</strong> · Pending SOs:{' '}
            <strong className="text-[#1d2d3e]">{pendingRowCount}</strong> · Archive:{' '}
            <strong className="text-[#1d2d3e]">{archiveRowCount}</strong>
          </span>
        </div>

        <div className="flex items-center gap-2 min-w-0">
          {focusedCell.value && (
            <button
              type="button"
              onClick={() => void copyTextToClipboard(focusedCell.value, 'Focused Cell')}
              title="Copy focused value"
              className="hidden lg:inline-flex items-center gap-1 px-2 py-0.5 bg-white border border-[#d9e0e7] hover:border-[#0070f2] rounded font-mono-num text-[11px] text-[#1d2d3e] max-w-[300px]"
            >
              <span className="truncate">
                {focusedCell.label ? `${focusedCell.label}: ` : ''}
                {focusedCell.value}
              </span>
              <Copy className="w-3 h-3 text-[#556b82] shrink-0" />
            </button>
          )}
          <span className="hidden md:inline font-mono-num text-[10.5px] text-[#556b82]">
            Shortcut: <kbd className="px-1 bg-white border border-[#d9e0e7] rounded">F9</kbd> /{' '}
            <kbd className="px-1 bg-white border border-[#d9e0e7] rounded">/</kbd> T-Code ·{' '}
            <kbd className="px-1 bg-white border border-[#d9e0e7] rounded">F8</kbd> Exit SAP
          </span>
        </div>
      </div>
    </header>
  );
};

const Undo2Icon: React.FC = () => <RotateCcw className="w-3.5 h-3.5" />;

interface SapBottomStatusBarProps {
  navItems: ExcelSheetNavItem[];
  activeTab: SheetTabId;
  activeSheetMeta: ExcelSheetNavItem;
  onSelectTab: (tabId: SheetTabId) => void;
  getTabCountLabel: (tabId: SheetTabId) => string;
  onOpenQuickPopup: () => void;
  deskMode: DeskMode;
  distinctDemandCount: number;
  pendingRowCount: number;
  tableDensity: TableDensityMode;
  onToggleDensity: () => void;
  uiScalePct: number;
  onAdjustZoom: (delta: number) => void;
  onResetZoom100: () => void;
  onApplyLaptopComfort: () => void;
  onSwitchToExcelMode: () => void;
  onSwitchToOsMode?: () => void;
  onSwitchToAppleOsMode?: () => void;
  onSwitchToColorOsMode?: () => void;
  onSwitchToWindowsOsMode?: () => void;
  onExitSapMode: () => void;
}

export const SapBottomStatusBar: React.FC<SapBottomStatusBarProps> = ({
  navItems,
  activeTab,
  activeSheetMeta,
  onSelectTab,
  getTabCountLabel,
  onOpenQuickPopup,
  deskMode,
  distinctDemandCount,
  pendingRowCount,
  tableDensity,
  onToggleDensity,
  uiScalePct,
  onAdjustZoom,
  onResetZoom100,
  onApplyLaptopComfort,
  onSwitchToExcelMode,
  onSwitchToOsMode,
  onSwitchToAppleOsMode,
  onSwitchToColorOsMode,
  onSwitchToWindowsOsMode,
  onExitSapMode,
}) => {
  const tabsScrollRef = useRef<HTMLDivElement | null>(null);
  const [showTCodeMenu, setShowTCodeMenu] = useState(false);

  const scrollTabsBy = (dx: number) => {
    tabsScrollRef.current?.scrollBy({ left: dx, behavior: 'smooth' });
  };

  const activeTCode = SHEET_TO_SAP_TCODE[activeTab] || 'ZQI01';

  return (
    <footer className="no-print gd-sap-bottom sticky bottom-0 z-30 w-full max-w-full select-none">
      {/* Row 1: Fiori Bottom Transaction Strip (Easy 1-Click Sheet Switching) */}
      <div className="bg-[#eff2f5] border-t border-[#d9e0e7] px-2 flex items-end gap-1 min-h-[34px] relative">
        <div className="flex items-center gap-0.5 py-1 pr-1.5 border-r border-[#d9e0e7] shrink-0">
          <button
            type="button"
            onClick={() => scrollTabsBy(-240)}
            title="Scroll Transactions Left"
            className="p-1 text-[#475b70] hover:bg-white rounded"
          >
            <ChevronLeft className="w-3.5 h-3.5" />
          </button>
          <button
            type="button"
            onClick={() => scrollTabsBy(240)}
            title="Scroll Transactions Right"
            className="p-1 text-[#475b70] hover:bg-white rounded"
          >
            <ChevronRight className="w-3.5 h-3.5" />
          </button>
          <button
            type="button"
            onClick={() => setShowTCodeMenu((v) => !v)}
            title="All SAP Transaction Views"
            className="px-1.5 py-0.5 text-[11px] font-bold text-[#1d2d3e] hover:bg-white rounded"
          >
            ☰
          </button>
        </div>

        {showTCodeMenu && (
          <div className="absolute bottom-10 left-2 z-50 w-72 max-h-80 overflow-y-auto bg-white border border-[#d9e0e7] shadow-xl rounded-lg py-1.5 text-xs">
            <div className="px-3 py-1 font-bold text-[#0057c2] border-b border-[#eff2f5] flex items-center justify-between">
              <span>SAP Launchpad Transactions</span>
              <button
                type="button"
                onClick={() => setShowTCodeMenu(false)}
                className="text-[#556b82] hover:text-[#1d2d3e]"
              >
                ✕
              </button>
            </div>
            {navItems.map((item) => {
              const cnt = getTabCountLabel(item.id);
              const tcode = SHEET_TO_SAP_TCODE[item.id] || 'ZDOC';
              return (
                <button
                  key={item.id}
                  type="button"
                  onClick={() => {
                    onSelectTab(item.id);
                    setShowTCodeMenu(false);
                  }}
                  className={`w-full px-3 py-1.5 text-left flex items-center justify-between gap-2 hover:bg-[#eff5ff] ${
                    activeTab === item.id ? 'bg-[#ebf3ff] font-bold text-[#0057c2]' : 'text-[#1d2d3e]'
                  }`}
                >
                  <span className="flex items-center gap-2 truncate">
                    <span className="font-mono-num text-[10.5px] font-bold text-[#0070f2] w-12 shrink-0">
                      {tcode}
                    </span>
                    <span className="truncate">{item.label}</span>
                  </span>
                  <span className="font-mono-num text-[10px] text-[#556b82] shrink-0">
                    {cnt || item.shortcut}
                  </span>
                </button>
              );
            })}
          </div>
        )}

        <div
          ref={tabsScrollRef}
          className="flex-1 min-w-0 flex items-end gap-1 overflow-x-auto no-scrollbar pt-1"
        >
          {navItems.map((item) => {
            const isActive = activeTab === item.id;
            const countLabel = getTabCountLabel(item.id);
            const tcode = SHEET_TO_SAP_TCODE[item.id] || 'ZDOC';
            return (
              <button
                key={item.id}
                type="button"
                title={`${tcode} · ${item.label} [${item.shortcut}]`}
                onClick={() => onSelectTab(item.id)}
                className={`relative px-2.5 py-1.5 text-[11.5px] whitespace-nowrap shrink-0 rounded-t-md border-x border-t transition-colors flex items-center gap-1.5 ${
                  isActive
                    ? 'bg-white text-[#0070f2] font-bold border-[#d9e0e7] border-t-2 border-t-[#0070f2] z-10 -mb-px'
                    : 'bg-[#f8fafc] text-[#475b70] border-[#e2e8f0] hover:bg-white hover:text-[#1d2d3e] font-medium'
                }`}
              >
                <span className="font-mono-num text-[10px] opacity-80">{tcode}</span>
                <span>{item.label}</span>
                {countLabel && (
                  <span className="font-mono-num text-[10px] px-1 rounded bg-[#eff2f5] text-[#1d2d3e]">
                    {countLabel}
                  </span>
                )}
              </button>
            );
          })}
          <button
            type="button"
            onClick={onOpenQuickPopup}
            title="New Truck Demand [F4]"
            className="ml-1 mb-1 p-1 rounded-md bg-[#0070f2] hover:bg-[#0057c2] text-white shrink-0"
          >
            <Plus className="w-3.5 h-3.5" />
          </button>
        </div>
      </div>

      {/* Row 2: SAP GUI / S/4HANA Bottom Status Bar */}
      <div className="bg-[#1d2d3e] text-white px-2.5 lg:px-4 py-1 flex flex-wrap items-center justify-between gap-2 text-[11px] min-h-[28px]">
        <div className="flex flex-wrap items-center gap-2 font-mono-num min-w-0">
          <span className="font-bold text-[#7cc4ff]">S/4HANA</span>
          <span className="opacity-40">|</span>
          <span className="truncate">
            TA: {activeTCode} ({activeSheetMeta.label})
          </span>
          <span className="opacity-40 hidden sm:inline">|</span>
          <span className="hidden sm:inline">Desk: {deskMode}</span>
          <span className="opacity-40 hidden md:inline">|</span>
          <span className="hidden md:inline">Demands: {distinctDemandCount}</span>
          <span className="opacity-40 hidden md:inline">|</span>
          <span className="hidden md:inline">Pending: {pendingRowCount}</span>
        </div>

        <div className="flex items-center gap-1.5 shrink-0">
          <button
            type="button"
            onClick={onApplyLaptopComfort}
            title="Laptop Comfort Fit [Ctrl+Alt+7]"
            className="hidden sm:inline-flex items-center gap-1 px-2 py-0.5 rounded bg-white/10 hover:bg-white/20 font-medium whitespace-nowrap"
          >
            <Laptop className="w-3 h-3 text-[#7cc4ff]" />
            <span>Laptop Fit</span>
          </button>

          <button
            type="button"
            onClick={onToggleDensity}
            title="Toggle Table Row Spacing"
            className="px-2 py-0.5 rounded hover:bg-white/15 font-medium whitespace-nowrap"
          >
            {tableDensity === 'compact' ? 'Compact Grid' : 'Comfort Grid'}
          </button>

          <div className="inline-flex items-center gap-1 border-l border-white/20 pl-2">
            <button
              type="button"
              onClick={() => onAdjustZoom(-5)}
              title="Zoom Out"
              className="p-0.5 hover:bg-white/15 rounded"
            >
              <ZoomOut className="w-3 h-3" />
            </button>
            <button
              type="button"
              onClick={onResetZoom100}
              title="Reset Zoom to 100% [Ctrl+Alt+0]"
              className="font-mono-num px-1 hover:bg-white/15 rounded"
            >
              {uiScalePct}%
            </button>
            <button
              type="button"
              onClick={() => onAdjustZoom(5)}
              title="Zoom In"
              className="p-0.5 hover:bg-white/15 rounded"
            >
              <ZoomIn className="w-3 h-3" />
            </button>
          </div>

          <button
            type="button"
            onClick={onSwitchToExcelMode}
            title="Switch to Excel Workbook Mode [Ctrl+Alt+X]"
            className="hidden md:inline-flex items-center gap-1 px-2 py-0.5 bg-[#217346] hover:bg-[#185c37] rounded font-semibold whitespace-nowrap"
          >
            <FileSpreadsheet className="w-3 h-3" />
            <span>Excel View</span>
          </button>

          {onSwitchToAppleOsMode && (
            <button
              type="button"
              onClick={onSwitchToAppleOsMode}
              title="Switch to Apple macOS Look View"
              className="hidden md:inline-flex items-center gap-1 px-2 py-0.5 bg-[#007aff] hover:bg-[#0062cc] rounded font-semibold whitespace-nowrap"
            >
              <span>Apple OS</span>
            </button>
          )}

          {onSwitchToColorOsMode && (
            <button
              type="button"
              onClick={onSwitchToColorOsMode}
              title="Switch to ColorOS Aquamorphic View"
              className="hidden md:inline-flex items-center gap-1 px-2 py-0.5 bg-[#00a884] hover:bg-[#008a6c] rounded font-semibold whitespace-nowrap"
            >
              <span>ColorOS</span>
            </button>
          )}

          {onSwitchToWindowsOsMode && (
            <button
              type="button"
              onClick={onSwitchToWindowsOsMode}
              title="Switch to Windows 11 Pro View"
              className="hidden md:inline-flex items-center gap-1 px-2 py-0.5 bg-[#0078d4] hover:bg-[#005a9e] rounded font-semibold whitespace-nowrap"
            >
              <span>Win 11</span>
            </button>
          )}

          {onSwitchToOsMode && !onSwitchToAppleOsMode && (
            <button
              type="button"
              onClick={onSwitchToOsMode}
              title="Switch to GaadiOS Desktop Mode [Ctrl+Alt+O]"
              className="hidden md:inline-flex items-center gap-1 px-2 py-0.5 bg-slate-900 hover:bg-slate-800 border border-white/15 rounded font-semibold whitespace-nowrap"
            >
              <LayoutGrid className="w-3 h-3 text-sky-300" />
              <span>OS View</span>
            </button>
          )}

          <button
            type="button"
            onClick={onExitSapMode}
            title="Switch back to Standard App UI [F8]"
            className="hidden sm:inline-flex items-center gap-1 px-2 py-0.5 bg-white/15 hover:bg-white/25 rounded font-semibold whitespace-nowrap"
          >
            <History className="w-3 h-3" />
            <span>Standard View</span>
          </button>
        </div>
      </div>
    </footer>
  );
};

export const SapSheetCanvasFrame: React.FC<{
  activeTab: SheetTabId;
  layoutPrefs: ExcelSheetLayoutPrefs;
  onChangeLayoutPrefs: (next: ExcelSheetLayoutPrefs) => void;
  tableColWidths: ExcelTableColWidthMap;
  onUpdateTableColWidths: (next: ExcelTableColWidthMap) => void;
  tableBoxHeights: TableBoxHeightMap;
  onUpdateTableBoxHeights: (next: TableBoxHeightMap) => void;
  defaultBoxMaxHeightPx: number;
  children: React.ReactNode;
}> = ({
  activeTab,
  layoutPrefs,
  onChangeLayoutPrefs,
  tableColWidths,
  onUpdateTableColWidths,
  tableBoxHeights,
  onUpdateTableBoxHeights,
  defaultBoxMaxHeightPx,
  children,
}) => {
  const hasCustomGrid =
    layoutPrefs.rowHeightPx !== 26 ||
    layoutPrefs.colPaddingPx !== 7 ||
    Math.abs(layoutPrefs.colFontPx - 11.5) > 0.1;

  return (
    <div className="gd-sap-canvas-surface w-full max-w-full flex flex-col">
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
  );
};
