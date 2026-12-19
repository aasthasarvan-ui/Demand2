import React, { useEffect, useMemo, useState } from 'react';
import {
  AlertTriangle,
  BookmarkPlus,
  CheckCircle2,
  Download,
  FileSpreadsheet,
  RotateCcw,
  Route as RouteIcon,
  SlidersHorizontal,
  Sparkles,
  Trash2,
  X,
} from 'lucide-react';
import { CleanedOrderRow } from '../types/demand';
import {
  buildSapCleanSummaryReport,
  loadCustomSapPresets,
  PendingCleanStats,
  SAP_FORMAT_PRESETS,
  SapColumnMapField,
  SapColumnMappingProfile,
  SapCustomMappingPreset,
  saveCustomSapPresets,
  UnresolvedNestleRouteItem,
} from '../utils/excelIO';

export type SapSummaryModalTab = 'routes' | 'summary' | 'mapping';

interface SapCleanSummaryModalProps {
  open: boolean;
  initialTab: SapSummaryModalTab;
  cleanedData: CleanedOrderRow[];
  lastCleanStats: PendingCleanStats | null;
  lastFileName: string;
  columnMapping: SapColumnMappingProfile;
  dedupePartialSo: boolean;
  canReimportLastFile: boolean;
  mappingErrorBanner?: string;
  fallbackHeaders?: string[];
  fallbackSampleRow?: string[];
  onClose: () => void;
  onApplyResolvedRoutes: (updates: Array<{ rowId: string; route: string }>) => void;
  onExportSummaryExcel: () => void;
  onManualCleanSalesOrders?: () => void;
  onReimportLastFile?: () => void;
  onSaveMappingConfig: (
    nextProfile: SapColumnMappingProfile,
    nextDedupePartialSo: boolean,
    reimportFile: boolean
  ) => void;
}

const MAPPABLE_FIELDS: Array<{
  field: SapColumnMapField;
  label: string;
  defaultHeader: string;
  required?: boolean;
}> = [
  { field: 'drCode', label: 'Sold-to Party / DR Code', defaultHeader: 'Sold-to Party', required: true },
  { field: 'openQuantity', label: 'Open Quantity (Pending Bags)', defaultHeader: 'Open Quantity', required: true },
  { field: 'salesOrder', label: 'Sales Order Number', defaultHeader: 'Sales Order' },
  { field: 'partyName', label: 'Sold-to Party Name', defaultHeader: 'Sold to Party Name' },
  { field: 'shipToCode', label: 'Ship-to / POS Code (Col AA)', defaultHeader: 'Ship-to Party / POS' },
  { field: 'shipToName', label: 'Ship-to / POS Party Name (Col AB)', defaultHeader: 'Ship-to Party Name' },
  { field: 'route', label: 'Route', defaultHeader: 'Route' },
  { field: 'zoneCode', label: 'Zone / Route Code (-R)', defaultHeader: 'Zone / Route Code' },
  { field: 'distributionChannel', label: 'Distribution Channel (03/10/16)', defaultHeader: 'Distribution Channel' },
  { field: 'distChanDesc', label: 'Dist. Channel Description (Nestle/OM)', defaultHeader: 'Distribution Channel Description' },
  { field: 'uom', label: 'Base Unit of Measure (EA filter)', defaultHeader: 'Base Unit of Measure' },
  { field: 'unitRate', label: 'Rate / Unit Price (Challan Auto-Rate)', defaultHeader: 'Rate' },
  { field: 'productCode', label: 'Product / Material Code', defaultHeader: 'Product' },
  { field: 'productDescription', label: 'Product Description', defaultHeader: 'Product Description' },
  { field: 'plant', label: 'Plant Code', defaultHeader: 'Plant' },
  { field: 'orderDate', label: 'Sales Order Date', defaultHeader: 'Sales Order Date' },
  { field: 'lineItemNo', label: 'Line Item No (POSNR / Item)', defaultHeader: 'Line Item No' },
  { field: 'agency', label: 'Agency Code', defaultHeader: 'Agency' },
  { field: 'city', label: 'City', defaultHeader: 'City' },
];

export const SapCleanSummaryModal: React.FC<SapCleanSummaryModalProps> = ({
  open,
  initialTab,
  cleanedData,
  lastCleanStats,
  lastFileName,
  columnMapping,
  dedupePartialSo,
  canReimportLastFile,
  mappingErrorBanner,
  fallbackHeaders,
  fallbackSampleRow,
  onClose,
  onApplyResolvedRoutes,
  onExportSummaryExcel,
  onManualCleanSalesOrders,
  onReimportLastFile,
  onSaveMappingConfig,
}) => {
  const [activeSubTab, setActiveSubTab] = useState<SapSummaryModalTab>(initialTab);
  const [routeInputs, setRouteInputs] = useState<Record<string, string>>({});
  const [draftMapping, setDraftMapping] = useState<SapColumnMappingProfile>(columnMapping);
  const [draftDedupe, setDraftDedupe] = useState<boolean>(dedupePartialSo);
  const [customPresets, setCustomPresets] = useState<SapCustomMappingPreset[]>(() =>
    loadCustomSapPresets()
  );
  const [customPresetName, setCustomPresetName] = useState('');

  useEffect(() => {
    if (open) {
      setActiveSubTab(initialTab);
      setRouteInputs({});
      setDraftMapping(columnMapping);
      setDraftDedupe(dedupePartialSo);
      setCustomPresets(loadCustomSapPresets());
      setCustomPresetName('');
    }
  }, [open, initialTab, columnMapping, dedupePartialSo]);

  useEffect(() => {
    if (!open) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.stopPropagation();
        onClose();
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [open, onClose]);

  // Live list of any Nestle/Pending rows whose route is still "#"
  const unresolvedItems = useMemo<UnresolvedNestleRouteItem[]>(() => {
    const statsById = new Map<string, UnresolvedNestleRouteItem>();
    (lastCleanStats?.unresolvedNestleRoutes || []).forEach((item) => {
      statsById.set(item.rowId, item);
    });

    const list: UnresolvedNestleRouteItem[] = [];
    for (const row of cleanedData) {
      if ((row.route || '').trim() !== '#') continue;
      const meta = statsById.get(row.id);
      list.push({
        rowId: row.id,
        salesOrder: row.salesOrder,
        drCode: row.drCode,
        partyName: row.partyName,
        channelDesc:
          meta?.channelDesc || row.distributionChannel || row.channel || 'NESTLE',
        zoneCode: meta?.zoneCode || '',
        city: meta?.city || '',
        openQuantity: row.openQuantity,
      });
    }
    return list;
  }, [cleanedData, lastCleanStats]);

  const summary = useMemo(() => buildSapCleanSummaryReport(cleanedData), [cleanedData]);

  const availableHeaders = useMemo(() => {
    const hdrs =
      fallbackHeaders && fallbackHeaders.length > 0
        ? fallbackHeaders
        : lastCleanStats?.rawHeaders || [];
    return Array.from(new Set(hdrs.map((h) => h.trim()).filter(Boolean)));
  }, [fallbackHeaders, lastCleanStats]);

  const samplePreviewMap = useMemo(() => {
    const hdrs =
      fallbackHeaders && fallbackHeaders.length > 0
        ? fallbackHeaders
        : lastCleanStats?.rawHeaders || [];
    const vals =
      fallbackSampleRow && fallbackSampleRow.length > 0
        ? fallbackSampleRow
        : lastCleanStats?.rawSampleRow || [];
    const map = new Map<string, string>();
    hdrs.forEach((h, idx) => {
      if (h && !map.has(h)) map.set(h, vals[idx] || '');
    });
    return map;
  }, [fallbackHeaders, fallbackSampleRow, lastCleanStats]);

  if (!open) return null;

  const handleChangeRoute = (
    item: UnresolvedNestleRouteItem,
    rawVal: string,
    applySameParty: boolean
  ) => {
    const digitsOnly = rawVal.replace(/\D+/g, '');
    setRouteInputs((prev) => {
      const next = { ...prev, [item.rowId]: digitsOnly };
      if (applySameParty && digitsOnly) {
        for (const other of unresolvedItems) {
          if (
            other.rowId !== item.rowId &&
            !prev[other.rowId] &&
            ((item.partyName && other.partyName === item.partyName) ||
              (item.drCode && other.drCode === item.drCode))
          ) {
            next[other.rowId] = digitsOnly;
          }
        }
      }
      return next;
    });
  };

  const filledUpdates = unresolvedItems
    .map((u) => ({
      rowId: u.rowId,
      route: (routeInputs[u.rowId] || '').trim(),
    }))
    .filter((u) => u.route !== '')
    .map((u) => ({
      rowId: u.rowId,
      route: String(Number(u.route)),
    }));

  const activeOverrideCount = Object.values(draftMapping).filter(
    (v) => Boolean(v && v.trim())
  ).length;

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/60 backdrop-blur-[1px] flex items-center justify-center p-3 sm:p-4">
      <div className="bg-white border border-slate-200 rounded-xl shadow-2xl w-full max-w-5xl max-h-[92vh] flex flex-col overflow-hidden">
        {/* Header */}
        <div className="px-5 py-4 border-b border-slate-200 bg-slate-50 flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-center gap-2.5 min-w-0">
            <div className="w-9 h-9 rounded-lg bg-blue-100 text-blue-700 border border-blue-200 flex items-center justify-center shrink-0">
              <FileSpreadsheet className="w-5 h-5" />
            </div>
            <div className="min-w-0">
              <div className="flex items-center gap-2 flex-wrap">
                <h2 className="text-base font-bold text-slate-900">
                  SAP Auto-Clean &amp; Summary Report
                </h2>
                {lastCleanStats?.vbaCleaningApplied && (
                  <span className="px-2 py-0.5 text-[10px] font-bold bg-emerald-50 text-emerald-800 border border-emerald-300 rounded">
                    Auto-Cleaned (Zero Excel VBA)
                  </span>
                )}
                {unresolvedItems.length > 0 && (
                  <span className="px-2 py-0.5 text-[10px] font-bold bg-amber-100 text-amber-900 border border-amber-300 rounded">
                    {unresolvedItems.length} Missing Nestle Route(s)
                  </span>
                )}
              </div>
              <p className="text-xs text-slate-500 mt-0.5 truncate">
                {lastFileName ? `Source: ${lastFileName}` : 'Current Pending Orders'} ·{' '}
                {cleanedData.length} active rows
              </p>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            {onManualCleanSalesOrders && (
              <button
                type="button"
                onClick={onManualCleanSalesOrders}
                disabled={cleanedData.length === 0}
                title="Manual Sale Order Clean: 0 qty / junk rows hatayein, duplicate partial SO clean karein, aur route/date normalize karein"
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold bg-teal-50 hover:bg-teal-100 disabled:opacity-50 text-teal-900 border border-teal-300 rounded-md transition-colors"
              >
                <Sparkles className="w-3.5 h-3.5 text-teal-700" />
                Sale Order Clean
              </button>
            )}
            {canReimportLastFile && onReimportLastFile && (
              <button
                type="button"
                onClick={onReimportLastFile}
                title="Last uploaded Excel/CSV file ko fresh rules se dobara clean & load karein"
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold bg-blue-50 hover:bg-blue-100 text-blue-900 border border-blue-300 rounded-md transition-colors"
              >
                <RotateCcw className="w-3.5 h-3.5 text-blue-700" />
                Re-Clean File
              </button>
            )}
            <button
              type="button"
              onClick={onExportSummaryExcel}
              disabled={cleanedData.length === 0}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold bg-emerald-700 hover:bg-emerald-800 disabled:opacity-50 text-white rounded-md transition-colors"
            >
              <Download className="w-3.5 h-3.5" />
              Export Cleaned + Summary (.xlsx)
            </button>

            <button
              type="button"
              onClick={onClose}
              aria-label="Close SAP Summary Report"
              className="p-1.5 text-slate-400 hover:text-slate-700 hover:bg-slate-200/70 rounded-lg transition-colors"
            >
              <X className="w-4 h-4" />
            </button>
          </div>
        </div>

        {/* Sub-Tabs + Auto-Clean KPIs */}
        <div className="px-5 pt-3 pb-2 border-b border-slate-200 bg-white flex flex-wrap items-center justify-between gap-2">
          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={() => setActiveSubTab('summary')}
              className={`gd-subtab-btn px-3 py-1.5 text-xs font-semibold rounded-md border transition-colors ${
                activeSubTab === 'summary'
                  ? 'bg-blue-700 text-white border-blue-700'
                  : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
              }`}
            >
              Summary Report (Nestle + OpenMarket 03)
            </button>
            <button
              type="button"
              onClick={() => setActiveSubTab('routes')}
              className={`gd-subtab-btn inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-md border transition-colors ${
                activeSubTab === 'routes'
                  ? 'bg-amber-600 text-white border-amber-600'
                  : unresolvedItems.length > 0
                  ? 'bg-amber-50 text-amber-900 border-amber-300 hover:bg-amber-100'
                  : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
              }`}
            >
              <RouteIcon className="w-3.5 h-3.5" />
              Missing Nestle Routes ({unresolvedItems.length})
            </button>
            <button
              type="button"
              onClick={() => setActiveSubTab('mapping')}
              className={`gd-subtab-btn inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-md border transition-colors ${
                activeSubTab === 'mapping'
                  ? 'bg-indigo-700 text-white border-indigo-700'
                  : activeOverrideCount > 0 || mappingErrorBanner
                  ? 'bg-indigo-50 text-indigo-900 border-indigo-300 hover:bg-indigo-100'
                  : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
              }`}
            >
              <SlidersHorizontal className="w-3.5 h-3.5" />
              Column Mapping &amp; Rules
              {activeOverrideCount > 0 ? ` (${activeOverrideCount})` : ''}
            </button>
          </div>

          {lastCleanStats && (
            <div className="flex flex-wrap items-center gap-2 text-[11px] text-slate-600">
              <span className="px-2 py-0.5 rounded bg-slate-100 border border-slate-200">
                Raw: <b>{lastCleanStats.rawRowCount}</b>
              </span>
              {lastCleanStats.deletedRowCount > 0 && (
                <span className="px-2 py-0.5 rounded bg-red-50 text-red-800 border border-red-200">
                  Deleted (Ch/EA/0/Rej): <b>{lastCleanStats.deletedRowCount}</b>
                </span>
              )}
              {(lastCleanStats.rejectedRowCount || 0) > 0 && (
                <span className="px-2 py-0.5 rounded bg-rose-50 text-rose-800 border border-rose-200">
                  SAP Rejected: <b>-{lastCleanStats.rejectedRowCount}</b>
                </span>
              )}
              {(lastCleanStats.blockedExcludedCount || 0) > 0 && (
                <span className="px-2 py-0.5 rounded bg-amber-50 text-amber-900 border border-amber-200">
                  Blocked Excluded: <b>-{lastCleanStats.blockedExcludedCount}</b>
                </span>
              )}
              {(lastCleanStats.excludedPlantRowCount || 0) > 0 && (
                <span className="px-2 py-0.5 rounded bg-slate-100 text-slate-700 border border-slate-300">
                  Other Plant Filtered: <b>-{lastCleanStats.excludedPlantRowCount}</b>
                </span>
              )}
              {(lastCleanStats.uomConvertedCount || 0) > 0 && (
                <span className="px-2 py-0.5 rounded bg-teal-50 text-teal-800 border border-teal-200">
                  MT/QTL→Bags: <b>{lastCleanStats.uomConvertedCount}</b>
                </span>
              )}
              {lastCleanStats.partialDispatchDedupedCount > 0 && (
                <span
                  title="Duplicate partial-dispatch rows removed (kept last row only)"
                  className="px-2 py-0.5 rounded bg-purple-50 text-purple-900 border border-purple-200"
                >
                  Partial SO Deduped: <b>-{lastCleanStats.partialDispatchDedupedCount}</b>
                </span>
              )}
              <span className="px-2 py-0.5 rounded bg-emerald-50 text-emerald-800 border border-emerald-200">
                Kept: <b>{lastCleanStats.keptRowCount}</b>
              </span>
              {lastCleanStats.autoExtractedRoutesCount > 0 && (
                <span className="px-2 py-0.5 rounded bg-blue-50 text-blue-800 border border-blue-200">
                  Zone/Party Routes: <b>{lastCleanStats.autoExtractedRoutesCount}</b>
                </span>
              )}
              {lastCleanStats.openMarketAssignedCount > 0 && (
                <span className="px-2 py-0.5 rounded bg-indigo-50 text-indigo-800 border border-indigo-200">
                  OpenMarket: <b>{lastCleanStats.openMarketAssignedCount}</b>
                </span>
              )}
            </div>
          )}
        </div>

        {/* Body */}
        <div className="p-5 overflow-y-auto flex-1 text-xs space-y-4">
          {activeSubTab === 'mapping' ? (
            <div className="space-y-4">
              {mappingErrorBanner && (
                <div className="p-3.5 rounded-lg bg-red-50 border border-red-300 text-red-950 flex items-start gap-2.5">
                  <AlertTriangle className="w-4 h-4 text-red-700 shrink-0 mt-0.5" />
                  <div className="leading-relaxed">
                    <b>Header Auto-Detect Notice:</b> {mappingErrorBanner}
                  </div>
                </div>
              )}

              {/* Multi-Format SAP Export Presets */}
              <div className="p-3.5 rounded-lg bg-indigo-50/60 border border-indigo-200 space-y-2.5">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <div>
                    <div className="font-bold text-slate-900">
                      SAP T-Code &amp; Multi-Format Export Presets
                    </div>
                    <p className="text-[11px] text-slate-600 mt-0.5">
                      Alag-alag SAP exports (VA05, VL10A, Depot STO ya Standard Fiori) ke hisab se column preset 1-click mein apply karein.
                    </p>
                  </div>
                </div>
                <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-2">
                  {SAP_FORMAT_PRESETS.map((preset) => (
                    <button
                      key={preset.id}
                      type="button"
                      onClick={() => {
                        setDraftMapping({ ...preset.mapping });
                        setDraftDedupe(preset.dedupePartialSo);
                      }}
                      className="text-left p-2.5 rounded-md border border-indigo-200 bg-white hover:border-indigo-500 hover:bg-indigo-50/70 transition-colors"
                    >
                      <div className="font-semibold text-indigo-950 text-[11px]">
                        {preset.label}
                      </div>
                      <div className="text-[10px] text-slate-600 mt-0.5 leading-snug">
                        {preset.description}
                      </div>
                    </button>
                  ))}
                </div>

                <div className="flex flex-wrap items-center gap-2 pt-1.5 border-t border-indigo-200/70">
                  <input
                    type="text"
                    value={customPresetName}
                    onChange={(e) => setCustomPresetName(e.target.value)}
                    placeholder="New custom preset name (e.g. ZSD_OPEN_V2)..."
                    className="px-2.5 py-1 text-xs border border-indigo-300 rounded bg-white flex-1 min-w-[200px]"
                  />
                  <button
                    type="button"
                    disabled={!customPresetName.trim()}
                    onClick={() => {
                      const cleanName = customPresetName.trim();
                      if (!cleanName) return;
                      const created: SapCustomMappingPreset = {
                        id: `sap_preset_${Date.now()}`,
                        name: cleanName,
                        dedupePartialSo: draftDedupe,
                        mapping: { ...draftMapping },
                        createdAt: new Date().toISOString(),
                      };
                      const next = [created, ...customPresets.filter((p) => p.name !== cleanName)];
                      setCustomPresets(next);
                      saveCustomSapPresets(next);
                      setCustomPresetName('');
                    }}
                    className="inline-flex items-center gap-1 px-2.5 py-1 text-xs font-semibold text-white bg-indigo-700 hover:bg-indigo-800 disabled:opacity-45 rounded"
                  >
                    <BookmarkPlus className="w-3.5 h-3.5" />
                    Save Current Preset
                  </button>
                </div>

                {customPresets.length > 0 && (
                  <div className="flex flex-wrap items-center gap-1.5 pt-1">
                    <span className="text-[11px] font-semibold text-slate-700">Saved Presets:</span>
                    {customPresets.map((cp) => (
                      <div
                        key={cp.id}
                        className="inline-flex items-center rounded border border-slate-300 bg-white overflow-hidden"
                      >
                        <button
                          type="button"
                          onClick={() => {
                            setDraftMapping({ ...cp.mapping });
                            setDraftDedupe(cp.dedupePartialSo);
                          }}
                          className="px-2 py-0.5 text-[11px] font-semibold text-slate-800 hover:bg-slate-100"
                        >
                          {cp.name}
                        </button>
                        <button
                          type="button"
                          aria-label={`Delete preset ${cp.name}`}
                          onClick={() => {
                            const next = customPresets.filter((p) => p.id !== cp.id);
                            setCustomPresets(next);
                            saveCustomSapPresets(next);
                          }}
                          className="px-1.5 py-0.5 text-slate-400 hover:text-red-700 hover:bg-red-50 border-l border-slate-200"
                        >
                          <Trash2 className="w-3 h-3" />
                        </button>
                      </div>
                    ))}
                  </div>
                )}
              </div>

              {/* Partial Dispatch Deduplication Toggle */}
              <div className="p-3.5 rounded-lg bg-purple-50/70 border border-purple-200 flex items-start justify-between gap-3">
                <label className="flex items-start gap-2.5 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={draftDedupe}
                    onChange={(e) => setDraftDedupe(e.target.checked)}
                    className="mt-0.5 rounded border-purple-400 text-purple-700 focus:ring-purple-600"
                  />
                  <div>
                    <div className="font-bold text-slate-900">
                      Partial Dispatch Duplicate Filter (Keep LAST Row Only) — Recommended ON
                    </div>
                    <div className="text-[11px] text-slate-700 mt-0.5 leading-relaxed">
                      Agar ek hi Sales Order + Material 3 bar partial dispatch hone ki wajah se SAP me 3 rows me aaye (har row me wahi Open Qty repeat ho), to app purani rows hata kar{' '}
                      <b>sirf LAST row ka Open Quantity</b> rakhega taaki total kabhi double/triple na ho.
                    </div>
                  </div>
                </label>
              </div>

              {/* Column Header Overrides */}
              <div className="p-3.5 rounded-lg border border-slate-200 bg-slate-50 space-y-2.5">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <div>
                    <div className="font-bold text-slate-900">
                      Future-Proof SAP Header Mapping (Columns Shift / Rename Protection)
                    </div>
                    <p className="text-[11px] text-slate-600 mt-0.5">
                      Columns aage-pichhe hone par app header naam se khud pakad leta hai. Agar future me SAP kisi header ka naam badal de, to yahan naya header chun kar Save kar dein.
                    </p>
                  </div>
                  <button
                    type="button"
                    onClick={() => setDraftMapping({})}
                    className="inline-flex items-center gap-1 px-2.5 py-1.5 text-[11px] font-semibold text-slate-700 bg-white border border-slate-300 hover:bg-slate-100 rounded-md"
                  >
                    <RotateCcw className="w-3 h-3" />
                    Reset All to Auto-Detect
                  </button>
                </div>

                <div className="border border-slate-200 rounded-lg overflow-hidden bg-white">
                  <table className="w-full text-left border-collapse text-xs">
                    <thead className="bg-slate-100 text-slate-700 text-[11px] uppercase">
                      <tr>
                        <th className="px-3 py-2 border-b border-slate-200 w-1/3">App Field</th>
                        <th className="px-3 py-2 border-b border-slate-200 w-1/3">
                          Custom Excel Header (Blank = Auto-Detect)
                        </th>
                        <th className="px-3 py-2 border-b border-slate-200">
                          Sample Value in File
                        </th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {MAPPABLE_FIELDS.map((item) => {
                        const val = draftMapping[item.field] || '';
                        const sampleVal = val ? samplePreviewMap.get(val) || '—' : 'Auto';
                        return (
                          <tr key={item.field} className="hover:bg-slate-50">
                            <td className="px-3 py-2">
                              <div className="font-semibold text-slate-900">
                                {item.label}{' '}
                                {item.required && <span className="text-red-600">*</span>}
                              </div>
                              <div className="text-[10px] text-slate-500">
                                Default: {item.defaultHeader}
                              </div>
                            </td>
                            <td className="px-3 py-2">
                              {availableHeaders.length > 0 ? (
                                <select
                                  value={val}
                                  onChange={(e) =>
                                    setDraftMapping((prev) => ({
                                      ...prev,
                                      [item.field]: e.target.value,
                                    }))
                                  }
                                  className="w-full px-2.5 py-1.5 text-xs border border-slate-300 rounded bg-white focus:outline-none focus:ring-1 focus:ring-blue-600"
                                >
                                  <option value="">Auto-Detect ({item.defaultHeader})</option>
                                  {val && !availableHeaders.includes(val) && (
                                    <option value={val}>{val} (Saved)</option>
                                  )}
                                  {availableHeaders.map((hdr) => (
                                    <option key={hdr} value={hdr}>
                                      {hdr}
                                    </option>
                                  ))}
                                </select>
                              ) : (
                                <input
                                  type="text"
                                  value={val}
                                  onChange={(e) =>
                                    setDraftMapping((prev) => ({
                                      ...prev,
                                      [item.field]: e.target.value,
                                    }))
                                  }
                                  placeholder={`Auto (${item.defaultHeader})`}
                                  className="w-full px-2.5 py-1.5 text-xs border border-slate-300 rounded bg-white focus:outline-none focus:ring-1 focus:ring-blue-600"
                                />
                              )}
                            </td>
                            <td className="px-3 py-2 text-[11px] font-mono-num text-slate-600 truncate max-w-[200px]">
                              {sampleVal}
                            </td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>

                <div className="flex flex-wrap items-center justify-end gap-2 pt-1">
                  <button
                    type="button"
                    onClick={() => onSaveMappingConfig(draftMapping, draftDedupe, false)}
                    className="px-3.5 py-2 text-xs font-semibold text-slate-800 bg-white border border-slate-300 hover:bg-slate-100 rounded-md"
                  >
                    Save Mapping Only
                  </button>
                  {canReimportLastFile && (
                    <button
                      type="button"
                      onClick={() => onSaveMappingConfig(draftMapping, draftDedupe, true)}
                      className="px-4 py-2 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md"
                    >
                      Save &amp; Re-Import File Now
                    </button>
                  )}
                </div>
              </div>
            </div>
          ) : activeSubTab === 'routes' ? (
            unresolvedItems.length === 0 ? (
              <div className="p-8 text-center rounded-lg border border-emerald-200 bg-emerald-50/70 space-y-2">
                <CheckCircle2 className="w-8 h-8 text-emerald-600 mx-auto" />
                <div className="text-sm font-bold text-emerald-950">
                  Sabhi Nestle Routes Resolved Hain!
                </div>
                <p className="text-xs text-emerald-800">
                  Koi bhi row <span className="font-mono-num font-bold">#</span> route par missing nahi hai. Aap Summary Report dekh sakte hain ya Demand planning shuru kar sakte hain.
                </p>
              </div>
            ) : (
              <div className="space-y-3">
                <div className="p-3 rounded-lg bg-amber-50 border border-amber-300 text-amber-950 flex items-start gap-2.5">
                  <AlertTriangle className="w-4 h-4 text-amber-700 shrink-0 mt-0.5" />
                  <div className="leading-relaxed">
                    Niche dikh rahi Nestle rows me <b>Route</b>, <b>Zone / Route Code (-R)</b> aur{' '}
                    <b>Sold-to Party Name</b> teeno me Route Number nahi mila. Kripya Route Number enter karke{' '}
                    <b>Apply Routes</b> dabayein (same Party ki baaki lines automatic fill ho jayengi).
                  </div>
                </div>

                <div className="border border-slate-200 rounded-lg overflow-hidden">
                  <table className="w-full text-left border-collapse">
                    <thead className="bg-slate-100 text-slate-700 text-[11px] uppercase">
                      <tr>
                        <th className="px-3 py-2 border-b border-slate-200">Sales Order</th>
                        <th className="px-3 py-2 border-b border-slate-200">DR / Channel</th>
                        <th className="px-3 py-2 border-b border-slate-200">Sold to Party Name</th>
                        <th className="px-3 py-2 border-b border-slate-200">Zone / City</th>
                        <th className="px-3 py-2 border-b border-slate-200 text-right">Open Qty</th>
                        <th className="px-3 py-2 border-b border-slate-200 w-36">Enter Route No</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {unresolvedItems.map((u) => (
                        <tr key={u.rowId} className="hover:bg-slate-50">
                          <td className="px-3 py-2 font-mono-num font-semibold text-slate-900">
                            {u.salesOrder || '—'}
                          </td>
                          <td className="px-3 py-2">
                            <div className="font-mono-num font-semibold text-slate-800">
                              {u.drCode || '—'}
                            </div>
                            <div className="text-[10px] text-slate-500">{u.channelDesc}</div>
                          </td>
                          <td className="px-3 py-2 font-medium text-slate-800">
                            {u.partyName || '—'}
                          </td>
                          <td className="px-3 py-2 text-slate-600">
                            <div>{u.zoneCode || '—'}</div>
                            {u.city && (
                              <div className="text-[10px] text-slate-500">{u.city}</div>
                            )}
                          </td>
                          <td className="px-3 py-2 text-right font-mono-num font-semibold text-slate-900">
                            {u.openQuantity.toLocaleString()}
                          </td>
                          <td className="px-3 py-2">
                            <input
                              type="text"
                              inputMode="numeric"
                              value={routeInputs[u.rowId] || ''}
                              onChange={(e) => handleChangeRoute(u, e.target.value, true)}
                              placeholder="e.g. 12"
                              className="w-full px-2.5 py-1.5 text-xs font-mono-num font-bold border border-amber-400 rounded bg-white focus:outline-none focus:ring-2 focus:ring-blue-600"
                            />
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>

                <div className="flex items-center justify-end gap-2 pt-1">
                  <button
                    type="button"
                    onClick={() => setActiveSubTab('summary')}
                    className="px-3 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md"
                  >
                    Skip &amp; View Summary
                  </button>
                  <button
                    type="button"
                    disabled={filledUpdates.length === 0}
                    onClick={() => {
                      onApplyResolvedRoutes(filledUpdates);
                      setRouteInputs({});
                      if (filledUpdates.length >= unresolvedItems.length) {
                        setActiveSubTab('summary');
                      }
                    }}
                    className="px-4 py-2 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 disabled:opacity-50 rounded-md transition-colors"
                  >
                    Apply {filledUpdates.length} Route(s) &amp; Update Data
                  </button>
                </div>
              </div>
            )
          ) : (
            <div className="grid grid-cols-1 lg:grid-cols-12 gap-4 items-start">
              {/* Left Table: Nestle Route Summary */}
              <div className="lg:col-span-4 border border-slate-300 rounded-lg overflow-hidden bg-white">
                <div className="px-3 py-2 bg-[#D9E1F2] border-b border-slate-300 font-bold text-slate-900">
                  Nestle Route Summary
                </div>
                {summary.nestleRoutes.length === 0 ? (
                  <div className="p-4 text-center text-slate-500">
                    No Nestle route orders found.
                  </div>
                ) : (
                  <table className="w-full border-collapse text-xs">
                    <thead>
                      <tr className="bg-[#D9E1F2] text-slate-900 font-bold">
                        <th className="px-3 py-1.5 border-b border-r border-slate-300 text-left">
                          Route
                        </th>
                        <th className="px-3 py-1.5 border-b border-slate-300 text-right">
                          Total
                        </th>
                      </tr>
                    </thead>
                    <tbody>
                      {summary.nestleRoutes.map((item) => (
                        <tr
                          key={item.route}
                          className={
                            item.route === '#'
                              ? 'bg-amber-50 text-amber-900 font-semibold'
                              : 'hover:bg-slate-50'
                          }
                        >
                          <td className="px-3 py-1.5 border-b border-r border-slate-200 font-mono-num">
                            {item.route}
                          </td>
                          <td className="px-3 py-1.5 border-b border-slate-200 text-right font-mono-num">
                            {item.totalQty.toLocaleString()}
                          </td>
                        </tr>
                      ))}
                      <tr className="bg-[#D9E1F2] font-bold text-slate-900">
                        <td className="px-3 py-2 border-r border-slate-300">Grand Total</td>
                        <td className="px-3 py-2 text-right font-mono-num">
                          {summary.nestleGrandTotal.toLocaleString()}
                        </td>
                      </tr>
                    </tbody>
                  </table>
                )}
              </div>

              {/* Right Table: OpenMarket (Distribution Channel = 03) */}
              <div className="lg:col-span-8 border border-slate-300 rounded-lg overflow-hidden bg-white">
                <div className="px-3 py-2 bg-[#D9E1F2] border-b border-slate-300 flex items-center justify-between gap-2">
                  <span className="font-bold text-slate-900">
                    OpenMarket Summary (Date × Plant)
                  </span>
                  <span className="px-2 py-0.5 text-[11px] font-mono-num font-bold bg-white/80 text-slate-900 border border-slate-300 rounded">
                    Distribution Channel: 03
                  </span>
                </div>

                {summary.openMarketRows.length === 0 || summary.openMarketPlants.length === 0 ? (
                  <div className="p-4 text-center text-slate-500">
                    No OpenMarket (Dist Channel 03) orders found.
                  </div>
                ) : (
                  <div className="overflow-x-auto">
                    <table className="w-full border-collapse text-xs">
                      <thead>
                        <tr className="bg-[#D9E1F2] text-slate-900 font-bold">
                          <th className="px-3 py-1.5 border-b border-r border-slate-300 text-left whitespace-nowrap">
                            Sales Order Date
                          </th>
                          {summary.openMarketPlants.map((plant) => (
                            <th
                              key={plant}
                              className="px-3 py-1.5 border-b border-r border-slate-300 text-right font-mono-num whitespace-nowrap"
                            >
                              {plant}
                            </th>
                          ))}
                          <th className="px-3 py-1.5 border-b border-slate-300 text-right whitespace-nowrap">
                            Grand Total
                          </th>
                        </tr>
                      </thead>
                      <tbody>
                        {summary.openMarketRows.map((row) => (
                          <tr key={row.orderDate} className="hover:bg-slate-50">
                            <td className="px-3 py-1.5 border-b border-r border-slate-200 font-mono-num whitespace-nowrap">
                              {row.orderDate}
                            </td>
                            {summary.openMarketPlants.map((plant) => {
                              const v = row.plantQty[plant] || 0;
                              return (
                                <td
                                  key={plant}
                                  className="px-3 py-1.5 border-b border-r border-slate-200 text-right font-mono-num"
                                >
                                  {v > 0 ? v.toLocaleString() : ''}
                                </td>
                              );
                            })}
                            <td className="px-3 py-1.5 border-b border-slate-200 text-right font-mono-num font-bold text-slate-900">
                              {row.rowTotal.toLocaleString()}
                            </td>
                          </tr>
                        ))}
                        <tr className="bg-[#D9E1F2] font-bold text-slate-900">
                          <td className="px-3 py-2 border-r border-slate-300">Grand Total</td>
                          {summary.openMarketPlants.map((plant) => (
                            <td
                              key={plant}
                              className="px-3 py-2 border-r border-slate-300 text-right font-mono-num"
                            >
                              {(summary.openMarketColTotals[plant] || 0).toLocaleString()}
                            </td>
                          ))}
                          <td className="px-3 py-2 text-right font-mono-num">
                            {summary.openMarketGrandTotal.toLocaleString()}
                          </td>
                        </tr>
                      </tbody>
                    </table>
                  </div>
                )}
              </div>
            </div>
          )}
        </div>
      </div>
    </div>
  );
};
