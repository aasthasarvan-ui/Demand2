import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  Building2,
  Calendar,
  Check,
  CheckCircle2,
  ClipboardCheck,
  Copy,
  Download,
  FileSpreadsheet,
  MessageSquare,
  PlusCircle,
  RotateCcw,
  Search,
  SlidersHorizontal,
  Sparkles,
  Trash2,
  Truck,
  Upload,
  X,
} from 'lucide-react';
import {
  ArchiveRecord,
  CleanedOrderRow,
  PartyRouteMasterEntry,
  PersistedSapBillingParsedPayload,
  PersistedSapBillingRecoSnapshot,
  QuickPlanMode,
  SapBillingExcelLine,
  SapBillingLineAuditRow,
  SapBillingLineAuditStatus,
  SapBillingMatchedLineObd,
  SapBillingPlantSyncItem,
  SapBillingRecoCategory,
  SapBillingReconcileResult,
  VehicleDirectoryEntry,
} from '../types/demand';
import { copyTextToClipboard } from '../utils/clipboard';
import {
  formatDispatchChannelLabel,
  formatDisplayDate,
  formatDisplayDateTime,
  localDateIso,
  normalizePlantCode,
  normalizeSkuKey,
} from '../utils/demandEngine';
import {
  exportSapVl06oDateSummaryExcel,
  inspectBillingSpreadsheetHeaders,
  loadSapColumnMapping,
  parseSapBillingReportFile,
  SapBillingColumnOverrides,
  saveSapColumnMapping,
} from '../utils/excelIO';
import {
  buildUnmatchedSapDemandGroups,
  isCustomFeedFg500014Family,
  parseWhatsAppOrderMessage,
  reconcileSapBillingAgainstArchive,
} from '../utils/opsEngine';
import { getSpreadsheetFileAccept } from '../utils/watchFolderSync';

/* =========================================================
   1. WHATSAPP ORDER-TEXT AUTO-PARSER MODAL (QUICK INPUT DIRECT)
   ========================================================= */

interface WhatsAppOrderParserModalProps {
  open: boolean;
  onClose: () => void;
  cleanedData: CleanedOrderRow[];
  archive: ArchiveRecord[];
  vehicleDirectory: VehicleDirectoryEntry[];
  defaultBagWeightKg: number;
  onApplyDraft: (draft: {
    tokensText: string;
    vehicleNo?: string;
    routeFilter?: string;
    planMode?: QuickPlanMode;
    posCode?: string;
  }) => void;
}

export const WhatsAppOrderParserModal: React.FC<WhatsAppOrderParserModalProps> = ({
  open,
  onClose,
  cleanedData,
  archive,
  vehicleDirectory,
  defaultBagWeightKg,
  onApplyDraft,
}) => {
  const [rawText, setRawText] = useState('');

  const parsed = useMemo(() => {
    if (!open || !rawText.trim()) return null;
    return parseWhatsAppOrderMessage(rawText, cleanedData, archive, {
      vehicleDirectory,
      defaultBagWeightKg,
    });
  }, [open, rawText, cleanedData, archive, vehicleDirectory, defaultBagWeightKg]);

  const matchedVehicleEntry = useMemo(() => {
    if (!parsed?.detectedVehicleNo) return null;
    return (
      vehicleDirectory.find(
        (v) => v.vehicleNo.trim().toUpperCase() === parsed.detectedVehicleNo.trim().toUpperCase()
      ) || null
    );
  }, [parsed?.detectedVehicleNo, vehicleDirectory]);

  if (!open) return null;

  const handleFillSample = () => {
    const sampleVeh = vehicleDirectory[0]?.vehicleNo || 'HR38X1446';
    const sampleTokens: string[] = [];
    for (const r of cleanedData) {
      if ((Number(r.openQuantity) || 0) <= 0) continue;
      const tok = r.agency?.trim() || r.drCode?.trim();
      if (tok && !sampleTokens.includes(tok)) sampleTokens.push(tok);
      if (sampleTokens.length >= 3) break;
    }
    const routeHint = cleanedData.find((r) => (Number(r.openQuantity) || 0) > 0 && r.route)?.route || 'R-1';
    setRawText(
      `Route ${routeHint} Gaadi ${sampleVeh}: ${
        sampleTokens.length > 0 ? sampleTokens.join(', ') : '81, 14, 205'
      }`
    );
  };

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/50 flex items-center justify-center p-4 no-print">
      <div className="bg-white border border-slate-200 rounded-lg shadow-xl max-w-2xl w-full max-h-[90vh] flex flex-col overflow-hidden">
        <div className="px-5 py-3.5 border-b border-slate-200 flex items-center justify-between gap-3 shrink-0">
          <div className="flex items-center gap-2">
            <MessageSquare className="w-4 h-4 text-emerald-700" />
            <div>
              <h2 className="text-sm font-semibold text-slate-900">
                WhatsApp / Broker Order Auto-Parser
              </h2>
              <p className="text-[11px] text-slate-500">
                Kachcha WhatsApp message paste karein — Route, Gaadi, Channel/POS aur Parties seedhe pakad ke Quick Input mein bhar dega.
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-1 text-slate-400 hover:text-slate-700 rounded"
            aria-label="Close WhatsApp parser"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="p-5 space-y-4 overflow-y-auto flex-1 text-xs">
          <div className="space-y-1.5">
            <div className="flex items-center justify-between">
              <label htmlFor="wa-modal-input" className="font-semibold text-slate-700">
                Paste WhatsApp / SMS / Broker Order Text
              </label>
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={handleFillSample}
                  className="text-[11px] font-medium text-blue-700 hover:underline"
                >
                  Insert Example Format
                </button>
                {rawText && (
                  <button
                    type="button"
                    onClick={() => setRawText('')}
                    className="inline-flex items-center gap-1 text-[11px] text-slate-500 hover:text-slate-900"
                  >
                    <RotateCcw className="w-3 h-3" />
                    Clear
                  </button>
                )}
              </div>
            </div>
            <textarea
              id="wa-modal-input"
              rows={4}
              autoFocus
              value={rawText}
              onChange={(e) => setRawText(e.target.value)}
              placeholder={`Example:\nR-04 Gaadi HR38X1446 (or 1446): AG 81 - 120 bag, AG 14, DR105\nYa: POS POS-101 Gaadi PB10AB1234: 205 210`}
              className="w-full px-3 py-2.5 border border-slate-300 rounded-md font-mono-num bg-amber-50/40 focus:outline-none focus:ring-2 focus:ring-emerald-600"
            />
          </div>

          {parsed ? (
            <div className="space-y-3 bg-slate-50 border border-slate-200 rounded-md p-3.5">
              {/* Detected Entities */}
              <div className="grid grid-cols-2 sm:grid-cols-4 gap-2">
                <div className="bg-white border border-slate-200 rounded p-2">
                  <div className="text-[10px] text-slate-500 uppercase">Route</div>
                  <div className="font-mono-num font-bold text-slate-900 mt-0.5">
                    {parsed.detectedRoute || 'All / Auto'}
                  </div>
                </div>
                <div className="bg-white border border-slate-200 rounded p-2">
                  <div className="text-[10px] text-slate-500 uppercase">Vehicle No</div>
                  <div className="font-mono-num font-bold text-blue-800 mt-0.5 truncate">
                    {parsed.detectedVehicleNo || 'Not detected'}
                  </div>
                  {matchedVehicleEntry && (
                    <div className="text-[10px] text-emerald-700 truncate">
                      {matchedVehicleEntry.transporterName || matchedVehicleEntry.driverName}
                    </div>
                  )}
                </div>
                <div className="bg-white border border-slate-200 rounded p-2">
                  <div className="text-[10px] text-slate-500 uppercase">Channel / POS</div>
                  <div className="font-semibold text-slate-900 mt-0.5 truncate">
                    {parsed.detectedChannel
                      ? formatDispatchChannelLabel(parsed.detectedChannel, parsed.detectedPosCode)
                      : 'Auto / Standard'}
                  </div>
                </div>
                <div className="bg-white border border-slate-200 rounded p-2">
                  <div className="text-[10px] text-slate-500 uppercase">Est. Total Load</div>
                  <div className="font-mono-num font-bold text-emerald-800 mt-0.5">
                    {parsed.estimatedBags} Bags · {parsed.estimatedMt.toFixed(2)} MT
                  </div>
                </div>
              </div>

              {/* Matched Parties */}
              {parsed.matchedParties.length > 0 ? (
                <div className="space-y-1.5">
                  <div className="text-[11px] font-semibold text-emerald-900 flex items-center gap-1">
                    <CheckCircle2 className="w-3.5 h-3.5 text-emerald-700" />
                    Matched Pending Parties ({parsed.matchedParties.length} in loading order)
                  </div>
                  <div className="max-h-44 overflow-y-auto bg-white border border-slate-200 rounded divide-y divide-slate-100">
                    {parsed.matchedParties.map((m) => (
                      <div
                        key={m.token + m.drCode}
                        className="px-3 py-1.5 flex items-center justify-between gap-2"
                      >
                        <div className="min-w-0 flex items-center gap-2">
                          <span className="font-mono-num font-bold text-slate-900 shrink-0">
                            {m.token}
                          </span>
                          <span className="font-mono-num text-slate-400 shrink-0">
                            {m.drCode}
                          </span>
                          <span className="truncate font-medium text-slate-800">
                            {m.partyName}
                          </span>
                        </div>
                        <div className="font-mono-num shrink-0 text-right">
                          <span className="text-slate-500 mr-2">{m.route || '—'}</span>
                          <strong className="text-slate-900">{m.availQty}b</strong>
                          <span className="text-slate-500 ml-1">({m.availMt.toFixed(2)}T)</span>
                          {m.hintQty && (
                            <span className="ml-1.5 px-1.5 py-0.5 rounded bg-blue-50 text-blue-800 text-[10px]">
                              msg:{m.hintQty}
                            </span>
                          )}
                        </div>
                      </div>
                    ))}
                  </div>
                </div>
              ) : (
                <div className="p-3 bg-amber-50 border border-amber-200 rounded text-amber-900">
                  Is message se koi unplanned pending AG/DR/SO match nahi hua. Check karein ki pending order file loaded hai aur party already archived to nahi hai.
                </div>
              )}

              {parsed.unmatchedTokens.length > 0 && (
                <div className="text-[11px] text-amber-800 font-medium">
                  Unmatched tokens/numbers:{' '}
                  <span className="font-mono-num">{parsed.unmatchedTokens.join(', ')}</span>
                </div>
              )}
            </div>
          ) : (
            <div className="p-4 border border-dashed border-slate-200 rounded text-center text-slate-500">
              <Sparkles className="w-5 h-5 text-emerald-600 mx-auto mb-1" />
              Message paste karte hi live party match, route, gaadi aur total MT yahan dikhega.
            </div>
          )}
        </div>

        <div className="px-5 py-3 border-t border-slate-200 bg-slate-50 flex items-center justify-end gap-2">
          <button
            type="button"
            onClick={onClose}
            className="px-3.5 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-100 rounded-md"
          >
            Cancel
          </button>
          <button
            type="button"
            disabled={!parsed || parsed.extractedTokens.length === 0}
            onClick={() => {
              if (!parsed) return;
              onApplyDraft({
                tokensText: parsed.extractedTokens.join(' '),
                vehicleNo: parsed.detectedVehicleNo || undefined,
                routeFilter: parsed.detectedRoute || undefined,
                planMode: parsed.detectedChannel || undefined,
                posCode: parsed.detectedPosCode || undefined,
              });
              onClose();
            }}
            className="inline-flex items-center gap-1.5 px-4 py-1.5 text-xs font-semibold text-white bg-emerald-700 hover:bg-emerald-800 disabled:opacity-45 rounded-md"
          >
            <Truck className="w-3.5 h-3.5" />
            Load {parsed?.extractedTokens.length || 0} Parties into Quick Input
          </button>
        </div>
      </div>
    </div>
  );
};

/* =========================================================
   2. SAP VL06O / BILLING EXCEL AUTO-RECONCILER MODAL
   ========================================================= */

export interface SapBillingMismatchSyncItem {
  demandId: string;
  salesOrder: string;
  drCode: string;
  materialCode: string;
  sapBilledQty: number;
  obdNo?: string;
  plantCode?: string;
}

interface SapBillingReconcilerModalProps {
  open: boolean;
  embedded?: boolean;
  onClose: () => void;
  archive: ArchiveRecord[];
  backupDemandIds?: Set<string>;
  cleanedData?: CleanedOrderRow[];
  partyRouteMaster?: PartyRouteMasterEntry[];
  historicalObdNos?: string[];
  initialSnapshot?: PersistedSapBillingRecoSnapshot | null;
  initialSubTab?: 'matches' | 'mismatches' | 'unmatched' | 'date_summary' | 'detailed_audit';
  onPersistSnapshot?: (snap: PersistedSapBillingRecoSnapshot) => void;
  defaultBagWeightKg?: number;
  onApplyMatchedObds: (
    pairs: Array<{
      demandId: string;
      obdNo: string;
      obdDateIso?: string;
      matchedLineObds?: SapBillingMatchedLineObd[];
    }>
  ) => void;
  onSyncMismatchPlannedQty?: (items: SapBillingMismatchSyncItem[]) => void;
  onSyncSapPlants?: (items: SapBillingPlantSyncItem[]) => void;
  onCreateDemandsFromSap?: (
    groups: Array<{
      vehicleNo: string;
      route: string;
      demandDateIso: string;
      rows: SapBillingExcelLine[];
    }>,
    opts?: { openDemandView?: boolean }
  ) => number;
  onMergeUnmatchedIntoDemand?: (
    demandId: string,
    rows: SapBillingExcelLine[],
    opts?: { openDemandView?: boolean }
  ) => boolean;
  onMarkCarryForwardNextDay?: (demandIds: string[], reason?: string) => void;
  onFixDemandVehicles?: (
    fixes: Array<{ demandId: string; oldVehicleNo: string; newVehicleNo: string }>
  ) => void;
  onDeleteStaleSapDemands?: (demandIds: string[]) => void;
  onLoadDemand?: (demandId: string) => void;
  onOpenFullReco360?: () => void;
  watchSyncInfo?: {
    active: boolean;
    needsPermissionResume?: boolean;
    folderLabel?: string;
    scanning?: boolean;
    onSyncWatchFolder: () => void;
    onOpenWatchModal?: () => void;
  };
}

const SapBillingReconcilerModalInner: React.FC<SapBillingReconcilerModalProps> = React.memo(({
  open,
  embedded = false,
  onClose,
  archive,
  backupDemandIds,
  cleanedData = [],
  partyRouteMaster = [],
  historicalObdNos = [],
  initialSnapshot = null,
  initialSubTab,
  onPersistSnapshot,
  defaultBagWeightKg = 50,
  onApplyMatchedObds,
  onSyncMismatchPlannedQty,
  onSyncSapPlants,
  onCreateDemandsFromSap,
  onMergeUnmatchedIntoDemand,
  onMarkCarryForwardNextDay,
  onFixDemandVehicles,
  onDeleteStaleSapDemands,
  onLoadDemand,
  onOpenFullReco360,
  watchSyncInfo,
}) => {
  const fileRef = useRef<HTMLInputElement | null>(null);
  const lastUploadedFileRef = useRef<File | null>(null);
  const lastHydratedSnapIdRef = useRef<string>('');
  const lastRecoRunSigRef = useRef<{
    contextKey: string;
    archiveRef: ArchiveRecord[];
    backupIdsRef: Set<string> | undefined;
  } | null>(null);
  const lastDemandSelectionContextRef = useRef<string>('');
  const seenEligibleDemandIdsRef = useRef<Set<string>>(new Set());
  const lastUnmatchedSelectionContextRef = useRef<string>('');
  const seenUnmatchedGroupKeysRef = useRef<Set<string>>(new Set());
  const [showAllAuditRows, setShowAllAuditRows] = useState(false);
  const [showAllUnmatchedRows, setShowAllUnmatchedRows] = useState(false);
  const [parsedPayload, setParsedPayload] =
    useState<PersistedSapBillingParsedPayload | null>(null);
  const [selectedQtyCol, setSelectedQtyCol] = useState<number>(-1);
  const [vl06oPlantOverride, setVl06oPlantOverride] = useState<string>('');
  const [result, setResult] = useState<SapBillingReconcileResult | null>(null);
  const [snapshotMeta, setSnapshotMeta] = useState<{
    source: 'WATCH' | 'MANUAL';
    capturedAtIso: string;
    autoPunchedCount?: number;
    autoCreatedCount?: number;
  } | null>(null);
  const [errorMsg, setErrorMsg] = useState('');
  const [showHeaderMapper, setShowHeaderMapper] = useState(false);
  const [rawFileHeaders, setRawFileHeaders] = useState<string[]>([]);
  const [billingColMap, setBillingColMap] = useState<SapBillingColumnOverrides>(() => {
    const saved = loadSapColumnMapping();
    return {
      billingObd: saved.billingObd || '',
      billingSo: saved.billingSo || '',
      billingDr: saved.billingDr || '',
      billingParty: saved.billingParty || '',
      billingMat: saved.billingMat || '',
      billingQty: saved.billingQty || '',
      billingVeh: saved.billingVeh || '',
      billingDate: saved.billingDate || '',
      billingRoute: saved.billingRoute || '',
      billingAg: saved.billingAg || '',
      billingPos: saved.billingPos || '',
      billingPlant: saved.billingPlant || '',
    };
  });
  const [activeSubTab, setActiveSubTab] = useState<
    'matches' | 'mismatches' | 'unmatched' | 'date_summary' | 'detailed_audit'
  >('matches');
  const [auditStatusFilter, setAuditStatusFilter] = useState<string>('ALL');
  const [auditSearch, setAuditSearch] = useState<string>('');
  const [auditOnlyToday, setAuditOnlyToday] = useState<boolean>(false);
  const [dateSummaryFilter, setDateSummaryFilter] = useState<string>('ALL');
  const [dateScopeMode, setDateScopeMode] = useState<
    'ACTIVE_OPEN' | 'SINGLE_DATE' | 'DATE_RANGE' | 'ALL_DATES'
  >(() => {
    try {
      const saved = localStorage.getItem('gd_vl06o_date_scope_v1');
      if (
        saved === 'ACTIVE_OPEN' ||
        saved === 'SINGLE_DATE' ||
        saved === 'DATE_RANGE' ||
        saved === 'ALL_DATES'
      ) {
        return saved;
      }
    } catch {
      /* ignore */
    }
    return 'ACTIVE_OPEN';
  });
  const [customViewDateIso, setCustomViewDateIso] = useState<string>(() => localDateIso());
  const [customRangeFromIso, setCustomRangeFromIso] = useState<string>(() => localDateIso());
  const [customRangeToIso, setCustomRangeToIso] = useState<string>(() => localDateIso());
  const [hidePriorObdDone, setHidePriorObdDone] = useState<boolean>(() => {
    try {
      const saved = localStorage.getItem('gd_vl06o_hide_prior_obd_v1');
      return saved === null ? true : saved === 'true';
    } catch {
      return true;
    }
  });
  const [recoDateIso, setRecoDateIso] = useState<string>(() => localDateIso());
  const updateDateScopeMode = (
    next: 'ACTIVE_OPEN' | 'SINGLE_DATE' | 'DATE_RANGE' | 'ALL_DATES'
  ) => {
    setDateScopeMode(next);
    try {
      localStorage.setItem('gd_vl06o_date_scope_v1', next);
    } catch {
      /* ignore */
    }
  };
  const updateHidePriorObdDone = (next: boolean) => {
    setHidePriorObdDone(next);
    try {
      localStorage.setItem('gd_vl06o_hide_prior_obd_v1', String(next));
    } catch {
      /* ignore */
    }
  };
  const [selectedDemands, setSelectedDemands] = useState<Set<string>>(() => new Set());
  const [unmatchedGroupBy, setUnmatchedGroupBy] = useState<
    'VEHICLE_TRIP_WISE' | 'VEHICLE_ELSE_OBD' | 'OBD_ONLY'
  >('VEHICLE_TRIP_WISE');
  const [manualSplitKeys, setManualSplitKeys] = useState<Set<string>>(() => new Set());
  const [unmatchedViewMode, setUnmatchedViewMode] = useState<'grouped' | 'raw'>('grouped');
  const [directDemandDate, setDirectDemandDate] = useState<string>(() => localDateIso());
  const [selectedUnmatchedGroups, setSelectedUnmatchedGroups] = useState<Set<string>>(
    () => new Set()
  );
  const [groupEdits, setGroupEdits] = useState<
    Record<string, { vehicleNo?: string; route?: string }>
  >({});
  const KEPT_DEMAND_AUDIT_STORAGE_KEY = 'sap_vl06o_kept_demand_audit_v1';
  const [keptDemandAuditKeys, setKeptDemandAuditKeys] = useState<Set<string>>(() => {
    try {
      const raw = localStorage.getItem(KEPT_DEMAND_AUDIT_STORAGE_KEY);
      if (!raw) return new Set();
      const parsed = JSON.parse(raw);
      return Array.isArray(parsed)
        ? new Set(parsed.filter((x): x is string => typeof x === 'string'))
        : new Set();
    } catch {
      return new Set();
    }
  });

  const persistKeptDemandKeys = (next: Set<string>) => {
    setKeptDemandAuditKeys(next);
    try {
      localStorage.setItem(
        KEPT_DEMAND_AUDIT_STORAGE_KEY,
        JSON.stringify(Array.from(next).slice(-600))
      );
    } catch {
      // ignore storage quota error
    }
  };

  const makeAuditKeepKey = (r: SapBillingLineAuditRow) =>
    `${r.auditId}||${r.auditStatus}||${r.plannedQty}||${r.sapBilledQty}||${(
      r.vehicleNo || ''
    ).toUpperCase()}->${(r.sapVehicleNo || '').toUpperCase()}`;

  const toggleKeepDemandRow = (r: SapBillingLineAuditRow) => {
    const k = makeAuditKeepKey(r);
    const next = new Set(keptDemandAuditKeys);
    if (next.has(k)) next.delete(k);
    else next.add(k);
    persistKeptDemandKeys(next);
  };

  const keepAllAuditRows = (rows: SapBillingLineAuditRow[]) => {
    if (rows.length === 0) return;
    const next = new Set(keptDemandAuditKeys);
    for (const r of rows) next.add(makeAuditKeepKey(r));
    persistKeptDemandKeys(next);
  };

  const clearKeptAuditRows = (rows: SapBillingLineAuditRow[]) => {
    if (rows.length === 0) return;
    const next = new Set(keptDemandAuditKeys);
    for (const r of rows) next.delete(makeAuditKeepKey(r));
    persistKeptDemandKeys(next);
  };

  const availablePlantOptions = useMemo(() => {
    const set = new Set<string>(['2100', '2800']);
    for (const r of cleanedData) {
      const p = normalizePlantCode(r.plantCode);
      if (p) set.add(p);
    }
    for (const r of archive) {
      const p = normalizePlantCode(r.plantCode);
      if (p) set.add(p);
    }
    for (const ln of parsedPayload?.lines || []) {
      const p = normalizePlantCode(ln.plantCode);
      if (p) set.add(p);
    }
    if (vl06oPlantOverride) set.add(vl06oPlantOverride);
    return Array.from(set).sort();
  }, [cleanedData, archive, parsedPayload, vl06oPlantOverride]);

  const runReconcileForQtyCol = (
    payload: PersistedSapBillingParsedPayload,
    qtyColIndex: number,
    archiveSource: ArchiveRecord[] = archive,
    recoDateOverride?: string,
    plantOverrideArg?: string
  ): SapBillingReconcileResult => {
    const chosenOpt = payload.qtyColumnOptions.find((o) => o.colIndex === qtyColIndex);
    const activePlant = normalizePlantCode(
      plantOverrideArg !== undefined ? plantOverrideArg : vl06oPlantOverride
    );
    const adjustedLines =
      qtyColIndex >= 0
        ? payload.lines.map((ln) => ({
            ...ln,
            billedQty: ln.numericByCol ? ln.numericByCol[qtyColIndex] ?? 0 : ln.billedQty,
          }))
        : payload.lines;

    const effectiveDate = recoDateOverride || recoDateIso;
    const contextKey = `${payload.fileName}::${payload.lines.length}::${qtyColIndex}::${effectiveDate}::${activePlant}`;
    lastRecoRunSigRef.current = {
      contextKey,
      archiveRef: archiveSource,
      backupIdsRef: backupDemandIds,
    };

    const rec = reconcileSapBillingAgainstArchive(
      adjustedLines,
      archiveSource,
      payload.fileName,
      {
        detectedQtyHeader: chosenOpt?.header || '',
        detectedSoHeader: payload.detectedSoHeader,
        detectedObdHeader: payload.detectedObdHeader,
        detectedMatHeader: payload.detectedMatHeader,
        recoDateIso: effectiveDate,
        vl06oPlantOverride: activePlant || undefined,
        backupDemandIds,
      }
    );
    setResult(rec);

    const eligibleIds = new Set<string>();
    const allMatchIds = new Set<string>();
    for (const m of rec.demandMatches) {
      allMatchIds.add(m.demandId);
      if (m.suggestedObdNos.length > 0 && (!m.existingObdNo || m.needsObdUpdate)) {
        eligibleIds.add(m.demandId);
      }
    }

    if (lastDemandSelectionContextRef.current !== contextKey) {
      lastDemandSelectionContextRef.current = contextKey;
      seenEligibleDemandIdsRef.current = new Set(eligibleIds);
      setSelectedDemands(eligibleIds);
    } else {
      const prevSeen = seenEligibleDemandIdsRef.current;
      setSelectedDemands((prev) => {
        const next = new Set<string>();
        prev.forEach((id) => {
          if (allMatchIds.has(id)) next.add(id);
        });
        eligibleIds.forEach((id) => {
          if (!prevSeen.has(id)) next.add(id);
        });
        if (next.size === prev.size && Array.from(next).every((id) => prev.has(id))) {
          return prev;
        }
        return next;
      });
      seenEligibleDemandIdsRef.current = new Set(eligibleIds);
    }
    return rec;
  };

  useEffect(() => {
    if (!open || !initialSnapshot) return;
    const snapKey = `${initialSnapshot.savedAtIso}::${initialSnapshot.fileName || initialSnapshot.parsedPayload.fileName}::${initialSnapshot.source}`;
    if (lastHydratedSnapIdRef.current !== snapKey) {
      lastHydratedSnapIdRef.current = snapKey;
      const snapPlant = normalizePlantCode(
        initialSnapshot.vl06oPlantOverride || initialSnapshot.result?.vl06oPlantOverride
      );
      const snapDate = initialSnapshot.recoDateIso || localDateIso();
      setParsedPayload(initialSnapshot.parsedPayload);
      setRawFileHeaders(initialSnapshot.parsedPayload.detectedHeaders || []);
      setSelectedQtyCol(initialSnapshot.selectedQtyCol);
      setVl06oPlantOverride(snapPlant);
      setRecoDateIso(snapDate);
      setSnapshotMeta({
        source: initialSnapshot.source,
        capturedAtIso: initialSnapshot.savedAtIso,
        autoPunchedCount: initialSnapshot.autoPunchedCount,
        autoCreatedCount: initialSnapshot.autoCreatedCount,
      });
      setManualSplitKeys(new Set());
      runReconcileForQtyCol(
        initialSnapshot.parsedPayload,
        initialSnapshot.selectedQtyCol,
        archive,
        snapDate,
        snapPlant
      );
      if (initialSubTab) {
        setActiveSubTab(initialSubTab);
      } else if (initialSnapshot.result.mismatches.length > 0) {
        setActiveSubTab('mismatches');
      } else if (
        initialSnapshot.result.demandMatches.length === 0 &&
        initialSnapshot.result.unmatchedSapRows.length > 0
      ) {
        setActiveSubTab('unmatched');
      } else {
        setActiveSubTab('date_summary');
      }
    } else if (initialSubTab) {
      setActiveSubTab(initialSubTab);
    }
  }, [open, initialSnapshot, initialSubTab]);

  useEffect(() => {
    if (!open || !parsedPayload) return;
    const activePlant = normalizePlantCode(vl06oPlantOverride);
    const contextKey = `${parsedPayload.fileName}::${parsedPayload.lines.length}::${selectedQtyCol}::${recoDateIso}::${activePlant}`;
    const lastSig = lastRecoRunSigRef.current;
    if (
      lastSig &&
      lastSig.contextKey === contextKey &&
      lastSig.archiveRef === archive &&
      lastSig.backupIdsRef === backupDemandIds
    ) {
      return;
    }
    runReconcileForQtyCol(parsedPayload, selectedQtyCol, archive, recoDateIso, vl06oPlantOverride);
  }, [archive, backupDemandIds, open, parsedPayload, selectedQtyCol, recoDateIso, vl06oPlantOverride]);

  const baseUnmatchedGroups = useMemo(() => {
    if (!result || result.unmatchedSapRows.length === 0) return [];
    const effectiveUnmatched = vl06oPlantOverride
      ? result.unmatchedSapRows.map((r) => ({
          ...r,
          plantCode: normalizePlantCode(r.plantCode) || vl06oPlantOverride,
        }))
      : result.unmatchedSapRows;
    return buildUnmatchedSapDemandGroups({
      unmatchedRows: effectiveUnmatched,
      groupBy: unmatchedGroupBy,
      cleanedData,
      archive,
      historicalObdNos,
      partyRouteMaster,
      defaultBagWeightKg,
    });
  }, [
    result,
    vl06oPlantOverride,
    unmatchedGroupBy,
    cleanedData,
    archive,
    historicalObdNos,
    partyRouteMaster,
    defaultBagWeightKg,
  ]);

  const unmatchedGroups = useMemo(() => {
    if (manualSplitKeys.size === 0 || baseUnmatchedGroups.length === 0) {
      return baseUnmatchedGroups;
    }
    const expanded: typeof baseUnmatchedGroups = [];
    for (const g of baseUnmatchedGroups) {
      if (manualSplitKeys.has(g.groupKey) && g.obdNos.length > 1) {
        const splitGroups = buildUnmatchedSapDemandGroups({
          unmatchedRows: g.rows,
          groupBy: 'OBD_ONLY',
          cleanedData,
          archive,
          historicalObdNos,
          partyRouteMaster,
          defaultBagWeightKg,
        }).map((sg, idx) => ({
          ...sg,
          groupKey: `${g.groupKey}::SPLIT_${idx + 1}`,
          tripIndex: idx + 1,
          tripLabel: `Trip ${idx + 1} (Split)`,
        }));
        expanded.push(...splitGroups);
      } else {
        expanded.push(g);
      }
    }
    return expanded;
  }, [
    baseUnmatchedGroups,
    manualSplitKeys,
    cleanedData,
    archive,
    historicalObdNos,
    partyRouteMaster,
    defaultBagWeightKg,
  ]);

  useEffect(() => {
    const activeRecoDate = recoDateIso || localDateIso();
    const ctxKey = `${parsedPayload?.fileName || ''}::${activeRecoDate}::${unmatchedGroupBy}::${normalizePlantCode(vl06oPlantOverride)}`;
    const allKeys = new Set(unmatchedGroups.map((g) => g.groupKey));
    const defaultEligible = new Set(
      unmatchedGroups
        .filter((g) => !(g.docDateIso && g.docDateIso < activeRecoDate))
        .map((g) => g.groupKey)
    );

    if (lastUnmatchedSelectionContextRef.current !== ctxKey) {
      lastUnmatchedSelectionContextRef.current = ctxKey;
      seenUnmatchedGroupKeysRef.current = allKeys;
      setSelectedUnmatchedGroups(defaultEligible);
      return;
    }

    const prevSeen = seenUnmatchedGroupKeysRef.current;
    setSelectedUnmatchedGroups((prev) => {
      const next = new Set<string>();
      prev.forEach((k) => {
        if (allKeys.has(k)) next.add(k);
      });
      defaultEligible.forEach((k) => {
        if (!prevSeen.has(k)) next.add(k);
      });
      if (next.size === prev.size && Array.from(next).every((k) => prev.has(k))) {
        return prev;
      }
      return next;
    });
    seenUnmatchedGroupKeysRef.current = allKeys;
  }, [unmatchedGroups, recoDateIso, parsedPayload?.fileName, unmatchedGroupBy, vl06oPlantOverride]);

  const dateSummaryDerived = useMemo(() => {
    const ds = result?.dateSummary;
    if (!ds) return null;
    const effectiveRecoIso = ds.recoDateIso || ds.todayIso;
    const recoDateLabel = formatDisplayDate(effectiveRecoIso);
    const availableDates = ds.dateBuckets.map((b) => b.dateIso);
    const absentSapAutoRows = ds.demandRows.filter((r) => r.sapAutoObdAbsent);
    const priorObdTotalCount = ds.demandRows.filter(
      (r) => r.alreadyObdEarlier || r.sapAutoObdAbsent || r.obdPunchedNotInFile
    ).length;

    const visibleDateBuckets = ds.dateBuckets.filter((bk) => {
      if (dateScopeMode === 'SINGLE_DATE') {
        return bk.dateIso === (customViewDateIso || effectiveRecoIso);
      }
      if (dateScopeMode === 'DATE_RANGE') {
        if (customRangeFromIso && bk.dateIso < customRangeFromIso) return false;
        if (customRangeToIso && bk.dateIso > customRangeToIso) return false;
        return true;
      }
      if (dateScopeMode === 'ACTIVE_OPEN') {
        if (!hidePriorObdDone) return true;
        return (
          bk.dateIso >= effectiveRecoIso ||
          bk.vl06oMatchedDemands > 0 ||
          bk.vl06oPendingDemands > 0
        );
      }
      return true;
    });

    const hiddenClosedDatesCount = ds.dateBuckets.length - visibleDateBuckets.length;

    const scopeAndPriorFilteredRows = ds.demandRows.filter((dr) => {
      if (
        hidePriorObdDone &&
        (dr.alreadyObdEarlier || dr.sapAutoObdAbsent || dr.obdPunchedNotInFile)
      ) {
        return false;
      }
      if (dateScopeMode === 'SINGLE_DATE') {
        return dr.demandDateIso === (customViewDateIso || effectiveRecoIso);
      }
      if (dateScopeMode === 'DATE_RANGE') {
        if (customRangeFromIso && dr.demandDateIso < customRangeFromIso) return false;
        if (customRangeToIso && dr.demandDateIso > customRangeToIso) return false;
        return true;
      }
      if (dateScopeMode === 'ACTIVE_OPEN') {
        return (
          dr.demandDateIso >= effectiveRecoIso ||
          dr.obdDateIso === effectiveRecoIso ||
          dr.vl06oMatched ||
          (!dr.alreadyObdEarlier && !dr.sapAutoObdAbsent && !dr.obdPunchedNotInFile)
        );
      }
      return true;
    });

    const filteredRows = scopeAndPriorFilteredRows.filter((dr) => {
      if (dateSummaryFilter === 'ALL') return true;
      if (dateSummaryFilter === 'TODAY') return dr.isToday;
      if (dateSummaryFilter === 'BACKDATE') return dr.isBackdate;
      if (dateSummaryFilter === 'TODAY_OBD_TODAY') {
        return dr.recoCategory === 'TODAY_OBD_TODAY';
      }
      if (dateSummaryFilter === 'CARRY_FWD_OBD_TODAY') {
        return dr.recoCategory === 'CARRY_FWD_OBD_TODAY';
      }
      if (dateSummaryFilter === 'TOTAL_OBD_TODAY') {
        return (
          dr.recoCategory === 'TODAY_OBD_TODAY' ||
          dr.recoCategory === 'CARRY_FWD_OBD_TODAY'
        );
      }
      if (dateSummaryFilter === 'CARRY_FWD_NEXT_DAY') {
        return (
          dr.recoCategory === 'CARRY_FWD_NEXT_DAY' ||
          (dr.recoCategory === 'TODAY_OBD_TODAY' && dr.unbilledGapBags > 0) ||
          (dr.recoCategory === 'CARRY_FWD_OBD_TODAY' && dr.unbilledGapBags > 0)
        );
      }
      return dr.demandDateIso === dateSummaryFilter;
    });

    return {
      effectiveRecoIso,
      recoDateLabel,
      availableDates,
      absentSapAutoRows,
      priorObdTotalCount,
      visibleDateBuckets,
      hiddenClosedDatesCount,
      scopeAndPriorFilteredRows,
      filteredRows,
    };
  }, [
    result?.dateSummary,
    dateScopeMode,
    customViewDateIso,
    customRangeFromIso,
    customRangeToIso,
    hidePriorObdDone,
    dateSummaryFilter,
  ]);

  const auditSearchIndex = useMemo(() => {
    const map = new Map<string, string>();
    const rows = result?.lineAuditRows || [];
    for (const row of rows) {
      map.set(
        row.auditId,
        [
          row.demandId,
          row.colorCode,
          row.vehicleNo,
          row.sapVehicleNo,
          row.plannedPlantCode,
          row.sapPlantCode,
          row.plantCode,
          row.drCode,
          row.agNo,
          row.partyName,
          row.salesOrder,
          row.obdNo,
          row.materialCode,
          row.sapMaterialCode,
          row.productDescription,
          row.diagnosisReason,
        ]
          .join(' ')
          .toLowerCase()
      );
    }
    return map;
  }, [result?.lineAuditRows]);

  const auditDerivedStats = useMemo(() => {
    const auditRows = result?.lineAuditRows || [];
    const auditSum = result?.auditSummary;
    const isRowKeptLocal = (row: SapBillingLineAuditRow) =>
      row.isIssue && keptDemandAuditKeys.has(makeAuditKeepKey(row));

    const activeIssueRows: SapBillingLineAuditRow[] = [];
    const keptIssueRows: SapBillingLineAuditRow[] = [];
    const absentSapAuditRows: SapBillingLineAuditRow[] = [];
    const absentDemandIdSet = new Set<string>();
    const nonIssueNoVl06oRows: SapBillingLineAuditRow[] = [];
    let activeNoVl06oFallback = 0;
    let visibleAllAuditCount = 0;
    let extraSapIssueCount = 0;

    const vehSwapFixByDemand = new Map<
      string,
      {
        demandId: string;
        colorCode: string;
        oldVehicleNo: string;
        sapVehicles: Set<string>;
        lineCount: number;
      }
    >();
    const qtyMismatchSyncItems: SapBillingMismatchSyncItem[] = [];
    const plantSyncItems: SapBillingPlantSyncItem[] = [];
    const unbilledLineReturnItems: SapBillingMismatchSyncItem[] = [];
    const noVl06oDemandIdSet = new Set<string>();

    for (const r of auditRows) {
      const kept = isRowKeptLocal(r);
      if (r.isIssue && !kept) activeIssueRows.push(r);
      if (kept) keptIssueRows.push(r);
      if (r.isSapAutoAbsent && Boolean(r.demandId)) {
        absentSapAuditRows.push(r);
        absentDemandIdSet.add(r.demandId);
      }
      if (!r.isIssue && r.auditStatus === 'NO_SAP_MATCH') {
        nonIssueNoVl06oRows.push(r);
      }
      if (r.auditStatus === 'NO_SAP_MATCH' && r.isIssue) {
        activeNoVl06oFallback += 1;
      }
      if (!hidePriorObdDone || r.isIssue || r.auditStatus !== 'NO_SAP_MATCH') {
        visibleAllAuditCount += 1;
      }

      if (!kept) {
        if (r.vehicleMismatch && r.demandId && r.sapVehicleNo) {
          const tokens = r.sapVehicleNo
            .split(/[,;/|]+/)
            .map((s) => s.trim().toUpperCase().replace(/\s+/g, ''))
            .filter(Boolean);
          if (tokens.length > 0) {
            const cur = vehSwapFixByDemand.get(r.demandId) || {
              demandId: r.demandId,
              colorCode: r.colorCode || '',
              oldVehicleNo: (r.vehicleNo || '').trim().toUpperCase(),
              sapVehicles: new Set<string>(),
              lineCount: 0,
            };
            tokens.forEach((t) => cur.sapVehicles.add(t));
            cur.lineCount += 1;
            vehSwapFixByDemand.set(r.demandId, cur);
          }
        }
        if (r.source === 'DEMAND_LINE' && r.sapBilledQty > 0 && Math.abs(r.diffQty) >= 0.001) {
          qtyMismatchSyncItems.push({
            demandId: r.demandId,
            salesOrder: r.salesOrder,
            drCode: r.drCode,
            materialCode: r.materialCode,
            sapBilledQty: r.sapBilledQty,
            obdNo: r.obdNo,
            plantCode: r.sapPlantCode || vl06oPlantOverride || undefined,
          });
        }
        if (
          r.source === 'DEMAND_LINE' &&
          Boolean(r.sapPlantCode || vl06oPlantOverride) &&
          Boolean(r.plantMismatch)
        ) {
          plantSyncItems.push({
            demandId: r.demandId,
            salesOrder: r.salesOrder,
            drCode: r.drCode,
            materialCode: r.materialCode,
            plantCode: r.sapPlantCode || vl06oPlantOverride,
          });
        }
        if (r.source === 'DEMAND_LINE' && r.auditStatus === 'UNBILLED_LINE' && r.plannedQty > 0) {
          unbilledLineReturnItems.push({
            demandId: r.demandId,
            salesOrder: r.salesOrder,
            drCode: r.drCode,
            materialCode: r.materialCode,
            sapBilledQty: 0,
            obdNo: '',
          });
        }
        if (
          r.source === 'DEMAND_LINE' &&
          r.auditStatus === 'NO_SAP_MATCH' &&
          r.isIssue &&
          Boolean(r.demandId)
        ) {
          noVl06oDemandIdSet.add(r.demandId);
        }
        if (r.auditStatus === 'EXTRA_UNPLANNED_SAP' && r.isIssue) {
          extraSapIssueCount += 1;
        }
      }
    }

    const unambiguousVehFixes: Array<{
      demandId: string;
      colorCode: string;
      oldVehicleNo: string;
      newVehicleNo: string;
      lineCount: number;
    }> = [];
    for (const entry of vehSwapFixByDemand.values()) {
      if (entry.sapVehicles.size === 1) {
        const [newVehicleNo] = Array.from(entry.sapVehicles);
        if (newVehicleNo && newVehicleNo !== entry.oldVehicleNo) {
          unambiguousVehFixes.push({
            demandId: entry.demandId,
            colorCode: entry.colorCode,
            oldVehicleNo: entry.oldVehicleNo,
            newVehicleNo,
            lineCount: entry.lineCount,
          });
        }
      }
    }

    const readyToPunchMatches = (result?.demandMatches || []).filter(
      (m) => m.suggestedObdNos.length > 0 && (!m.existingObdNo || m.needsObdUpdate)
    );

    return {
      activeIssueRows,
      keptIssueRows,
      totalAuditIssues: activeIssueRows.length,
      totalRawIssues: activeIssueRows.length + keptIssueRows.length,
      absentSapAuditRows,
      absentSapAuditDemandIds: Array.from(absentDemandIdSet),
      nonIssueNoVl06oRows,
      activeNoVl06oCount: auditSum?.activeNoSapMatchTruckCount ?? activeNoVl06oFallback,
      visibleAllAuditCount,
      vehSwapFixByDemand,
      unambiguousVehFixes,
      qtyMismatchSyncItems,
      plantSyncItems,
      unbilledLineReturnItems,
      noVl06oDemandIds: Array.from(noVl06oDemandIdSet),
      extraSapIssueCount,
      readyToPunchMatches,
    };
  }, [result, keptDemandAuditKeys, hidePriorObdDone, vl06oPlantOverride]);

  const filteredAuditMemo = useMemo(() => {
    const auditRows = result?.lineAuditRows || [];
    const recoDt = result?.dateSummary?.recoDateIso || localDateIso();
    const q = auditSearch.trim().toLowerCase();
    const isRowKeptLocal = (row: SapBillingLineAuditRow) =>
      row.isIssue && keptDemandAuditKeys.has(makeAuditKeepKey(row));

    return auditRows.filter((row: SapBillingLineAuditRow) => {
      if (auditOnlyToday && row.demandDateIso && row.demandDateIso !== recoDt) {
        return false;
      }
      if (auditStatusFilter === 'ISSUES') {
        if (!row.isIssue || isRowKeptLocal(row)) return false;
      } else if (auditStatusFilter === 'KEPT_DEMAND') {
        if (!isRowKeptLocal(row)) return false;
      } else if (auditStatusFilter === 'SAP_ABSENT') {
        if (!row.isSapAutoAbsent) return false;
      } else if (auditStatusFilter === 'VEH_MISMATCH') {
        if (!row.vehicleMismatch) return false;
      } else if (auditStatusFilter === 'PLANT_MISMATCH') {
        if (!row.plantMismatch) return false;
      } else if (auditStatusFilter === 'NO_SAP_MATCH') {
        if (row.auditStatus !== 'NO_SAP_MATCH') return false;
        if (hidePriorObdDone && !q && !row.isIssue) return false;
      } else if (auditStatusFilter !== 'ALL') {
        if (row.auditStatus !== auditStatusFilter) return false;
      } else if (hidePriorObdDone && !q && !row.isIssue && row.auditStatus === 'NO_SAP_MATCH') {
        return false;
      }
      if (!q) return true;
      const hay = auditSearchIndex.get(row.auditId) || '';
      return hay.includes(q);
    });
  }, [
    result?.lineAuditRows,
    result?.dateSummary?.recoDateIso,
    auditSearch,
    auditOnlyToday,
    auditStatusFilter,
    hidePriorObdDone,
    keptDemandAuditKeys,
    auditSearchIndex,
  ]);

  const parseAndApplyFile = async (
    file: File,
    overridesArg?: SapBillingColumnOverrides
  ) => {
    lastUploadedFileRef.current = file;
    setErrorMsg('');
    try {
      const parsed = await parseSapBillingReportFile(file, {
        overrides: overridesArg ?? billingColMap,
        defaultBagWeightKg,
        autoConvertMtToBags: true,
      });
      const payload: PersistedSapBillingParsedPayload = {
        lines: parsed.lines,
        fileName: parsed.fileName,
        detectedSoHeader: parsed.detectedSoHeader,
        detectedObdHeader: parsed.detectedObdHeader,
        detectedMatHeader: parsed.detectedMatHeader,
        detectedDrHeader: parsed.detectedDrHeader,
        detectedVehHeader: parsed.detectedVehHeader,
        detectedPartyHeader: parsed.detectedPartyHeader,
        detectedDateHeader: parsed.detectedDateHeader,
        detectedRouteHeader: parsed.detectedRouteHeader,
        detectedAgHeader: parsed.detectedAgHeader,
        detectedPosHeader: parsed.detectedPosHeader,
        detectedPlantHeader: parsed.detectedPlantHeader,
        detectedHeaders: parsed.detectedHeaders,
        qtyColumnOptions: parsed.qtyColumnOptions,
      };
      setRawFileHeaders(parsed.detectedHeaders);
      setParsedPayload(payload);
      setSelectedQtyCol(parsed.detectedQtyColIndex);
      setGroupEdits({});
      setManualSplitKeys(new Set());
      const detectedDates = Array.from(
        new Set(parsed.lines.map((l) => l.docDateIso).filter((d): d is string => Boolean(d)))
      ).sort();
      const todayStamp = localDateIso();
      const nextRecoDate = detectedDates.includes(todayStamp)
        ? todayStamp
        : detectedDates[detectedDates.length - 1] || todayStamp;
      setRecoDateIso(nextRecoDate);
      setDirectDemandDate(detectedDates.includes(todayStamp) ? todayStamp : detectedDates[0] || todayStamp);
      const hasExcelPlants = parsed.lines.some((l) => Boolean(normalizePlantCode(l.plantCode)));
      const nextPlantOverride = hasExcelPlants ? '' : vl06oPlantOverride;
      if (hasExcelPlants && vl06oPlantOverride) {
        setVl06oPlantOverride('');
      }
      const rec = runReconcileForQtyCol(
        payload,
        parsed.detectedQtyColIndex,
        archive,
        nextRecoDate,
        nextPlantOverride
      );
      const capturedAt = new Date().toISOString();
      lastHydratedSnapIdRef.current = `${capturedAt}::${payload.fileName}::MANUAL`;
      setSnapshotMeta({ source: 'MANUAL', capturedAtIso: capturedAt });
      onPersistSnapshot?.({
        id: `sap_manual_${Date.now()}`,
        savedAtIso: capturedAt,
        source: 'MANUAL',
        fileName: payload.fileName,
        recoDateIso: nextRecoDate,
        selectedQtyCol: parsed.detectedQtyColIndex,
        vl06oPlantOverride: nextPlantOverride || undefined,
        autoPunchedCount: 0,
        autoCreatedCount: 0,
        parsedPayload: payload,
        result: rec,
      });
      setDateSummaryFilter('ALL');
      setActiveSubTab(
        rec.demandMatches.length === 0 && rec.unmatchedSapRows.length > 0 ? 'unmatched' : 'matches'
      );
    } catch (err) {
      try {
        const hdrs = await inspectBillingSpreadsheetHeaders(file);
        if (hdrs.length > 0) {
          setRawFileHeaders(hdrs);
          setShowHeaderMapper(true);
        }
      } catch {
        // ignore header inspect fallback error
      }
      setErrorMsg(
        err instanceof Error
          ? `${err.message} — Agar sheet mein custom headers hain, to neeche Custom Headers Mapper mein column choose karke Save & Re-Parse dabayein.`
          : 'Unable to parse SAP VL06O / Dispatch Register file.'
      );
    }
  };

  const handleUploadFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    await parseAndApplyFile(file);
  };

  const handleApplyCustomHeaderMap = async () => {
    const existing = loadSapColumnMapping();
    saveSapColumnMapping({
      ...existing,
      billingObd: billingColMap.billingObd || '',
      billingSo: billingColMap.billingSo || '',
      billingDr: billingColMap.billingDr || '',
      billingParty: billingColMap.billingParty || '',
      billingMat: billingColMap.billingMat || '',
      billingQty: billingColMap.billingQty || '',
      billingVeh: billingColMap.billingVeh || '',
      billingDate: billingColMap.billingDate || '',
      billingRoute: billingColMap.billingRoute || '',
      billingAg: billingColMap.billingAg || '',
      billingPos: billingColMap.billingPos || '',
      billingPlant: billingColMap.billingPlant || '',
    });
    if (lastUploadedFileRef.current) {
      await parseAndApplyFile(lastUploadedFileRef.current, billingColMap);
    }
    setShowHeaderMapper(false);
  };

  const handleResetCustomHeaderMap = async () => {
    const cleared: SapBillingColumnOverrides = {
      billingObd: '',
      billingSo: '',
      billingDr: '',
      billingParty: '',
      billingMat: '',
      billingQty: '',
      billingVeh: '',
      billingDate: '',
      billingRoute: '',
      billingAg: '',
      billingPos: '',
      billingPlant: '',
    };
    setBillingColMap(cleared);
    const existing = loadSapColumnMapping();
    saveSapColumnMapping({ ...existing, ...cleared });
    if (lastUploadedFileRef.current) {
      await parseAndApplyFile(lastUploadedFileRef.current, cleared);
    }
  };

  if (!open) return null;

  const toggleSelect = (demandId: string) => {
    setSelectedDemands((prev) => {
      const next = new Set(prev);
      if (next.has(demandId)) next.delete(demandId);
      else next.add(demandId);
      return next;
    });
  };

  const toggleUnmatchedGroup = (groupKey: string) => {
    setSelectedUnmatchedGroups((prev) => {
      const next = new Set(prev);
      if (next.has(groupKey)) next.delete(groupKey);
      else next.add(groupKey);
      return next;
    });
  };

  const buildDirectGroupPayload = (g: (typeof unmatchedGroups)[number]) => {
    const edits = groupEdits[g.groupKey];
    return {
      vehicleNo: (edits?.vehicleNo ?? g.vehicleNo).trim().toUpperCase(),
      route: (edits?.route ?? g.route).trim().toUpperCase() || 'ALL',
      demandDateIso: directDemandDate || g.docDateIso || localDateIso(),
      rows: vl06oPlantOverride
        ? g.rows.map((r) => ({
            ...r,
            plantCode: normalizePlantCode(r.plantCode) || vl06oPlantOverride,
          }))
        : g.rows,
    };
  };

  const handleCreateSelectedDirectDemands = (openDemandView = false) => {
    if (!onCreateDemandsFromSap || unmatchedGroups.length === 0) return;
    const picked = unmatchedGroups
      .filter((g) => selectedUnmatchedGroups.has(g.groupKey))
      .map(buildDirectGroupPayload);
    if (picked.length === 0) return;
    onCreateDemandsFromSap(picked, { openDemandView });
  };

  const handleCreateSingleDirectDemand = (g: (typeof unmatchedGroups)[number]) => {
    if (!onCreateDemandsFromSap) return;
    onCreateDemandsFromSap([buildDirectGroupPayload(g)], { openDemandView: true });
  };

  const handleApplySelected = () => {
    if (!result) return;
    const pairs: Array<{
      demandId: string;
      obdNo: string;
      obdDateIso?: string;
      matchedLineObds?: SapBillingMatchedLineObd[];
    }> = [];
    for (const m of result.demandMatches) {
      if (selectedDemands.has(m.demandId) && m.suggestedObdNos.length > 0) {
        pairs.push({
          demandId: m.demandId,
          obdNo: m.suggestedObdNos.join(', '),
          obdDateIso: m.suggestedObdDateIso || recoDateIso,
          matchedLineObds: m.matchedLineObds,
        });
      }
    }
    if (pairs.length === 0) return;
    onApplyMatchedObds(pairs);
    if (!embedded) onClose();
  };

  return (
    <div
      className={
        embedded
          ? 'space-y-4 no-print'
          : 'fixed inset-0 z-50 bg-slate-900/50 flex items-center justify-center p-4 no-print'
      }
    >
      <input
        ref={fileRef}
        type="file"
        accept={getSpreadsheetFileAccept()}
        onChange={handleUploadFile}
        className="hidden"
      />
      <div
        className={
          embedded
            ? 'bg-white border border-slate-200 rounded-lg overflow-hidden flex flex-col'
            : 'bg-white border border-slate-200 rounded-lg shadow-xl max-w-5xl w-full max-h-[90vh] flex flex-col overflow-hidden'
        }
      >
        <div className="px-5 py-3.5 border-b border-slate-200 flex flex-wrap items-center justify-between gap-3 shrink-0">
          <div className="flex items-center gap-2.5">
            <FileSpreadsheet className="w-5 h-5 text-blue-700 shrink-0" />
            <div>
              <h2 className="text-sm font-semibold text-slate-900">
                SAP VL06O / Billing Reconciliation Sheet
              </h2>
              <p className="text-[11px] text-slate-500">
                SAP Delivery / VL06O / VF05N sheet upload karein ya Watch Folder ka live match result yahin dekhein — Delivery Qty match karke OBD punch aur difference pakdein.
              </p>
            </div>
          </div>
          <div className="flex flex-wrap items-center gap-2">
            {watchSyncInfo && (
              <button
                type="button"
                disabled={watchSyncInfo.scanning}
                onClick={watchSyncInfo.onSyncWatchFolder}
                title={
                  watchSyncInfo.folderLabel
                    ? `Watch Folder "${watchSyncInfo.folderLabel}" se VL06O / Billing sheet turant load karein`
                    : 'Watch Folder select / check karke VL06O sheet load karein'
                }
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-emerald-950 bg-emerald-50 border border-emerald-300 hover:bg-emerald-100 rounded-md disabled:opacity-55"
              >
                <RotateCcw className={`w-3.5 h-3.5 text-emerald-700 ${watchSyncInfo.scanning ? 'animate-spin' : ''}`} />
                {watchSyncInfo.needsPermissionResume
                  ? 'Resume Watch & Load VL06O'
                  : watchSyncInfo.scanning
                  ? 'Syncing Folder...'
                  : 'Sync Watch VL06O'}
              </button>
            )}
            {onOpenFullReco360 && (
              <button
                type="button"
                onClick={onOpenFullReco360}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-indigo-950 bg-indigo-50 border border-indigo-200 hover:bg-indigo-100 rounded-md whitespace-nowrap"
              >
                <FileSpreadsheet className="w-3.5 h-3.5 text-indigo-700" />
                360° Full Reco &amp; MIS
              </button>
            )}
            <button
              type="button"
              onClick={() => fileRef.current?.click()}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md"
            >
              <Upload className="w-3.5 h-3.5" />
              {result ? 'Upload Another File' : 'Upload SAP Excel / CSV'}
            </button>
            {embedded ? (
              <button
                type="button"
                onClick={onClose}
                className="px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md"
              >
                Back to Quick Input
              </button>
            ) : (
              <button
                type="button"
                onClick={onClose}
                className="p-1 text-slate-400 hover:text-slate-700 rounded"
                aria-label="Close SAP Reconciler"
              >
                <X className="w-4 h-4" />
              </button>
            )}
          </div>
        </div>

        <div className={embedded ? 'p-5 space-y-4 text-xs' : 'p-5 space-y-4 overflow-y-auto flex-1 text-xs'}>
          {errorMsg && (
            <div className="p-3 bg-red-50 border border-red-200 rounded text-red-800 font-medium flex flex-wrap items-center justify-between gap-2">
              <span>{errorMsg}</span>
              <button
                type="button"
                onClick={() => setShowHeaderMapper((v) => !v)}
                className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold bg-white border border-red-300 text-red-900 rounded hover:bg-red-100 shrink-0"
              >
                <SlidersHorizontal className="w-3 h-3" />
                {showHeaderMapper ? 'Hide Custom Headers' : 'Map Custom Headers'}
              </button>
            </div>
          )}

          {showHeaderMapper && (
            <div className="p-3.5 bg-slate-50 border border-slate-300 rounded-lg space-y-2.5 text-[11px]">
              <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-200 pb-2">
                <div>
                  <div className="font-bold text-slate-900">
                    Custom Headers Mapper (Dispatch Register &amp; VL06O)
                  </div>
                  <div className="text-[10.5px] text-slate-500">
                    Header names kuch bhi hon (Bill No, Challan, Lorry, Consignee, Net Wt MT, Desp Date), yahan 1 baar map karein — Watch Folder bhi isi ko yaad rakhega.
                  </div>
                </div>
                <div className="flex items-center gap-1.5">
                  <button
                    type="button"
                    onClick={() => {
                      void handleResetCustomHeaderMap();
                    }}
                    className="px-2 py-1 text-[11px] font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-100 rounded"
                  >
                    Reset Auto
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      void handleApplyCustomHeaderMap();
                    }}
                    className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded"
                  >
                    <Check className="w-3 h-3" />
                    Save &amp; Re-Parse
                  </button>
                </div>
              </div>
              <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-4 gap-2">
                {(
                  [
                    ['billingObd', 'OBD / Bill / Challan'],
                    ['billingSo', 'Sales Order / Ref'],
                    ['billingDr', 'DR / Party Code'],
                    ['billingAg', 'Agency / AG No'],
                    ['billingPos', 'POS Code / Ship-to POS'],
                    ['billingParty', 'Party Name'],
                    ['billingVeh', 'Vehicle / Gaadi No'],
                    ['billingRoute', 'Route / Zone'],
                    ['billingPlant', 'Plant / Depot'],
                    ['billingMat', 'Material / Grade'],
                    ['billingQty', 'Qty / Bags / Net Wt'],
                    ['billingDate', 'Dispatch / Bill Date'],
                  ] as Array<[keyof SapBillingColumnOverrides, string]>
                ).map(([fieldKey, label]) => {
                  const val = billingColMap[fieldKey] || '';
                  const hdrList =
                    rawFileHeaders.length > 0
                      ? rawFileHeaders
                      : parsedPayload?.detectedHeaders || [];
                  return (
                    <label key={fieldKey} className="space-y-0.5 block">
                      <span className="text-[10px] font-semibold text-slate-600 block">
                        {label}
                      </span>
                      {hdrList.length > 0 ? (
                        <select
                          value={val}
                          onChange={(e) =>
                            setBillingColMap((prev) => ({ ...prev, [fieldKey]: e.target.value }))
                          }
                          className="w-full px-2 py-1 text-[11px] bg-white border border-slate-300 rounded text-slate-900"
                        >
                          <option value="">-- Auto-Detect --</option>
                          {val && !hdrList.includes(val) && <option value={val}>{val}</option>}
                          {hdrList.map((h) => (
                            <option key={h} value={h}>
                              {h}
                            </option>
                          ))}
                        </select>
                      ) : (
                        <input
                          type="text"
                          value={val}
                          onChange={(e) =>
                            setBillingColMap((prev) => ({ ...prev, [fieldKey]: e.target.value }))
                          }
                          placeholder="Exact header name"
                          className="w-full px-2 py-1 text-[11px] bg-white border border-slate-300 rounded text-slate-900"
                        />
                      )}
                    </label>
                  );
                })}
              </div>
            </div>
          )}

          {!result ? (
            <div className="border-2 border-dashed border-slate-300 rounded-lg p-10 text-center space-y-3 bg-slate-50/70">
              <FileSpreadsheet className="w-8 h-8 text-blue-600 mx-auto" />
              <div className="text-sm font-semibold text-slate-900">
                SAP VL06O / Dispatch Register / Billing Excel Upload Karein
              </div>
              <p className="text-xs text-slate-500 max-w-lg mx-auto">
                Header fixed hona zaroori nahi — koi bhi column name ho (Delivery/OBD/Challan/Bill No, Reference/SO, DR/Party, Material/Grade, Vehicle/Gaadi/Lorry, Bags ya MT Net Wt), auto-detect ya <strong>Custom Headers</strong> se 1 click mein map ho jayega.
              </p>
              <div className="flex flex-wrap items-center justify-center gap-2">
                {watchSyncInfo && (
                  <button
                    type="button"
                    disabled={watchSyncInfo.scanning}
                    onClick={watchSyncInfo.onSyncWatchFolder}
                    className="inline-flex items-center gap-2 px-4 py-2 text-xs font-semibold text-emerald-950 bg-emerald-50 border border-emerald-300 hover:bg-emerald-100 rounded-md disabled:opacity-55"
                  >
                    <RotateCcw className={`w-4 h-4 text-emerald-700 ${watchSyncInfo.scanning ? 'animate-spin' : ''}`} />
                    {watchSyncInfo.needsPermissionResume
                      ? 'Resume Folder Permission & Load VL06O'
                      : watchSyncInfo.folderLabel
                      ? `Load From Watch Folder (${watchSyncInfo.folderLabel})`
                      : 'Sync Watch Folder VL06O'}
                  </button>
                )}
                <button
                  type="button"
                  onClick={() => fileRef.current?.click()}
                  className="inline-flex items-center gap-2 px-4 py-2 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md"
                >
                  <Upload className="w-4 h-4" />
                  Choose SAP / Register .xlsx / .csv File
                </button>
                <button
                  type="button"
                  onClick={() => setShowHeaderMapper((v) => !v)}
                  className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-semibold text-slate-700 bg-white border border-slate-300 hover:bg-slate-100 rounded-md"
                >
                  <SlidersHorizontal className="w-3.5 h-3.5" />
                  Custom Headers
                </button>
                {watchSyncInfo?.onOpenWatchModal && (
                  <button
                    type="button"
                    onClick={watchSyncInfo.onOpenWatchModal}
                    className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-semibold text-slate-700 bg-white border border-slate-300 hover:bg-slate-100 rounded-md"
                  >
                    Watch Folder Settings
                  </button>
                )}
              </div>
              {watchSyncInfo && (
                <p className="text-[11px] text-slate-500 max-w-lg mx-auto">
                  Agar aapne pehle Watch Folder me VL06O file sync ki thi (ya browser refresh ke baad permission pause hui hai), to upar <strong>Load From Watch Folder</strong> button dabate hi folder dobara scan hokar result yahin khul jayega.
                </p>
              )}
            </div>
          ) : (
            <>
              {/* Background / Watch Sync Saved Result Banner */}
              {snapshotMeta && (
                <div className="bg-emerald-50/80 border border-emerald-200 rounded-lg px-3.5 py-2 flex flex-wrap items-center justify-between gap-2 text-[11px] text-emerald-950">
                  <div className="flex flex-wrap items-center gap-2">
                    <CheckCircle2 className="w-3.5 h-3.5 text-emerald-700 shrink-0" />
                    <span>
                      <strong>
                        {snapshotMeta.source === 'WATCH'
                          ? 'Background Watch Folder Match Result Loaded'
                          : 'Saved VL06O Match Result'}
                      </strong>{' '}
                      · Captured: <span className="font-mono-num">{formatDisplayDateTime(snapshotMeta.capturedAtIso)}</span>
                      {typeof snapshotMeta.autoPunchedCount === 'number' && snapshotMeta.autoPunchedCount > 0 && (
                        <> · Auto-Punched: <strong className="font-mono-num">{snapshotMeta.autoPunchedCount}</strong></>
                      )}
                      {typeof snapshotMeta.autoCreatedCount === 'number' && snapshotMeta.autoCreatedCount > 0 && (
                        <> · Auto-Created: <strong className="font-mono-num">{snapshotMeta.autoCreatedCount}</strong></>
                      )}
                    </span>
                  </div>
                  <span className="text-[10.5px] text-emerald-800">
                    Dobara Excel upload karne ki zaroorat nahi — naya sheet check karne ke liye upar Upload dabayein.
                  </span>
                </div>
              )}

              {/* Detected VL06O Columns & Qty Column Switcher */}
              {parsedPayload && (
                <div className="bg-blue-50/70 border border-blue-200 rounded-lg px-3.5 py-2.5 flex flex-wrap items-center justify-between gap-3 text-[11px]">
                  <div className="flex flex-wrap items-center gap-x-3 gap-y-1 text-slate-700">
                    <span>
                      OBD/Bill: <strong className="font-mono-num text-slate-900">{result.detectedObdHeader || 'Auto'}</strong>
                    </span>
                    <span>
                      SO/Ref: <strong className="font-mono-num text-slate-900">{result.detectedSoHeader || '—'}</strong>
                    </span>
                    <span>
                      DR: <strong className="font-mono-num text-slate-900">{parsedPayload.detectedDrHeader || '—'}</strong>
                    </span>
                    {parsedPayload.detectedAgHeader && (
                      <span>
                        AG: <strong className="font-mono-num text-slate-900">{parsedPayload.detectedAgHeader}</strong>
                      </span>
                    )}
                    {parsedPayload.detectedPosHeader && (
                      <span>
                        POS: <strong className="font-mono-num text-slate-900">{parsedPayload.detectedPosHeader}</strong>
                      </span>
                    )}
                    {parsedPayload.detectedPlantHeader && (
                      <span>
                        Plant: <strong className="font-mono-num text-slate-900">{parsedPayload.detectedPlantHeader}</strong>
                      </span>
                    )}
                    {parsedPayload.detectedRouteHeader && (
                      <span>
                        Route: <strong className="font-mono-num text-slate-900">{parsedPayload.detectedRouteHeader}</strong>
                      </span>
                    )}
                    <span>
                      Gaadi: <strong className="font-mono-num text-slate-900">{parsedPayload.detectedVehHeader || '—'}</strong>
                    </span>
                    <span>
                      Material: <strong className="font-mono-num text-slate-900">{result.detectedMatHeader || '—'}</strong>
                    </span>
                  </div>
                  <div className="flex flex-wrap items-center gap-2">
                    <button
                      type="button"
                      onClick={() => setShowHeaderMapper((v) => !v)}
                      className={`inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold rounded border ${
                        showHeaderMapper
                          ? 'bg-blue-700 text-white border-blue-700'
                          : 'bg-white text-blue-900 border-blue-300 hover:bg-blue-100'
                      }`}
                    >
                      <SlidersHorizontal className="w-3 h-3" />
                      Custom Headers
                    </button>
                    {parsedPayload.qtyColumnOptions.length > 0 && (
                      <label className="inline-flex items-center gap-2 font-semibold text-blue-900">
                        <span>Qty Column:</span>
                        <select
                          value={selectedQtyCol}
                          onChange={(e) => {
                            const nextCol = Number(e.target.value);
                            setSelectedQtyCol(nextCol);
                            const nextRec = runReconcileForQtyCol(
                              parsedPayload,
                              nextCol,
                              archive,
                              recoDateIso,
                              vl06oPlantOverride
                            );
                            const nowIso = new Date().toISOString();
                            setSnapshotMeta({ source: 'MANUAL', capturedAtIso: nowIso });
                            onPersistSnapshot?.({
                              id: `sap_manual_${Date.now()}`,
                              savedAtIso: nowIso,
                              source: 'MANUAL',
                              fileName: parsedPayload.fileName,
                              recoDateIso,
                              selectedQtyCol: nextCol,
                              vl06oPlantOverride: vl06oPlantOverride || undefined,
                              autoPunchedCount: 0,
                              autoCreatedCount: 0,
                              parsedPayload,
                              result: nextRec,
                            });
                          }}
                          className="px-2 py-1 text-[11px] font-mono-num bg-white border border-blue-300 rounded text-slate-900 focus:outline-none focus:ring-2 focus:ring-blue-600"
                        >
                          {parsedPayload.qtyColumnOptions.map((opt) => (
                            <option key={opt.colIndex} value={opt.colIndex}>
                              {opt.header} (Total: {opt.sampleTotal})
                            </option>
                          ))}
                        </select>
                      </label>
                    )}
                    <label
                      className="inline-flex items-center gap-1.5 font-semibold text-blue-900"
                      title="Agar VL06O sheet sirf ek plant (e.g. 2100) ki hai aur Excel mein Plant column nahi hai, toh yahan Plant select karein"
                    >
                      <Building2 className="w-3.5 h-3.5 text-blue-700" />
                      <span>VL06O Plant:</span>
                      <select
                        value={vl06oPlantOverride}
                        onChange={(e) => {
                          const nextPlant = normalizePlantCode(e.target.value);
                          setVl06oPlantOverride(nextPlant);
                          const nextRec = runReconcileForQtyCol(
                            parsedPayload,
                            selectedQtyCol,
                            archive,
                            recoDateIso,
                            nextPlant
                          );
                          const nowIso = new Date().toISOString();
                          setSnapshotMeta({ source: 'MANUAL', capturedAtIso: nowIso });
                          onPersistSnapshot?.({
                            id: `sap_manual_${Date.now()}`,
                            savedAtIso: nowIso,
                            source: 'MANUAL',
                            fileName: parsedPayload.fileName,
                            recoDateIso,
                            selectedQtyCol,
                            vl06oPlantOverride: nextPlant || undefined,
                            autoPunchedCount: 0,
                            autoCreatedCount: 0,
                            parsedPayload,
                            result: nextRec,
                          });
                        }}
                        className="px-2 py-1 text-[11px] font-mono-num bg-white border border-blue-300 rounded text-slate-900 focus:outline-none focus:ring-2 focus:ring-blue-600"
                      >
                        <option value="">
                          {parsedPayload.detectedPlantHeader ? 'Auto (From Excel)' : 'Auto / No Filter'}
                        </option>
                        {availablePlantOptions.map((pl) => (
                          <option key={pl} value={pl}>
                            {pl}
                          </option>
                        ))}
                      </select>
                    </label>
                  </div>
                </div>
              )}

              {/* Summary KPIs */}
              <div className="grid grid-cols-2 sm:grid-cols-5 border border-slate-200 rounded-lg divide-y sm:divide-y-0 sm:divide-x divide-slate-200 bg-slate-50">
                <div className="p-3">
                  <div className="text-[11px] text-slate-500">File</div>
                  <div className="font-semibold text-slate-900 truncate" title={result.fileName}>
                    {result.fileName}
                  </div>
                  <div className="text-[11px] font-mono-num text-slate-500">
                    {result.totalSapRows} SAP lines
                  </div>
                </div>
                <div className="p-3">
                  <div className="text-[11px] text-slate-500">Demands Matched</div>
                  <div className="text-lg font-bold font-mono-num text-blue-700">
                    {result.demandMatches.length}
                  </div>
                </div>
                <div className="p-3">
                  <div className="text-[11px] text-emerald-700">Ready to Auto-Punch</div>
                  <div className="text-lg font-bold font-mono-num text-emerald-700">
                    {result.readyToPunchCount}
                  </div>
                </div>
                <div className="p-3">
                  <div className="text-[11px] text-red-700">Qty Mismatches</div>
                  <div className="text-lg font-bold font-mono-num text-red-700">
                    {result.mismatches.length}
                  </div>
                </div>
                <div className="p-3">
                  <div className="text-[11px] text-amber-700">Unmatched SAP Lines</div>
                  <div className="text-lg font-bold font-mono-num text-amber-700">
                    {result.unmatchedSapRows.length}
                  </div>
                  {(result.earlierDateUnmatchedBags || 0) > 0 && (
                    <div className="text-[10px] font-mono-num text-slate-600 mt-0.5">
                      Kal Excluded: {(result.earlierDateUnmatchedBags || 0).toLocaleString()} Bags
                    </div>
                  )}
                </div>
              </div>

              {(result.auditSummary?.plantMismatchCount || 0) > 0 && onSyncSapPlants && (
                <div className="bg-indigo-50/90 border border-indigo-300 rounded-lg px-3.5 py-2.5 flex flex-wrap items-center justify-between gap-2 text-xs text-indigo-950">
                  <div className="flex items-start gap-2">
                    <Building2 className="w-4 h-4 text-indigo-700 shrink-0 mt-0.5" />
                    <div>
                      <span className="font-bold">
                        SAP VL06O Plant Shift Detected ({result.auditSummary?.plantMismatchCount} lines):
                      </span>{' '}
                      <span>
                        Pending Order / Planned Demand mein Plant alag tha, par SAP VL06O mein doosre Plant se OBD bill hua hai. 1 click mein Demand Archive, Pending Orders, aur MIS sabhi ko VL06O Plant par sync karein.
                      </span>
                    </div>
                  </div>
                  <button
                    type="button"
                    onClick={() => {
                      const syncList: SapBillingPlantSyncItem[] = (result.lineAuditRows || [])
                        .filter(
                          (r) =>
                            r.source === 'DEMAND_LINE' &&
                            Boolean(r.plantMismatch) &&
                            Boolean(r.sapPlantCode || vl06oPlantOverride)
                        )
                        .map((r) => ({
                          demandId: r.demandId,
                          salesOrder: r.salesOrder,
                          drCode: r.drCode,
                          materialCode: r.materialCode,
                          plantCode: r.sapPlantCode || vl06oPlantOverride,
                        }));
                      if (syncList.length > 0) {
                        onSyncSapPlants(syncList);
                      }
                    }}
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-bold text-white bg-indigo-700 hover:bg-indigo-800 rounded-md whitespace-nowrap"
                  >
                    <Building2 className="w-3.5 h-3.5" />
                    Sync Plant → VL06O ({result.auditSummary?.plantMismatchCount} lines)
                  </button>
                </div>
              )}

              {/* Sub Tabs */}
              <div className="flex flex-wrap items-center gap-2 border-b border-slate-200 pb-2">
                <button
                  type="button"
                  onClick={() => setActiveSubTab('matches')}
                  className={`gd-subtab-btn px-3 py-1.5 rounded-md font-semibold ${
                    activeSubTab === 'matches'
                      ? 'bg-slate-900 text-white'
                      : 'bg-slate-100 text-slate-700 hover:bg-slate-200'
                  }`}
                >
                  Matched Demands ({result.demandMatches.length})
                </button>
                <button
                  type="button"
                  onClick={() => setActiveSubTab('mismatches')}
                  className={`gd-subtab-btn px-3 py-1.5 rounded-md font-semibold ${
                    activeSubTab === 'mismatches'
                      ? 'bg-red-700 text-white'
                      : 'bg-red-50 text-red-800 hover:bg-red-100'
                  }`}
                >
                  Qty Mismatches ({result.mismatches.length})
                </button>
                <button
                  type="button"
                  onClick={() => setActiveSubTab('unmatched')}
                  className={`gd-subtab-btn px-3 py-1.5 rounded-md font-semibold ${
                    activeSubTab === 'unmatched'
                      ? 'bg-amber-700 text-white'
                      : 'bg-amber-50 text-amber-900 hover:bg-amber-100'
                  }`}
                >
                  Unmatched SAP Rows ({result.unmatchedSapRows.length})
                </button>
                <button
                  type="button"
                  onClick={() => setActiveSubTab('date_summary')}
                  className={`gd-subtab-btn inline-flex items-center gap-1.5 px-3 py-1.5 rounded-md font-semibold ${
                    activeSubTab === 'date_summary'
                      ? 'bg-indigo-700 text-white'
                      : 'bg-indigo-50 text-indigo-900 hover:bg-indigo-100'
                  }`}
                >
                  <Calendar className="w-3.5 h-3.5" />
                  <span>Date Reco Sheet (Today vs Backdate)</span>
                  {(result.dateSummary?.backdateTotals.totalDemands || 0) > 0 && (
                    <span
                      className={`px-1.5 py-0.2 rounded text-[10px] font-mono-num ${
                        activeSubTab === 'date_summary'
                          ? 'bg-white text-indigo-800'
                          : 'bg-amber-200 text-amber-950'
                      }`}
                    >
                      {result.dateSummary?.backdateTotals.totalDemands} Back
                    </span>
                  )}
                </button>
                <button
                  type="button"
                  onClick={() => setActiveSubTab('detailed_audit')}
                  className={`gd-subtab-btn inline-flex items-center gap-1.5 px-3 py-1.5 rounded-md font-semibold ${
                    activeSubTab === 'detailed_audit'
                      ? 'bg-purple-800 text-white'
                      : 'bg-purple-50 text-purple-950 hover:bg-purple-100 border border-purple-200'
                  }`}
                >
                  <Search className="w-3.5 h-3.5" />
                  <span>Detailed Audit (Line-by-Line)</span>
                  <span
                    className={`px-1.5 py-0.2 rounded text-[10px] font-mono-num ${
                      activeSubTab === 'detailed_audit'
                        ? 'bg-white text-purple-900'
                        : 'bg-purple-200 text-purple-950'
                    }`}
                  >
                    {result.lineAuditRows?.length || 0}
                  </span>
                </button>
              </div>

              {activeSubTab === 'matches' && (
                <div className="border border-slate-200 rounded-md overflow-x-auto">
                  <table className="w-full border-collapse text-xs">
                    <thead>
                      <tr className="bg-slate-900 text-white">
                        <th className="py-2 px-2.5 text-center w-10">Use</th>
                        <th className="py-2 px-2.5 text-left">Demand ID</th>
                        <th className="py-2 px-2.5 text-left">Colour</th>
                        <th className="py-2 px-2.5 text-left">Gaadi No</th>
                        <th className="py-2 px-2.5 text-center">Lines Matched</th>
                        <th className="py-2 px-2.5 text-right">Planned Qty</th>
                        <th className="py-2 px-2.5 text-right">SAP Billed Qty</th>
                        <th className="py-2 px-2.5 text-left">Existing OBD</th>
                        <th className="py-2 px-2.5 text-left">SAP OBD From Excel</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-200">
                      {result.demandMatches.length === 0 ? (
                        <tr>
                          <td colSpan={9} className="py-8 text-center text-slate-500">
                            No Archive demands matched Sales Orders/DR codes in this SAP sheet.
                          </td>
                        </tr>
                      ) : (
                        result.demandMatches.map((m) => (
                          <tr
                            key={m.demandId}
                            className={m.hasMismatch ? 'bg-red-50/40' : 'hover:bg-slate-50'}
                          >
                            <td className="py-2 px-2.5 text-center">
                              <input
                                type="checkbox"
                                checked={selectedDemands.has(m.demandId)}
                                disabled={m.suggestedObdNos.length === 0}
                                onChange={() => toggleSelect(m.demandId)}
                                className="rounded border-slate-300 text-emerald-700"
                              />
                            </td>
                            <td className="py-2 px-2.5 font-mono-num font-semibold">
                              <div className="flex items-center gap-1.5">
                                {onLoadDemand ? (
                                  <button
                                    type="button"
                                    onClick={() => {
                                      onLoadDemand(m.demandId);
                                      onClose();
                                    }}
                                    className="text-blue-700 hover:underline"
                                  >
                                    {m.demandId}
                                  </button>
                                ) : (
                                  m.demandId
                                )}
                                {m.demandDateIso && (
                                  <span
                                    className={`px-1.5 py-0.2 rounded text-[10px] font-semibold ${
                                      m.demandDateIso < (result.dateSummary?.todayIso || '')
                                        ? 'bg-amber-100 text-amber-900 border border-amber-300'
                                        : 'bg-slate-100 text-slate-700 border border-slate-200'
                                    }`}
                                  >
                                    {m.demandDateIso === result.dateSummary?.todayIso
                                      ? 'TODAY'
                                      : formatDisplayDate(m.demandDateIso)}
                                  </span>
                                )}
                                {m.isFromBackup && (
                                  <span
                                    title="Yesterday/Backdate Backup se match hua (OBD update karte hi original date ke saath safe sync hoga)"
                                    className="px-1.5 py-0.2 rounded text-[9.5px] font-bold bg-purple-100 text-purple-900 border border-purple-300"
                                  >
                                    BACKUP
                                  </span>
                                )}
                              </div>
                            </td>
                            <td className="py-2 px-2.5 font-mono-num font-bold text-slate-800">
                              {m.colorCode}
                            </td>
                            <td className="py-2 px-2.5 font-mono-num font-semibold">
                              {m.vehicleNo}
                            </td>
                            <td className="py-2 px-2.5 text-center font-mono-num">
                              {m.matchedLines} / {m.totalLines}
                            </td>
                            <td className="py-2 px-2.5 text-right font-mono-num">{m.plannedQty}</td>
                            <td
                              className={`py-2 px-2.5 text-right font-mono-num font-bold ${
                                m.hasMismatch ? 'text-red-700' : 'text-emerald-700'
                              }`}
                            >
                              <span>{m.sapBilledQty}</span>
                              {Math.abs(m.sapBilledQty - m.plannedQty) >= 0.001 && (
                                <span
                                  className={`ml-1 px-1 py-0.2 rounded text-[10px] ${
                                    m.sapBilledQty > m.plannedQty
                                      ? 'bg-blue-100 text-blue-900'
                                      : 'bg-red-100 text-red-900'
                                  }`}
                                >
                                  {m.sapBilledQty > m.plannedQty ? '+' : ''}
                                  {Math.round((m.sapBilledQty - m.plannedQty) * 100) / 100}
                                </span>
                              )}
                            </td>
                            <td className="py-2 px-2.5 font-mono-num text-slate-500">
                              {m.existingObdNo || '—'}
                            </td>
                            <td className="py-2 px-2.5 font-mono-num font-bold text-emerald-800">
                              {m.suggestedObdNos.join(', ') || '—'}
                            </td>
                          </tr>
                        ))
                      )}
                    </tbody>
                  </table>
                </div>
              )}

              {activeSubTab === 'mismatches' && (
                <div className="space-y-3">
                  <div className="p-3 bg-amber-50 border border-amber-200 rounded-md flex flex-wrap items-center justify-between gap-3 text-[11px] text-amber-950">
                    <div className="space-y-1 max-w-3xl">
                      <div className="font-bold text-amber-900">
                        VL06O Difference Guide (e.g. Planned 80 vs SAP 100 = +20, ya Planned 100 vs SAP 80 = -20)
                      </div>
                      <p>
                        <strong>Agar SAP Billed 100 dikh raha hai jabki SAP mein 80 bill hua:</strong> Upar{' '}
                        <strong>&ldquo;VL06O Qty Column&rdquo;</strong> dropdown check karein — kahin Excel mein Order/Req/Delivery Qty (`100`) ki jagah{' '}
                        <strong>Actual GI / Picked / Billed Qty (`80`)</strong> alag column mein toh nahi hai (ya 1 click mein column badlein). Neeche{' '}
                        <strong>SAP Excel Rows</strong> column mein exact rows bhi dikh rahi hain.
                      </p>
                      <p>
                        <strong>Agar Demand 100 tha aur SAP 80 bill hua (-20 diff):</strong>{' '}
                        <strong>Sync → 80</strong> dabate hi Archive 80 update hokar bacha 20 Remaining Balance mein khul jayega.
                      </p>
                    </div>
                    {onSyncMismatchPlannedQty &&
                      result.mismatches.some((mm) => !mm.isExtraUnplanned) && (
                        <button
                          type="button"
                          onClick={() => {
                            onSyncMismatchPlannedQty(
                              result.mismatches
                                .filter((mm) => !mm.isExtraUnplanned)
                                .map((mm) => ({
                                  demandId: mm.demandId,
                                  salesOrder: mm.salesOrder,
                                  drCode: mm.drCode,
                                  materialCode: mm.materialCode,
                                  sapBilledQty: mm.sapBilledQty,
                                  obdNo: mm.obdNo,
                                  plantCode: mm.plantCode || vl06oPlantOverride || undefined,
                                }))
                            );
                            onClose();
                          }}
                          className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md whitespace-nowrap shrink-0"
                        >
                          <Check className="w-3.5 h-3.5" />
                          Sync Planned Mismatches (
                          {result.mismatches.filter((mm) => !mm.isExtraUnplanned).length}) → SAP Qty
                        </button>
                      )}
                  </div>

                  <div className="border border-slate-200 rounded-md overflow-x-auto">
                    <table className="w-full border-collapse text-xs">
                      <thead>
                        <tr className="bg-red-900 text-white">
                          <th className="py-2 px-2.5 text-left">Demand / Gaadi</th>
                          <th className="py-2 px-2.5 text-left">Sales Order</th>
                          <th className="py-2 px-2.5 text-left">Party</th>
                          <th className="py-2 px-2.5 text-left">Material</th>
                          <th className="py-2 px-2.5 text-right">Demand Planned</th>
                          <th className="py-2 px-2.5 text-right">SAP Billed</th>
                          <th className="py-2 px-2.5 text-right">Diff</th>
                          <th className="py-2 px-2.5 text-left">OBD &amp; Excel Rows</th>
                          {onSyncMismatchPlannedQty && (
                            <th className="py-2 px-2.5 text-center">Fix / Sync</th>
                          )}
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-200">
                        {result.mismatches.length === 0 ? (
                          <tr>
                            <td
                              colSpan={onSyncMismatchPlannedQty ? 9 : 8}
                              className="py-8 text-center text-emerald-700 font-medium"
                            >
                              All matched SAP billed quantities match your Planned Demand 100%!
                            </td>
                          </tr>
                        ) : (
                          result.mismatches.map((mm, idx) => (
                            <tr key={`${mm.demandId}_${mm.salesOrder}_${idx}`} className="bg-red-50/30">
                              <td className="py-2 px-2.5 font-mono-num">
                                <div>
                                  <strong>{mm.demandId}</strong> · {mm.vehicleNo}
                                </div>
                                {mm.demandDateIso && (
                                  <div className="text-[10px] text-slate-500">
                                    Date: {formatDisplayDate(mm.demandDateIso)}
                                  </div>
                                )}
                              </td>
                              <td className="py-2 px-2.5 font-mono-num">{mm.salesOrder}</td>
                              <td className="py-2 px-2.5">
                                {mm.drCode} · {mm.partyName}
                              </td>
                              <td className="py-2 px-2.5">
                                <span>
                                  {mm.productDescription} ({mm.materialCode})
                                </span>
                                {mm.isExtraUnplanned && (
                                  <span className="ml-1.5 px-1.5 py-0.2 rounded bg-amber-100 text-amber-950 border border-amber-300 text-[9.5px] font-bold">
                                    EXTRA IN SAP
                                  </span>
                                )}
                              </td>
                              <td className="py-2 px-2.5 text-right font-mono-num">{mm.plannedQty}</td>
                              <td className="py-2 px-2.5 text-right font-mono-num font-bold">
                                {mm.sapBilledQty}
                              </td>
                              <td
                                className={`py-2 px-2.5 text-right font-mono-num font-bold ${
                                  mm.diffQty > 0 ? 'text-blue-700' : 'text-red-700'
                                }`}
                              >
                                {mm.diffQty > 0 ? `+${mm.diffQty}` : mm.diffQty}
                              </td>
                              <td className="py-2 px-2.5 font-mono-num">
                                <div>{mm.obdNo || '—'}</div>
                                {mm.matchedRowDetails && (
                                  <div className="text-[10px] text-slate-500 font-sans">
                                    {mm.matchedRowDetails}
                                  </div>
                                )}
                              </td>
                              {onSyncMismatchPlannedQty && (
                                <td className="py-2 px-2.5 text-center whitespace-nowrap">
                                  {mm.isExtraUnplanned ? (
                                    onMergeUnmatchedIntoDemand ? (
                                      <button
                                        type="button"
                                        onClick={() => {
                                          const normDoc = (v: string | undefined) =>
                                            String(v || '')
                                              .trim()
                                              .toUpperCase()
                                              .replace(/^0+/, '');
                                          const normDr = (v: string | undefined) =>
                                            String(v || '')
                                              .trim()
                                              .toUpperCase()
                                              .replace(/^(DR|AG|POS)[-\s:_]*/i, '')
                                              .replace(/[\s-]+/g, '')
                                              .replace(/^0+/, '');
                                          const matchingRows = result.unmatchedSapRows.filter(
                                            (u) =>
                                              (!mm.obdNo ||
                                                normDoc(u.obdNo) === normDoc(mm.obdNo)) &&
                                              (!mm.materialCode ||
                                                normalizeSkuKey(u.materialCode) ===
                                                  normalizeSkuKey(mm.materialCode)) &&
                                              (!mm.drCode ||
                                                normDr(u.drCode) === normDr(mm.drCode))
                                          );
                                          if (matchingRows.length > 0) {
                                            onMergeUnmatchedIntoDemand(mm.demandId, matchingRows, {
                                              openDemandView: false,
                                            });
                                            onClose();
                                          } else {
                                            setActiveSubTab('unmatched');
                                          }
                                        }}
                                        title={`Extra +${mm.sapBilledQty} bags ko Demand ${mm.demandId} me add/merge karein`}
                                        className="px-2 py-1 text-[11px] font-semibold text-white bg-emerald-700 hover:bg-emerald-800 rounded"
                                      >
                                        Merge +{mm.sapBilledQty} → Demand
                                      </button>
                                    ) : (
                                      <button
                                        type="button"
                                        onClick={() => setActiveSubTab('unmatched')}
                                        className="px-2 py-1 text-[11px] font-semibold text-amber-900 bg-amber-100 border border-amber-300 rounded"
                                      >
                                        View Extra
                                      </button>
                                    )
                                  ) : (
                                    <button
                                      type="button"
                                      onClick={() => {
                                        onSyncMismatchPlannedQty([
                                          {
                                            demandId: mm.demandId,
                                            salesOrder: mm.salesOrder,
                                            drCode: mm.drCode,
                                            materialCode: mm.materialCode,
                                            sapBilledQty: mm.sapBilledQty,
                                            obdNo: mm.obdNo,
                                            plantCode: mm.plantCode || vl06oPlantOverride || undefined,
                                          },
                                        ]);
                                        onClose();
                                      }}
                                      title={`Update ${mm.demandId} archive qty from ${mm.plannedQty} to SAP ${mm.sapBilledQty} & mark OBD punched`}
                                      className="px-2 py-1 text-[11px] font-semibold text-blue-800 bg-blue-50 hover:bg-blue-100 border border-blue-300 rounded"
                                    >
                                      Sync → {mm.sapBilledQty}
                                    </button>
                                  )}
                                </td>
                              )}
                            </tr>
                          ))
                        )}
                      </tbody>
                    </table>
                  </div>
                </div>
              )}

              {activeSubTab === 'unmatched' && (
                <div className="space-y-3">
                  {result.unmatchedSapRows.length > 0 && onCreateDemandsFromSap && (
                    <div className="p-3 bg-blue-50/80 border border-blue-200 rounded-lg space-y-2.5">
                      <div className="flex flex-wrap items-center justify-between gap-2">
                        <div>
                          <div className="text-xs font-bold text-blue-950 flex items-center gap-1.5">
                            <PlusCircle className="w-4 h-4 text-blue-700" />
                            Vehicle-Wise Exact Demand Banayein (Bina Double Hue)
                          </div>
                          <p className="text-[11px] text-blue-800 mt-0.5">
                            Jo gaadi / party pehle Demand Archive mein ban chuki hai wo automatically match hokar exclude hai — baaki ek gaadi ke multi-OBD rows ek hi demand me combine honge. Galti se demand bane to header ke <strong>Undo</strong> button se 1 click me wapas karein, ya Demand Archive me jaakar merge karein.
                          </p>
                        </div>
                        <div className="flex flex-wrap items-center gap-2">
                          <button
                            type="button"
                            disabled={selectedUnmatchedGroups.size === 0}
                            onClick={() => handleCreateSelectedDirectDemands(false)}
                            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-blue-900 bg-white border border-blue-300 hover:bg-blue-100 disabled:opacity-45 rounded-md whitespace-nowrap"
                          >
                            <PlusCircle className="w-3.5 h-3.5" />
                            Create {selectedUnmatchedGroups.size} Demand(s)
                          </button>
                          <button
                            type="button"
                            disabled={selectedUnmatchedGroups.size === 0}
                            onClick={() => handleCreateSelectedDirectDemands(true)}
                            className="inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 disabled:opacity-45 rounded-md whitespace-nowrap"
                          >
                            <CheckCircle2 className="w-3.5 h-3.5" />
                            Create &amp; Open Demand View →
                          </button>
                        </div>
                      </div>

                      <div className="flex flex-wrap items-center gap-3 text-[11px] pt-1 border-t border-blue-200/80">
                        <label className="inline-flex items-center gap-1.5 font-semibold text-slate-800">
                          <span>Grouping:</span>
                          <select
                            value={unmatchedGroupBy}
                            onChange={(e) => {
                              setManualSplitKeys(new Set());
                              setUnmatchedGroupBy(
                                e.target.value as
                                  | 'VEHICLE_TRIP_WISE'
                                  | 'VEHICLE_ELSE_OBD'
                                  | 'OBD_ONLY'
                              );
                            }}
                            className="px-2 py-1 border border-blue-300 rounded bg-white text-slate-900"
                          >
                            <option value="VEHICLE_TRIP_WISE">
                              Vehicle + Date (1 Demand / Trip · Multi-OBD Combined)
                            </option>
                            <option value="VEHICLE_ELSE_OBD">
                              Vehicle No (Force 1 Demand per Gaadi + Date)
                            </option>
                            <option value="OBD_ONLY">Alag-Alag SAP OBD No</option>
                          </select>
                        </label>
                        <label className="inline-flex items-center gap-1.5 font-semibold text-slate-800">
                          <Calendar className="w-3.5 h-3.5 text-blue-700" />
                          <span>Demand Date:</span>
                          <input
                            type="date"
                            value={directDemandDate}
                            onChange={(e) => setDirectDemandDate(e.target.value || localDateIso())}
                            className="px-2 py-0.5 border border-blue-300 rounded bg-white font-mono-num text-slate-900"
                          />
                        </label>
                        <div className="inline-flex rounded-md border border-blue-300 overflow-hidden bg-white ml-auto">
                          <button
                            type="button"
                            onClick={() => setUnmatchedViewMode('grouped')}
                            className={`px-2.5 py-1 font-semibold ${
                              unmatchedViewMode === 'grouped'
                                ? 'bg-blue-700 text-white'
                                : 'text-slate-700 hover:bg-slate-50'
                            }`}
                          >
                            Grouped Demands ({unmatchedGroups.length})
                          </button>
                          <button
                            type="button"
                            onClick={() => setUnmatchedViewMode('raw')}
                            className={`px-2.5 py-1 font-semibold ${
                              unmatchedViewMode === 'raw'
                                ? 'bg-blue-700 text-white'
                                : 'text-slate-700 hover:bg-slate-50'
                            }`}
                          >
                            Raw Rows ({result.unmatchedSapRows.length})
                          </button>
                        </div>
                      </div>
                    </div>
                  )}

                  {unmatchedViewMode === 'grouped' &&
                  result.unmatchedSapRows.length > 0 &&
                  onCreateDemandsFromSap ? (
                    <div className="border border-slate-200 rounded-md overflow-x-auto">
                      <table className="w-full border-collapse text-xs">
                        <thead>
                          <tr className="bg-slate-900 text-white">
                            <th className="py-2 px-2.5 text-center w-10">
                              <input
                                type="checkbox"
                                checked={
                                  unmatchedGroups.length > 0 &&
                                  selectedUnmatchedGroups.size === unmatchedGroups.length
                                }
                                onChange={(e) => {
                                  if (e.target.checked) {
                                    setSelectedUnmatchedGroups(
                                      new Set(unmatchedGroups.map((g) => g.groupKey))
                                    );
                                  } else {
                                    setSelectedUnmatchedGroups(new Set());
                                  }
                                }}
                                aria-label="Select all unmatched SAP demand groups"
                              />
                            </th>
                            <th className="py-2 px-2.5 text-left">SAP OBD No(s)</th>
                            <th className="py-2 px-2.5 text-left">Gaadi / Vehicle No</th>
                            <th className="py-2 px-2.5 text-left">Route</th>
                            <th className="py-2 px-2.5 text-left">Party / SO Details</th>
                            <th className="py-2 px-2.5 text-center">Lines</th>
                            <th className="py-2 px-2.5 text-right">Billed Bags</th>
                            <th className="py-2 px-2.5 text-right">Est. MT</th>
                            <th className="py-2 px-2.5 text-center">Quick Action</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-200">
                          {unmatchedGroups.map((g) => {
                            const vehVal = groupEdits[g.groupKey]?.vehicleNo ?? g.vehicleNo;
                            const routeVal = groupEdits[g.groupKey]?.route ?? g.route;
                            const uniqueMats = Array.from(
                              new Set(
                                g.rows
                                  .map((r) => r.materialCode || r.productDescription)
                                  .filter(Boolean)
                              )
                            );
                            const isKalDate = Boolean(
                              g.docDateIso && g.docDateIso < (recoDateIso || localDateIso())
                            );
                            return (
                              <tr
                                key={g.groupKey}
                                className={
                                  isKalDate ? 'bg-amber-50/45 hover:bg-amber-50' : 'hover:bg-slate-50'
                                }
                              >
                                <td className="py-2 px-2.5 text-center">
                                  <input
                                    type="checkbox"
                                    checked={selectedUnmatchedGroups.has(g.groupKey)}
                                    onChange={() => toggleUnmatchedGroup(g.groupKey)}
                                    className="rounded border-slate-300 text-blue-700"
                                  />
                                </td>
                                <td className="py-2 px-2.5 font-mono-num font-bold text-slate-900">
                                  <div>{g.obdNos.join(', ') || '—'}</div>
                                  <div className="flex flex-wrap items-center gap-1 mt-0.5">
                                    {g.tripLabel && (
                                      <span className="px-1.5 py-0.2 rounded bg-indigo-100 text-indigo-900 text-[10px] font-bold border border-indigo-300">
                                        {g.tripLabel}
                                      </span>
                                    )}
                                    {isKalDate && g.docDateIso && (
                                      <span
                                        title="Purane date (Kal) ki OBD default unchecked hai taaki aaj double demand na bane"
                                        className="px-1.5 py-0.2 rounded bg-amber-100 text-amber-950 text-[10px] font-semibold border border-amber-300"
                                      >
                                        Kal ({formatDisplayDate(g.docDateIso)}) · Unchecked
                                      </span>
                                    )}
                                    {g.hasFg500014N && (
                                      <span className="px-1.5 py-0.2 rounded bg-purple-100 text-purple-900 text-[10px] font-bold">
                                        FG500014N*
                                      </span>
                                    )}
                                    {g.existingMatchDemand && (
                                      <span
                                        title={`Purani Demand ${g.existingMatchDemand.demandId} (${g.existingMatchDemand.colorCode}) — ${g.existingMatchDemand.matchReason}`}
                                        className="px-1.5 py-0.2 rounded bg-emerald-100 text-emerald-950 text-[10px] font-bold border border-emerald-300"
                                      >
                                        Purani Demand: {g.existingMatchDemand.demandId} ({g.existingMatchDemand.colorCode})
                                      </span>
                                    )}
                                  </div>
                                </td>
                                <td className="py-2 px-2.5">
                                  <input
                                    type="text"
                                    value={vehVal}
                                    onChange={(e) =>
                                      setGroupEdits((prev) => ({
                                        ...prev,
                                        [g.groupKey]: {
                                          ...prev[g.groupKey],
                                          vehicleNo: e.target.value.toUpperCase(),
                                        },
                                      }))
                                    }
                                    placeholder="Gaadi No"
                                    className="w-32 px-2 py-1 text-xs font-mono-num font-semibold border border-slate-300 rounded bg-white uppercase"
                                  />
                                </td>
                                <td className="py-2 px-2.5">
                                  <input
                                    type="text"
                                    value={routeVal}
                                    onChange={(e) =>
                                      setGroupEdits((prev) => ({
                                        ...prev,
                                        [g.groupKey]: {
                                          ...prev[g.groupKey],
                                          route: e.target.value.toUpperCase(),
                                        },
                                      }))
                                    }
                                    placeholder="ALL"
                                    className="w-24 px-2 py-1 text-xs font-mono-num border border-slate-300 rounded bg-white uppercase"
                                  />
                                </td>
                                <td className="py-2 px-2.5">
                                  <div className="font-medium text-slate-900">{g.partyPreview}</div>
                                  <div className="text-[10px] text-slate-500 font-mono-num truncate max-w-xs">
                                    SKU: {uniqueMats.slice(0, 3).join(', ')}
                                    {uniqueMats.length > 3 ? ` +${uniqueMats.length - 3}` : ''}
                                    {(() => {
                                      const metaTags = Array.from(
                                        new Set(
                                          g.rows
                                            .flatMap((r) => [
                                              r.plantCode ? `Plnt:${r.plantCode}` : '',
                                              r.agNo ? `AG:${r.agNo}` : '',
                                              r.posCode ? `POS:${r.posCode}` : '',
                                              r.drCode ? `DR:${r.drCode}` : '',
                                            ])
                                            .filter(Boolean)
                                        )
                                      ).slice(0, 4);
                                      return metaTags.length > 0 ? ` · ${metaTags.join(' · ')}` : '';
                                    })()}
                                  </div>
                                </td>
                                <td className="py-2 px-2.5 text-center font-mono-num">
                                  {g.rows.length}
                                </td>
                                <td className="py-2 px-2.5 text-right font-mono-num font-bold text-blue-800">
                                  {g.totalBags}
                                </td>
                                <td className="py-2 px-2.5 text-right font-mono-num text-slate-700">
                                  {g.totalMt.toFixed(2)}
                                </td>
                                <td className="py-2 px-2.5 text-center whitespace-nowrap space-x-1">
                                  {g.existingMatchDemand && onMergeUnmatchedIntoDemand ? (
                                    <>
                                      <button
                                        type="button"
                                        onClick={() =>
                                          onMergeUnmatchedIntoDemand(
                                            g.existingMatchDemand!.demandId,
                                            g.rows,
                                            { openDemandView: false }
                                          )
                                        }
                                        title={`Duplicate demand banaye bina ${g.existingMatchDemand.demandId} me OBD mark karein (${g.existingMatchDemand.matchReason})`}
                                        className="px-2.5 py-1 text-[11px] font-semibold text-white bg-emerald-700 hover:bg-emerald-800 rounded"
                                      >
                                        Merge &amp; Mark OBD →
                                      </button>
                                      {g.existingMatchDemand.matchedAgencyCount === 0 && (
                                        <button
                                          type="button"
                                          onClick={() => handleCreateSingleDirectDemand(g)}
                                          title="Alag Trip 2 demand banayein"
                                          className="px-2 py-1 text-[10.5px] font-semibold text-blue-800 bg-blue-50 border border-blue-300 hover:bg-blue-100 rounded"
                                        >
                                          New Trip
                                        </button>
                                      )}
                                    </>
                                  ) : (
                                    <>
                                      {g.obdNos.length >= 2 && (
                                        <button
                                          type="button"
                                          onClick={() =>
                                            setManualSplitKeys((prev) => {
                                              const next = new Set(prev);
                                              next.add(g.groupKey);
                                              return next;
                                            })
                                          }
                                          title="Is double-trip vehicle ki har OBD ko alag demand mein split karein"
                                          className="px-2 py-1 text-[10.5px] font-semibold text-indigo-800 bg-indigo-50 border border-indigo-300 hover:bg-indigo-100 rounded"
                                        >
                                          Split Trips ({g.obdNos.length})
                                        </button>
                                      )}
                                      <button
                                        type="button"
                                        onClick={() => handleCreateSingleDirectDemand(g)}
                                        className="px-2.5 py-1 text-[11px] font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded"
                                      >
                                        Make Demand →
                                      </button>
                                    </>
                                  )}
                                </td>
                              </tr>
                            );
                          })}
                        </tbody>
                      </table>
                    </div>
                  ) : (
                    <div className="border border-slate-200 rounded-md overflow-x-auto">
                      <table className="w-full border-collapse text-xs">
                        <thead>
                          <tr className="bg-amber-900 text-white">
                            <th className="py-2 px-2.5 text-left">Excel Row</th>
                            <th className="py-2 px-2.5 text-left">SAP OBD</th>
                            <th className="py-2 px-2.5 text-left">Sales Order</th>
                            <th className="py-2 px-2.5 text-left">DR Code</th>
                            <th className="py-2 px-2.5 text-left">Material</th>
                            <th className="py-2 px-2.5 text-right">Billed Qty</th>
                            <th className="py-2 px-2.5 text-left">Vehicle</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-200">
                          {result.unmatchedSapRows.length === 0 ? (
                            <tr>
                              <td colSpan={7} className="py-8 text-center text-emerald-700 font-medium">
                                Zero unmatched SAP rows! Every line matched Archive.
                              </td>
                            </tr>
                          ) : (
                            (showAllUnmatchedRows
                              ? result.unmatchedSapRows
                              : result.unmatchedSapRows.slice(0, 150)
                            ).map((u, i) => (
                              <tr key={`${u.obdNo}_${u.salesOrder}_${i}`}>
                                <td className="py-1.5 px-2.5 font-mono-num text-slate-500">#{u.rowNum}</td>
                                <td className="py-1.5 px-2.5 font-mono-num font-semibold">{u.obdNo}</td>
                                <td className="py-1.5 px-2.5 font-mono-num">{u.salesOrder || '—'}</td>
                                <td className="py-1.5 px-2.5 font-mono-num">{u.drCode || '—'}</td>
                                <td className="py-1.5 px-2.5">
                                  {u.productDescription} ({u.materialCode})
                                  {isCustomFeedFg500014Family(u.materialCode) && (
                                    <span className="ml-1.5 px-1 py-0.2 rounded bg-purple-100 text-purple-900 text-[10px] font-semibold">
                                      Custom Feed
                                    </span>
                                  )}
                                </td>
                                <td className="py-1.5 px-2.5 text-right font-mono-num">{u.billedQty}</td>
                                <td className="py-1.5 px-2.5 font-mono-num">{u.vehicleNo || '—'}</td>
                              </tr>
                            ))
                          )}
                        </tbody>
                      </table>
                      {result.unmatchedSapRows.length > 150 && (
                        <div className="px-3 py-2 bg-amber-50 border-t border-amber-200 flex items-center justify-between text-[11px] text-amber-900">
                          <span>
                            Showing {showAllUnmatchedRows ? result.unmatchedSapRows.length : 150} of{' '}
                            <strong>{result.unmatchedSapRows.length}</strong> unmatched SAP rows.
                          </span>
                          <button
                            type="button"
                            onClick={() => setShowAllUnmatchedRows((v) => !v)}
                            className="px-2.5 py-0.5 rounded bg-white border border-amber-300 font-semibold hover:bg-amber-100"
                          >
                            {showAllUnmatchedRows ? 'Show First 150' : `Show All (${result.unmatchedSapRows.length})`}
                          </button>
                        </div>
                      )}
                    </div>
                  )}
                </div>
              )}
              {activeSubTab === 'date_summary' && result.dateSummary && (() => {
                const ds = result.dateSummary;
                const {
                  effectiveRecoIso,
                  recoDateLabel,
                  availableDates,
                  absentSapAutoRows,
                  priorObdTotalCount,
                  visibleDateBuckets,
                  hiddenClosedDatesCount,
                  scopeAndPriorFilteredRows,
                  filteredRows,
                } = dateSummaryDerived!;

                const recoCategoryMeta = (cat?: SapBillingRecoCategory) => {
                  switch (cat) {
                    case 'TODAY_OBD_TODAY':
                      return {
                        label: 'Aaj -> Aaj OBD',
                        badge: 'bg-emerald-100 text-emerald-900 border border-emerald-300',
                      };
                    case 'CARRY_FWD_OBD_TODAY':
                      return {
                        label: 'C/F -> OBD Aaj Bna',
                        badge: 'bg-blue-100 text-blue-900 border border-blue-300',
                      };
                    case 'CARRY_FWD_NEXT_DAY':
                      return {
                        label: 'Next-Day C/F',
                        badge: 'bg-amber-100 text-amber-950 border border-amber-300',
                      };
                    case 'OLDER_OBD_EARLIER':
                      return {
                        label: 'Purana OBD Done',
                        badge: 'bg-teal-50 text-teal-800 border border-teal-300',
                      };
                    case 'OLDER_STILL_OPEN':
                      return {
                        label: 'Purani Pending',
                        badge: 'bg-red-100 text-red-900 border border-red-300',
                      };
                    case 'SAP_OBD_ABSENT_IN_FILE':
                      return {
                        label: 'Absent in VL06O',
                        badge: 'bg-slate-200 text-slate-800 border border-slate-300',
                      };
                    default:
                      return {
                        label: '—',
                        badge: 'bg-slate-100 text-slate-600',
                      };
                  }
                };

                const buildTsvSummary = () => {
                  const lines = [
                    `VL06O Today OBD & Carry-Forward Reco Sheet (${result.fileName}) · OBD Date: ${recoDateLabel}`,
                    `Category\tDemands\tPlanned Bags\tSAP Billed / OBD Bags\tCarry-Fwd / Gap Bags`,
                    `1. Aaj Demand -> Aaj OBD\t${ds.todayObdToday.demandsCount}\t${ds.todayObdToday.plannedBags}\t${ds.todayObdToday.sapBilledBags}\t${Math.max(0, ds.todayObdToday.plannedBags - ds.todayObdToday.sapBilledBags)}`,
                    `2. Carry-Fwd Demand -> OBD Aaj Bna\t${ds.carryFwdObdToday.demandsCount}\t${ds.carryFwdObdToday.plannedBags}\t${ds.carryFwdObdToday.sapBilledBags}\t${Math.max(0, ds.carryFwdObdToday.plannedBags - ds.carryFwdObdToday.sapBilledBags)}`,
                    `3. Total Aaj Ka OBD Output\t${ds.totalObdToday.demandsCount}\t${ds.todayObdToday.plannedBags + ds.carryFwdObdToday.plannedBags}\t${ds.totalObdToday.sapBilledBags}\t0`,
                    `4. Next-Day Carry Forward\t${ds.carryFwdNextDay.demandsCount}\t${ds.carryFwdNextDay.plannedBags}\t0\t${ds.carryFwdNextDay.unbilledGapBags}`,
                    '',
                    `Demand ID\tDemand Date\tOBD Date\tReco Category\tGaadi\tColour\tOBD\tPlanned\tSAP Billed\tDiff\tGap\tStatus`,
                    ...filteredRows.map((dr) =>
                      [
                        dr.demandId,
                        formatDisplayDate(dr.demandDateIso),
                        dr.obdDateIso ? formatDisplayDate(dr.obdDateIso) : '-',
                        recoCategoryMeta(dr.recoCategory).label,
                        dr.vehicleNo,
                        dr.colorCode,
                        dr.suggestedObdNos.join(', ') || dr.existingObdNo || '-',
                        dr.plannedBags,
                        dr.sapBilledBags,
                        dr.diffBags,
                        dr.unbilledGapBags,
                        dr.vl06oMatched
                          ? dr.hasMismatch
                            ? 'MISMATCH'
                            : 'MATCHED'
                          : dr.sapAutoObdAbsent
                          ? 'NOT IN FILE'
                          : dr.alreadyObdEarlier
                          ? 'OBD DONE (OLD)'
                          : dr.obdPunchedNotInFile
                          ? 'OBD PUNCHED'
                          : 'PENDING',
                      ].join('\t')
                    ),
                  ];
                  return lines.join('\n');
                };

                const filterDescForExport =
                  dateScopeMode === 'SINGLE_DATE'
                    ? formatDisplayDate(customViewDateIso || effectiveRecoIso)
                    : dateScopeMode === 'DATE_RANGE'
                    ? `${formatDisplayDate(customRangeFromIso)}-${formatDisplayDate(customRangeToIso)}`
                    : dateScopeMode === 'ACTIVE_OPEN'
                    ? `Active & Open (${recoDateLabel})`
                    : 'All Dates';

                return (
                  <div className="space-y-4">
                    <div className="flex flex-wrap items-center justify-between gap-2 bg-indigo-50/70 border border-indigo-200 rounded-lg px-3.5 py-2.5">
                      <div className="text-[11px] text-indigo-950">
                        <strong>Today OBD &amp; Carry-Forward Reconciliation Sheet</strong> — Purani
                        dates jo already OBD punch ho chuki hain wo fake pending nahi aayengi; neeche se aap apni marzi ki Date / Range rakh sakte hain.
                      </div>
                      <div className="flex flex-wrap items-center gap-2">
                        <label className="inline-flex items-center gap-1.5 text-[11px] font-semibold text-indigo-950 bg-white border border-indigo-300 rounded px-2 py-1">
                          <Calendar className="w-3.5 h-3.5 text-indigo-700" />
                          <span>OBD / Reco Date:</span>
                          <input
                            type="date"
                            value={recoDateIso}
                            onChange={(e) => {
                              const nextIso = e.target.value || localDateIso();
                              setRecoDateIso(nextIso);
                              setCustomViewDateIso(nextIso);
                            }}
                            className="font-mono-num text-slate-900 focus:outline-none"
                          />
                        </label>
                        <button
                          type="button"
                          onClick={() => {
                            const t = localDateIso();
                            setRecoDateIso(t);
                            setCustomViewDateIso(t);
                          }}
                          className="px-2 py-1 text-[11px] font-semibold text-indigo-800 bg-white border border-indigo-300 hover:bg-indigo-100 rounded"
                        >
                          Today
                        </button>
                        <button
                          type="button"
                          onClick={() =>
                            void copyTextToClipboard(
                              buildTsvSummary(),
                              'VL06O Carry-Forward & Today OBD Reco Sheet'
                            )
                          }
                          className="inline-flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-semibold text-slate-800 bg-white border border-slate-300 hover:bg-slate-50 rounded-md"
                        >
                          <Copy className="w-3.5 h-3.5" />
                          Copy TSV
                        </button>
                        <button
                          type="button"
                          onClick={() =>
                            void exportSapVl06oDateSummaryExcel(result, {
                              dateBuckets: visibleDateBuckets,
                              demandRows: filteredRows,
                              filterDesc: filterDescForExport,
                            })
                          }
                          className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-emerald-700 hover:bg-emerald-800 rounded-md"
                        >
                          <Download className="w-3.5 h-3.5" />
                          Export Reco .xlsx
                        </button>
                      </div>
                    </div>

                    {/* Custom Date View & Old OBD Filter Control Bar ("Date Apne Hisab Se Rakhein") */}
                    <div className="flex flex-wrap items-center justify-between gap-2 bg-slate-50 border border-slate-200 rounded-lg px-3 py-2 text-[11px]">
                      <div className="flex flex-wrap items-center gap-1.5">
                        <span className="font-bold text-slate-700 mr-1">
                          Date View (Apne Hisab Se):
                        </span>
                        {[
                          { id: 'ACTIVE_OPEN' as const, label: `Active (${recoDateLabel} + Open)` },
                          { id: 'SINGLE_DATE' as const, label: 'Custom Date' },
                          { id: 'DATE_RANGE' as const, label: 'Date Range' },
                          { id: 'ALL_DATES' as const, label: `All Dates (${ds.dateBuckets.length})` },
                        ].map((opt) => (
                          <button
                            key={opt.id}
                            type="button"
                            onClick={() => {
                              updateDateScopeMode(opt.id);
                              setDateSummaryFilter('ALL');
                            }}
                            className={`px-2 py-1 rounded border font-semibold ${
                              dateScopeMode === opt.id
                                ? 'bg-slate-900 text-white border-slate-900'
                                : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-100'
                            }`}
                          >
                            {opt.label}
                          </button>
                        ))}

                        {dateScopeMode === 'SINGLE_DATE' && (
                          <div className="flex flex-wrap items-center gap-1.5 ml-1">
                            <input
                              type="date"
                              value={customViewDateIso}
                              onChange={(e) => {
                                setCustomViewDateIso(e.target.value || effectiveRecoIso);
                                setDateSummaryFilter('ALL');
                              }}
                              className="px-2 py-0.5 bg-white border border-indigo-300 rounded font-mono-num text-slate-900"
                            />
                            {availableDates.length > 0 && (
                              <select
                                value={
                                  availableDates.includes(customViewDateIso) ? customViewDateIso : ''
                                }
                                onChange={(e) => {
                                  if (e.target.value) {
                                    setCustomViewDateIso(e.target.value);
                                    setDateSummaryFilter('ALL');
                                  }
                                }}
                                className="px-2 py-0.5 bg-white border border-slate-300 rounded font-mono-num text-slate-800"
                              >
                                <option value="">-- Pick Saved Date --</option>
                                {availableDates.map((d) => (
                                  <option key={d} value={d}>
                                    {formatDisplayDate(d)}
                                  </option>
                                ))}
                              </select>
                            )}
                          </div>
                        )}

                        {dateScopeMode === 'DATE_RANGE' && (
                          <div className="flex flex-wrap items-center gap-1.5 ml-1">
                            <span className="text-slate-600 font-semibold">From:</span>
                            <input
                              type="date"
                              value={customRangeFromIso}
                              onChange={(e) => {
                                setCustomRangeFromIso(e.target.value);
                                setDateSummaryFilter('ALL');
                              }}
                              className="px-1.5 py-0.5 bg-white border border-indigo-300 rounded font-mono-num text-slate-900"
                            />
                            <span className="text-slate-600 font-semibold">To:</span>
                            <input
                              type="date"
                              value={customRangeToIso}
                              onChange={(e) => {
                                setCustomRangeToIso(e.target.value);
                                setDateSummaryFilter('ALL');
                              }}
                              className="px-1.5 py-0.5 bg-white border border-indigo-300 rounded font-mono-num text-slate-900"
                            />
                          </div>
                        )}
                      </div>

                      <div className="flex flex-wrap items-center gap-2">
                        <label className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded bg-white border border-teal-300 text-teal-900 font-semibold cursor-pointer select-none">
                          <input
                            type="checkbox"
                            checked={hidePriorObdDone}
                            onChange={(e) => updateHidePriorObdDone(e.target.checked)}
                            className="accent-teal-700"
                          />
                          <span>Hide Purana / Absent OBD ({priorObdTotalCount})</span>
                        </label>
                        {hiddenClosedDatesCount > 0 && (
                          <button
                            type="button"
                            onClick={() => updateDateScopeMode('ALL_DATES')}
                            className="text-[11px] font-semibold text-indigo-700 hover:underline"
                          >
                            +{hiddenClosedDatesCount} Old Closed Date(s)
                          </button>
                        )}
                      </div>
                    </div>

                    {absentSapAutoRows.length > 0 && (
                      <div className="flex flex-wrap items-center justify-between gap-2 bg-amber-50/90 border border-amber-300 rounded-lg px-3.5 py-2 text-[11px] text-amber-950">
                        <div>
                          <strong>
                            {absentSapAutoRows.length} SAP-Auto Demand(s) is latest VL06O file me nahi hain
                          </strong>{' '}
                          (purani VL06O file se auto-create hui thi — e.g.{' '}
                          <span className="font-mono-num font-semibold">
                            {absentSapAutoRows
                              .slice(0, 2)
                              .map((r) => `${r.demandId} (${r.existingObdNo || 'SAP'})`)
                              .join(', ')}
                          </span>
                          {absentSapAutoRows.length > 2 ? ` +${absentSapAutoRows.length - 2}` : ''}). Ye{' '}
                          <strong>PENDING</strong> nahi dikhengi; agar SAP me cancel/close ho chuki hain to Archive se remove karein.
                        </div>
                        <div className="flex flex-wrap items-center gap-2 shrink-0">
                          <button
                            type="button"
                            onClick={() => updateHidePriorObdDone(!hidePriorObdDone)}
                            className="px-2 py-1 rounded border border-amber-400 bg-white hover:bg-amber-100 text-amber-950 font-semibold"
                          >
                            {hidePriorObdDone ? 'Show in Table' : 'Hide in Table'}
                          </button>
                          {onDeleteStaleSapDemands && (
                            <button
                              type="button"
                              onClick={() =>
                                onDeleteStaleSapDemands(absentSapAutoRows.map((r) => r.demandId))
                              }
                              className="px-2.5 py-1 rounded bg-red-700 hover:bg-red-800 text-white font-bold"
                            >
                              Remove {absentSapAutoRows.length} Absent SAP Demand(s)
                            </button>
                          )}
                        </div>
                      </div>
                    )}

                    {/* 4-Card Carry-Forward & Today OBD Breakdown */}
                    <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3">
                      <div
                        onClick={() => setDateSummaryFilter('TODAY_OBD_TODAY')}
                        className={`cursor-pointer rounded-lg border p-3 transition-colors ${
                          dateSummaryFilter === 'TODAY_OBD_TODAY'
                            ? 'bg-emerald-50 border-emerald-600 ring-1 ring-emerald-500'
                            : 'bg-emerald-50/40 border-emerald-200 hover:bg-emerald-50'
                        }`}
                      >
                        <div className="flex items-center justify-between gap-1">
                          <span className="text-[11px] font-bold uppercase text-emerald-950">
                            1. Aaj Demand → Aaj OBD
                          </span>
                          <span className="text-[10px] font-mono-num font-bold px-1.5 py-0.5 rounded bg-emerald-200 text-emerald-950">
                            {ds.todayObdToday.demandsCount} Truck
                          </span>
                        </div>
                        <div className="mt-1.5 flex items-baseline justify-between font-mono-num">
                          <div>
                            <div className="text-[10px] text-slate-500">SAP Billed</div>
                            <div className="text-base font-bold text-emerald-800">
                              {ds.todayObdToday.sapBilledBags.toLocaleString()} Bags
                            </div>
                          </div>
                          <div className="text-right">
                            <div className="text-[10px] text-slate-500">Planned</div>
                            <div className="text-xs font-semibold text-slate-700">
                              {ds.todayObdToday.plannedBags.toLocaleString()}
                            </div>
                          </div>
                        </div>
                      </div>

                      <div
                        onClick={() => setDateSummaryFilter('CARRY_FWD_OBD_TODAY')}
                        className={`cursor-pointer rounded-lg border p-3 transition-colors ${
                          dateSummaryFilter === 'CARRY_FWD_OBD_TODAY'
                            ? 'bg-blue-50 border-blue-600 ring-1 ring-blue-500'
                            : 'bg-blue-50/40 border-blue-200 hover:bg-blue-50'
                        }`}
                      >
                        <div className="flex items-center justify-between gap-1">
                          <span className="text-[11px] font-bold uppercase text-blue-950">
                            2. Carry-Fwd → OBD Aaj
                          </span>
                          <span className="text-[10px] font-mono-num font-bold px-1.5 py-0.5 rounded bg-blue-200 text-blue-950">
                            {ds.carryFwdObdToday.demandsCount} Truck
                          </span>
                        </div>
                        <div className="mt-1.5 flex items-baseline justify-between font-mono-num">
                          <div>
                            <div className="text-[10px] text-slate-500">OBD Billed Today</div>
                            <div className="text-base font-bold text-blue-800">
                              {ds.carryFwdObdToday.sapBilledBags.toLocaleString()} Bags
                            </div>
                          </div>
                          <div className="text-right">
                            <div className="text-[10px] text-slate-500">Orig. Plan</div>
                            <div className="text-xs font-semibold text-slate-700">
                              {ds.carryFwdObdToday.plannedBags.toLocaleString()}
                            </div>
                          </div>
                        </div>
                      </div>

                      <div
                        onClick={() => setDateSummaryFilter('TOTAL_OBD_TODAY')}
                        className={`cursor-pointer rounded-lg border p-3 transition-colors ${
                          dateSummaryFilter === 'TOTAL_OBD_TODAY'
                            ? 'bg-slate-900 text-white border-slate-900 ring-2 ring-slate-500'
                            : 'bg-slate-800 text-white border-slate-800 hover:bg-slate-900'
                        }`}
                      >
                        <div className="flex items-center justify-between gap-1">
                          <span className="text-[11px] font-bold uppercase text-emerald-300">
                            3. Total Aaj OBD ({recoDateLabel})
                          </span>
                          <span className="text-[10px] font-mono-num font-bold px-1.5 py-0.5 rounded bg-slate-700 text-white">
                            {ds.totalObdToday.demandsCount} Truck
                          </span>
                        </div>
                        <div className="mt-1.5 flex items-baseline justify-between font-mono-num">
                          <div>
                            <div className="text-[10px] text-slate-300">Total Billed Today</div>
                            <div className="text-base font-bold text-emerald-400">
                              {ds.totalObdToday.sapBilledBags.toLocaleString()} Bags
                            </div>
                          </div>
                          <div className="text-right">
                            <div className="text-[10px] text-slate-300">Split</div>
                            <div className="text-[11px] font-semibold text-slate-200">
                              {ds.todayObdToday.demandsCount}+{ds.carryFwdObdToday.demandsCount}
                            </div>
                          </div>
                        </div>
                      </div>

                      <div
                        onClick={() => setDateSummaryFilter('CARRY_FWD_NEXT_DAY')}
                        className={`cursor-pointer rounded-lg border p-3 transition-colors ${
                          dateSummaryFilter === 'CARRY_FWD_NEXT_DAY'
                            ? 'bg-amber-50 border-amber-600 ring-1 ring-amber-500'
                            : 'bg-amber-50/40 border-amber-300 hover:bg-amber-50'
                        }`}
                      >
                        <div className="flex items-center justify-between gap-1">
                          <span className="text-[11px] font-bold uppercase text-amber-950">
                            4. Next-Day Carry Fwd
                          </span>
                          <span className="text-[10px] font-mono-num font-bold px-1.5 py-0.5 rounded bg-amber-200 text-amber-950">
                            {ds.carryFwdNextDay.demandsCount} Open
                          </span>
                        </div>
                        <div className="mt-1.5 flex items-baseline justify-between font-mono-num">
                          <div>
                            <div className="text-[10px] text-slate-600">Total C/F Gap</div>
                            <div className="text-base font-bold text-amber-900">
                              {ds.carryFwdNextDay.unbilledGapBags.toLocaleString()} Bags
                            </div>
                          </div>
                          {ds.carryFwdNextDay.partialCutBags > 0 && (
                            <div className="text-right">
                              <div className="text-[10px] text-slate-500">Short Cut</div>
                              <div className="text-xs font-semibold text-red-700">
                                {ds.carryFwdNextDay.partialCutBags.toLocaleString()}
                              </div>
                            </div>
                          )}
                        </div>
                        {onMarkCarryForwardNextDay &&
                          ds.carryFwdNextDay.demandIds.length > 0 && (
                            <button
                              type="button"
                              onClick={(e) => {
                                e.stopPropagation();
                                onMarkCarryForwardNextDay(
                                  ds.carryFwdNextDay.demandIds,
                                  `Unbilled on ${recoDateLabel} — Carry Forward to Next Day`
                                );
                              }}
                              className="mt-2 w-full py-1 text-[10px] font-bold text-amber-950 bg-amber-200/80 hover:bg-amber-300 border border-amber-400 rounded"
                            >
                              Mark {ds.carryFwdNextDay.demandIds.length} Unbilled → Carry-Forward
                            </button>
                          )}
                      </div>
                    </div>

                    {/* Kal / Earlier-Date Unmatched VL06O Notice */}
                    {ds.earlierUnmatchedSummary && ds.earlierUnmatchedSummary.bagsCount > 0 && (
                      <div className="px-3.5 py-2 rounded-lg bg-slate-100 border border-slate-300 flex flex-wrap items-center justify-between gap-2 text-[11px] text-slate-800">
                        <span>
                          <strong>Purani / Kal Unmatched SAP OBDs Excluded:</strong>{' '}
                          <span className="font-mono-num font-bold">
                            {ds.earlierUnmatchedSummary.bagsCount.toLocaleString()} Bags
                          </span>{' '}
                          ({ds.earlierUnmatchedSummary.obdsCount} OBD /{' '}
                          {ds.earlierUnmatchedSummary.linesCount} lines — doc date reco date se purana hai, isliye aaj ke pending demands se false-match nahi hone diya gaya).
                        </span>
                        <button
                          type="button"
                          onClick={() => setActiveSubTab('unmatched')}
                          className="text-blue-700 font-semibold hover:underline shrink-0"
                        >
                          Inspect in Unmatched →
                        </button>
                      </div>
                    )}

                    {/* Quick Reco Category Filter Strip + Today vs Backdate */}
                    <div className="flex flex-wrap items-center gap-1.5 text-[11px]">
                      {[
                        { id: 'ALL', label: `All Visible (${scopeAndPriorFilteredRows.length})` },
                        {
                          id: 'TODAY_OBD_TODAY',
                          label: `Aaj -> Aaj OBD (${ds.todayObdToday.demandsCount})`,
                        },
                        {
                          id: 'CARRY_FWD_OBD_TODAY',
                          label: `Carry-Fwd -> OBD Aaj (${ds.carryFwdObdToday.demandsCount})`,
                        },
                        {
                          id: 'TOTAL_OBD_TODAY',
                          label: `Total OBD Today (${ds.totalObdToday.demandsCount})`,
                        },
                        {
                          id: 'CARRY_FWD_NEXT_DAY',
                          label: `Next-Day C/F (${ds.carryFwdNextDay.demandsCount})`,
                        },
                        {
                          id: 'TODAY',
                          label: `Aaj All Demands (${ds.todayBucket.totalDemands})`,
                        },
                        {
                          id: 'BACKDATE',
                          label: `Backdate Open/All (${
                            scopeAndPriorFilteredRows.filter((r) => r.isBackdate).length
                          })`,
                        },
                      ].map((tab) => (
                        <button
                          key={tab.id}
                          type="button"
                          onClick={() => setDateSummaryFilter(tab.id)}
                          className={`px-2.5 py-1 rounded border font-semibold ${
                            dateSummaryFilter === tab.id
                              ? 'bg-indigo-700 text-white border-indigo-700'
                              : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
                          }`}
                        >
                          {tab.label}
                        </button>
                      ))}
                    </div>

                    {/* Date-wise Summary Table */}
                    <div className="border border-slate-200 rounded-md overflow-x-auto">
                      <table className="w-full border-collapse text-xs">
                        <thead>
                          <tr className="bg-slate-800 text-white">
                            <th className="py-2 px-2.5 text-left">Demand Date</th>
                            <th className="py-2 px-2.5 text-center">Type</th>
                            <th className="py-2 px-2.5 text-right">Demands</th>
                            <th className="py-2 px-2.5 text-right">VL06O Matched</th>
                            <th className="py-2 px-2.5 text-right">Prior OBD</th>
                            <th className="py-2 px-2.5 text-right">Still Open</th>
                            <th className="py-2 px-2.5 text-right">Planned Bags</th>
                            <th className="py-2 px-2.5 text-right">SAP Billed</th>
                            <th className="py-2 px-2.5 text-right">Diff</th>
                            <th className="py-2 px-2.5 text-right">Unbilled Gap</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-200">
                          {visibleDateBuckets.length === 0 ? (
                            <tr>
                              <td colSpan={10} className="py-6 text-center text-slate-500">
                                Chuni hui date filter me koi demand nahi hai.{' '}
                                <button
                                  type="button"
                                  onClick={() => {
                                    updateDateScopeMode('ALL_DATES');
                                    updateHidePriorObdDone(false);
                                  }}
                                  className="text-indigo-700 font-semibold hover:underline"
                                >
                                  All Dates dikhayein
                                </button>
                              </td>
                            </tr>
                          ) : (
                            visibleDateBuckets.map((bk) => {
                              const selected = dateSummaryFilter === bk.dateIso;
                              return (
                                <tr
                                  key={bk.dateIso}
                                  onClick={() => {
                                    setDateSummaryFilter(selected ? 'ALL' : bk.dateIso);
                                    if ((bk.priorObdDemands || 0) > 0 && bk.vl06oPendingDemands === 0 && bk.vl06oMatchedDemands === 0) {
                                      updateHidePriorObdDone(false);
                                    }
                                  }}
                                  className={`cursor-pointer transition-colors ${
                                    selected
                                      ? 'bg-indigo-100/80'
                                      : bk.isBackdate
                                      ? 'bg-amber-50/40 hover:bg-amber-50'
                                      : 'hover:bg-slate-50'
                                  }`}
                                >
                                  <td className="py-1.5 px-2.5 font-mono-num font-semibold text-slate-900">
                                    {bk.label}
                                  </td>
                                  <td className="py-1.5 px-2.5 text-center">
                                    <span
                                      className={`px-1.5 py-0.5 rounded text-[10px] font-bold ${
                                        bk.isToday
                                          ? 'bg-blue-100 text-blue-900'
                                          : bk.isBackdate
                                          ? 'bg-amber-200 text-amber-950'
                                          : 'bg-slate-200 text-slate-800'
                                      }`}
                                    >
                                      {bk.isToday ? 'TODAY' : bk.isBackdate ? 'BACKDATE' : 'OTHER'}
                                    </span>
                                  </td>
                                  <td className="py-1.5 px-2.5 text-right font-mono-num">
                                    {bk.totalDemands}
                                  </td>
                                  <td className="py-1.5 px-2.5 text-right font-mono-num text-emerald-700 font-semibold">
                                    {bk.vl06oMatchedDemands}
                                  </td>
                                  <td className="py-1.5 px-2.5 text-right font-mono-num text-teal-800 font-semibold">
                                    {bk.priorObdDemands || 0}
                                  </td>
                                  <td className="py-1.5 px-2.5 text-right font-mono-num text-amber-800 font-semibold">
                                    {bk.vl06oPendingDemands}
                                  </td>
                                  <td className="py-1.5 px-2.5 text-right font-mono-num font-semibold">
                                    {bk.plannedBags.toLocaleString()}
                                  </td>
                                  <td className="py-1.5 px-2.5 text-right font-mono-num font-bold text-emerald-800">
                                    {bk.sapBilledBags.toLocaleString()}
                                  </td>
                                  <td
                                    className={`py-1.5 px-2.5 text-right font-mono-num font-bold ${
                                      bk.diffBags < 0
                                        ? 'text-red-700'
                                        : bk.diffBags > 0
                                        ? 'text-blue-700'
                                        : 'text-slate-700'
                                    }`}
                                  >
                                    {bk.diffBags > 0 ? `+${bk.diffBags}` : bk.diffBags}
                                  </td>
                                  <td className="py-1.5 px-2.5 text-right font-mono-num font-semibold text-red-700">
                                    {bk.unbilledGapBags.toLocaleString()}
                                  </td>
                                </tr>
                              );
                            })
                          )}
                        </tbody>
                      </table>
                    </div>

                    {/* Truck-wise Filtered Reconciliation Sheet */}
                    <div className="space-y-1.5">
                      <div className="flex flex-wrap items-center justify-between gap-2 text-[11px]">
                        <span className="font-bold text-slate-800">
                          Truck-Wise Date &amp; Carry-Forward Reco ({filteredRows.length} demand
                          {filteredRows.length === 1 ? '' : 's'})
                          {dateSummaryFilter !== 'ALL' ? ` — Filter: ${dateSummaryFilter}` : ''}
                        </span>
                        {dateSummaryFilter !== 'ALL' && (
                          <button
                            type="button"
                            onClick={() => setDateSummaryFilter('ALL')}
                            className="text-indigo-700 font-semibold hover:underline"
                          >
                            Show All Demands
                          </button>
                        )}
                      </div>
                      <div className="border border-slate-200 rounded-md overflow-x-auto max-h-72 overflow-y-auto">
                        <table className="w-full border-collapse text-xs">
                          <thead className="sticky top-0 z-10">
                            <tr className="bg-indigo-950 text-white">
                              <th className="py-2 px-2.5 text-left">Demand ID</th>
                              <th className="py-2 px-2.5 text-center">Demand Date</th>
                              <th className="py-2 px-2.5 text-center">OBD Date</th>
                              <th className="py-2 px-2.5 text-center">Reco Category</th>
                              <th className="py-2 px-2.5 text-left">Gaadi</th>
                              <th className="py-2 px-2.5 text-left">Colour</th>
                              <th className="py-2 px-2.5 text-left">SAP OBD</th>
                              <th className="py-2 px-2.5 text-right">Planned</th>
                              <th className="py-2 px-2.5 text-right">SAP Billed</th>
                              <th className="py-2 px-2.5 text-right">Diff</th>
                              <th className="py-2 px-2.5 text-center">Status</th>
                            </tr>
                          </thead>
                          <tbody className="divide-y divide-slate-200">
                            {filteredRows.length === 0 ? (
                              <tr>
                                <td colSpan={11} className="py-6 text-center text-slate-500">
                                  Current filter/date selection me koi demand row nahi mili.{' '}
                                  <button
                                    type="button"
                                    onClick={() => {
                                      setDateSummaryFilter('ALL');
                                      updateHidePriorObdDone(false);
                                    }}
                                    className="text-indigo-700 font-semibold hover:underline"
                                  >
                                    All &amp; Prior OBD dikhayein
                                  </button>
                                </td>
                              </tr>
                            ) : (
                              filteredRows.map((dr) => {
                                const obdDisp =
                                  dr.suggestedObdNos.join(', ') || dr.existingObdNo || '—';
                                const catMeta = recoCategoryMeta(dr.recoCategory);
                                return (
                                  <tr
                                    key={dr.demandId}
                                    className={
                                      dr.recoCategory === 'CARRY_FWD_OBD_TODAY'
                                        ? 'bg-blue-50/40 hover:bg-blue-50/70'
                                        : dr.alreadyObdEarlier
                                        ? 'bg-slate-50/70 hover:bg-slate-100/70'
                                        : dr.hasMismatch
                                        ? 'bg-red-50/40'
                                        : !dr.vl06oMatched
                                        ? 'bg-amber-50/40'
                                        : 'hover:bg-slate-50'
                                    }
                                  >
                                    <td className="py-1.5 px-2.5 font-mono-num font-semibold">
                                      {onLoadDemand ? (
                                        <button
                                          type="button"
                                          onClick={() => {
                                            onLoadDemand(dr.demandId);
                                            onClose();
                                          }}
                                          className="text-blue-700 hover:underline"
                                        >
                                          {dr.demandId}
                                        </button>
                                      ) : (
                                        dr.demandId
                                      )}
                                    </td>
                                    <td className="py-1.5 px-2.5 text-center whitespace-nowrap">
                                      <span
                                        className={`px-1.5 py-0.5 rounded text-[10px] font-mono-num font-semibold ${
                                          dr.isToday
                                            ? 'bg-blue-100 text-blue-900'
                                            : dr.isBackdate
                                            ? 'bg-amber-200 text-amber-950'
                                            : 'bg-slate-100 text-slate-700'
                                        }`}
                                      >
                                        {dr.isToday ? 'TODAY' : formatDisplayDate(dr.demandDateIso)}
                                      </span>
                                    </td>
                                    <td className="py-1.5 px-2.5 text-center font-mono-num text-[11px] text-slate-700 whitespace-nowrap">
                                      {dr.obdDateIso ? formatDisplayDate(dr.obdDateIso) : '—'}
                                    </td>
                                    <td className="py-1.5 px-2.5 text-center whitespace-nowrap">
                                      <span
                                        className={`px-1.5 py-0.5 rounded text-[10px] font-bold ${catMeta.badge}`}
                                      >
                                        {catMeta.label}
                                      </span>
                                    </td>
                                    <td className="py-1.5 px-2.5 font-mono-num font-semibold">
                                      {dr.vehicleNo}
                                    </td>
                                    <td className="py-1.5 px-2.5 font-mono-num">{dr.colorCode}</td>
                                    <td className="py-1.5 px-2.5 font-mono-num">{obdDisp}</td>
                                    <td className="py-1.5 px-2.5 text-right font-mono-num">
                                      {dr.plannedBags}
                                    </td>
                                    <td className="py-1.5 px-2.5 text-right font-mono-num font-bold text-emerald-800">
                                      {dr.sapBilledBags}
                                    </td>
                                    <td
                                      className={`py-1.5 px-2.5 text-right font-mono-num font-bold ${
                                        dr.diffBags < 0
                                          ? 'text-red-700'
                                          : dr.diffBags > 0
                                          ? 'text-blue-700'
                                          : 'text-slate-700'
                                      }`}
                                    >
                                      {dr.diffBags > 0 ? `+${dr.diffBags}` : dr.diffBags}
                                    </td>
                                    <td className="py-1.5 px-2.5 text-center">
                                      <span
                                        className={`px-1.5 py-0.5 rounded text-[10px] font-bold ${
                                          dr.vl06oMatched
                                            ? dr.hasMismatch
                                              ? 'bg-red-100 text-red-900'
                                              : 'bg-emerald-100 text-emerald-900'
                                            : dr.sapAutoObdAbsent
                                            ? 'bg-slate-200 text-slate-800'
                                            : dr.alreadyObdEarlier || dr.obdPunchedNotInFile
                                            ? 'bg-teal-100 text-teal-900'
                                            : 'bg-amber-100 text-amber-900'
                                        }`}
                                      >
                                        {dr.vl06oMatched
                                          ? dr.hasMismatch
                                            ? `MISMATCH (${dr.diffBags > 0 ? `+${dr.diffBags}` : dr.diffBags})`
                                            : 'MATCHED'
                                          : dr.sapAutoObdAbsent
                                          ? 'NOT IN FILE'
                                          : dr.alreadyObdEarlier
                                          ? 'OBD DONE (OLD)'
                                          : dr.obdPunchedNotInFile
                                          ? 'OBD PUNCHED'
                                          : 'PENDING'}
                                      </span>
                                    </td>
                                  </tr>
                                );
                              })
                            )}
                          </tbody>
                        </table>
                      </div>
                    </div>
                  </div>
                );
              })()}
              {activeSubTab === 'detailed_audit' && (() => {
                const auditRows = result.lineAuditRows || [];
                const auditSum = result.auditSummary;
                const recoDt = result.dateSummary?.recoDateIso || localDateIso();
                const q = auditSearch.trim().toLowerCase();

                const auditStatusBadge = (
                  st: SapBillingLineAuditStatus,
                  row?: SapBillingLineAuditRow
                ) => {
                  switch (st) {
                    case 'MATCHED_EXACT':
                      return {
                        label: 'Exact OK',
                        cls: 'bg-emerald-100 text-emerald-900 border border-emerald-300',
                      };
                    case 'MATCHED_ATP_SPLIT':
                      return {
                        label: 'ATP Split OK',
                        cls: 'bg-teal-100 text-teal-900 border border-teal-300',
                      };
                    case 'SKU_VARIANT_SWAP':
                      return {
                        label: 'SKU Swap OK',
                        cls: 'bg-sky-100 text-sky-900 border border-sky-300',
                      };
                    case 'SHORT_BILLED':
                      return {
                        label: 'Short Billed',
                        cls: 'bg-red-100 text-red-900 border border-red-300',
                      };
                    case 'OVER_BILLED':
                      return {
                        label: 'Over Billed',
                        cls: 'bg-orange-100 text-orange-950 border border-orange-300',
                      };
                    case 'UNBILLED_LINE':
                      return {
                        label: 'Unbilled in Truck',
                        cls: 'bg-rose-100 text-rose-950 border border-rose-300',
                      };
                    case 'NO_SAP_MATCH':
                      if (row?.isSapAutoAbsent) {
                        return {
                          label: 'Absent in VL06O (SAP-Auto)',
                          cls: 'bg-slate-200 text-slate-800 border border-slate-300',
                        };
                      }
                      if (row?.isPriorObdNotInFile) {
                        return {
                          label: 'OBD Done (Old / Closed)',
                          cls: 'bg-slate-100 text-slate-700 border border-slate-300',
                        };
                      }
                      return {
                        label: 'Truck Not in VL06O',
                        cls: 'bg-amber-100 text-amber-950 border border-amber-300',
                      };
                    case 'EXTRA_UNPLANNED_SAP':
                      return {
                        label: 'Extra SAP (No Demand)',
                        cls: 'bg-purple-100 text-purple-950 border border-purple-300',
                      };
                  }
                };

                const isRowKept = (row: SapBillingLineAuditRow) =>
                  row.isIssue && keptDemandAuditKeys.has(makeAuditKeepKey(row));

                const {
                  activeIssueRows,
                  keptIssueRows,
                  totalAuditIssues,
                  totalRawIssues,
                  absentSapAuditRows,
                  absentSapAuditDemandIds,
                  nonIssueNoVl06oRows,
                  activeNoVl06oCount,
                  visibleAllAuditCount,
                  vehSwapFixByDemand,
                  unambiguousVehFixes,
                  qtyMismatchSyncItems,
                  plantSyncItems,
                  unbilledLineReturnItems,
                  noVl06oDemandIds,
                  extraSapIssueCount,
                  readyToPunchMatches,
                } = auditDerivedStats;
                const filteredAudit = filteredAuditMemo;

                const getRowSuggestions = (r: SapBillingLineAuditRow): string[] => {
                  const tips: string[] = [];
                  if (r.plantMismatch && r.sapPlantCode) {
                    tips.push(
                      `Pending Order / Demand mein Plant ${r.plannedPlantCode || '—'} hai, par SAP VL06O mein ${r.sapPlantCode} se bill hua hai — 'Sync Plant → ${r.sapPlantCode}' dabayein taaki Demand aur Order dono mein ${r.sapPlantCode} update ho jaye.`
                    );
                  }
                  if (r.vehicleMismatch && r.demandId) {
                    const vEntry = vehSwapFixByDemand.get(r.demandId);
                    if (vEntry && vEntry.sapVehicles.size === 1) {
                      const [targetVeh] = Array.from(vEntry.sapVehicles);
                      tips.push(
                        `Demand update karna ho toh 'Fix Gaadi → ${targetVeh}' dabayein (Gaadi No aur Demand No dono ${targetVeh} par rename honge); agar Demand (${r.vehicleNo || '—'}) sahi hai aur SAP mein galti hai toh 'Keep Demand (No Change)' dabayein.`
                      );
                    } else if (vEntry && vEntry.sapVehicles.size > 1) {
                      tips.push(
                        `Is demand ki lines multiple SAP gaadiyon (${Array.from(vEntry.sapVehicles).join(', ')}) par bill hui hain — Open Demand karke split check karein ya 'Keep Demand (No Change)' mark karein.`
                      );
                    }
                  }
                  if (r.auditStatus === 'SHORT_BILLED') {
                    tips.push(
                      `Demand ko SAP (${r.sapBilledQty}) par lana ho toh 'Sync → ${r.sapBilledQty} Bags' dabayein (bacha ${Math.abs(r.diffQty)} Pending mein khulega); agar Demand change nahi karna toh 'Keep Demand (No Change)' dabayein.`
                    );
                  } else if (r.auditStatus === 'OVER_BILLED') {
                    tips.push(
                      `Demand ko SAP (${r.sapBilledQty}) se match karna ho toh 'Sync → ${r.sapBilledQty} Bags' dabayein; agar Demand sahi hai aur SAP extra bill hai toh 'Keep Demand (No Change)' dabayein.`
                    );
                  } else if (r.auditStatus === 'UNBILLED_LINE') {
                    tips.push(
                      `Demand se hatakar Pending mein bhejne ke liye 'Set 0 (Return Pending)' dabayein; agar Demand rakhni hai (SAP bill baaki hai) toh 'Keep Demand (No Change)' dabayein.`
                    );
                  } else if (r.auditStatus === 'NO_SAP_MATCH' && r.isIssue) {
                    tips.push(
                      `Kal ke liye shift karne ke liye 'Carry Forward Next Day' dabayein, ya bina Demand badle 'Keep Demand (No Change)' mark karein.`
                    );
                  } else if (r.auditStatus === 'EXTRA_UNPLANNED_SAP' && r.isIssue) {
                    tips.push(
                      `Bina Demand ki SAP billing (${r.sapBilledQty} bags) — 'Unmatched SAP Rows' tab se Demand banayein/merge karein ya 'Keep Demand (No Change)' mark karein.`
                    );
                  }
                  return tips;
                };

                const buildSapCorrectionNote = () => {
                  const targetRows = keptIssueRows.length > 0 ? keptIssueRows : activeIssueRows;
                  const lines: string[] = [
                    `*SAP VL06O Correction List (${formatDisplayDate(recoDt)}) — Demand Unchanged*`,
                    `Total Items: ${targetRows.length}`,
                    '',
                  ];
                  const byGroup = new Map<string, SapBillingLineAuditRow[]>();
                  for (const r of targetRows) {
                    const gKey = r.demandId
                      ? `${r.colorCode ? `${r.colorCode} · ` : ''}${r.demandId} (Demand Gaadi: ${r.vehicleNo || '—'})`
                      : `UNPLANNED SAP (${r.sapVehicleNo || r.vehicleNo || '—'})`;
                    const arr = byGroup.get(gKey) || [];
                    arr.push(r);
                    byGroup.set(gKey, arr);
                  }
                  let idx = 1;
                  for (const [grp, rows] of byGroup.entries()) {
                    lines.push(`${idx}. *${grp}*`);
                    for (const r of rows) {
                      const issueParts: string[] = [];
                      if (r.vehicleMismatch && r.sapVehicleNo) {
                        issueParts.push(
                          `SAP Gaadi ${r.sapVehicleNo} → Correct Demand Gaadi ${r.vehicleNo || '—'} (VL02N/VT02N fix)`
                        );
                      }
                      if (Math.abs(r.diffQty) >= 0.001) {
                        issueParts.push(
                          `Demand ${r.plannedQty}b vs SAP ${r.sapBilledQty}b (${r.diffQty > 0 ? `+${r.diffQty}` : r.diffQty}b)`
                        );
                      }
                      if (issueParts.length === 0) {
                        issueParts.push(r.diagnosisReason);
                      }
                      lines.push(
                        `   - OBD: ${r.obdNo || 'PENDING'} | ${r.drCode || '—'} | ${r.materialCode || r.sapMaterialCode || '—'} | ${issueParts.join(' · ')}`
                      );
                    }
                    idx += 1;
                  }
                  return lines.join('\n');
                };

                const buildAuditTsv = () => {
                  const hdr = [
                    'Status',
                    'Demand Kept (No Change)',
                    'Demand ID',
                    'Colour',
                    'Date',
                    'Demand Gaadi',
                    'SAP Gaadi',
                    'Sales Order',
                    'DR Code',
                    'AG No',
                    'Party Name',
                    'Planned SKU',
                    'SAP SKU',
                    'Material Desc',
                    'Planned Qty',
                    'SAP Billed Qty',
                    'Diff',
                    'OBD No(s)',
                    'Excel Rows',
                    'Error Diagnosis / Reason',
                    'Suggested Fix',
                  ].join('\t');
                  const rowsTsv = filteredAudit.map((r) =>
                    [
                      auditStatusBadge(r.auditStatus, r).label,
                      isRowKept(r) ? 'YES (Demand Unchanged - SAP Issue)' : 'NO',
                      r.demandId || '-',
                      r.colorCode || '-',
                      r.demandDateIso ? formatDisplayDate(r.demandDateIso) : '-',
                      r.vehicleNo || '-',
                      r.sapVehicleNo || '-',
                      r.salesOrder || '-',
                      r.drCode || '-',
                      r.agNo || '-',
                      r.partyName || '-',
                      r.materialCode || '-',
                      r.sapMaterialCode || '-',
                      r.productDescription || '-',
                      r.plannedQty,
                      r.sapBilledQty,
                      r.diffQty,
                      r.obdNo || '-',
                      r.matchedRowDetails || '-',
                      r.diagnosisReason,
                      isRowKept(r)
                        ? 'Demand Kept Unchanged (Fix in SAP)'
                        : getRowSuggestions(r).join(' | ') || 'OK — No action needed',
                    ].join('\t')
                  );
                  return [hdr, ...rowsTsv].join('\n');
                };

                const isZeroErrorComplete =
                  totalAuditIssues === 0 && readyToPunchMatches.length === 0;

                return (
                  <div className="space-y-3">
                    {/* Auto-Diagnosed Errors & Mistakes Panel */}
                    <div
                      className={`rounded-lg border p-3.5 ${
                        totalAuditIssues > 0
                          ? 'bg-rose-50/70 border-rose-300'
                          : 'bg-emerald-50/70 border-emerald-300'
                      }`}
                    >
                      <div className="flex flex-wrap items-start justify-between gap-2">
                        <div className="space-y-1.5 flex-1 min-w-[260px]">
                          <div className="text-xs font-bold text-slate-900 flex items-center gap-1.5">
                            {totalAuditIssues > 0 ? (
                              <AlertTriangle className="w-4 h-4 text-rose-700 shrink-0" />
                            ) : (
                              <CheckCircle2 className="w-4 h-4 text-emerald-700 shrink-0" />
                            )}
                            <span>
                              Line-by-Line Audit Diagnosis ({visibleAllAuditCount} active/matched lines
                              {hidePriorObdDone && nonIssueNoVl06oRows.length > 0
                                ? ` · ${nonIssueNoVl06oRows.length} old/absent hidden`
                                : ''}
                              {' · '}
                              {totalAuditIssues} active error alerts
                              {keptIssueRows.length > 0
                                ? ` · ${keptIssueRows.length} Demand Kept (SAP Note)`
                                : ''}
                              )
                            </span>
                          </div>
                          {totalAuditIssues > 0 && auditSum && auditSum.suspectedMistakes.length > 0 ? (
                            <ul className="list-disc pl-5 text-[11px] text-slate-800 space-y-0.5">
                              {auditSum.suspectedMistakes.map((m, i) => (
                                <li key={i}>{m}</li>
                              ))}
                            </ul>
                          ) : keptIssueRows.length > 0 ? (
                            <p className="text-[11px] text-emerald-900 font-medium">
                              0 Active Errors — {keptIssueRows.length} line(s) par Demand bina change kiye &ldquo;Demand Kept (SAP Issue)&rdquo; mark hain. SAP team ko bhejne ke liye &ldquo;Copy SAP Correction Note&rdquo; use karein.
                            </p>
                          ) : (
                            <p className="text-[11px] text-emerald-900 font-medium">
                              100% 0-Error Reconciliation Complete — Demand Archive aur SAP VL06O ki sabhi {auditRows.length} lines exact match hain!
                            </p>
                          )}
                        </div>
                        <div className="flex flex-wrap items-center gap-2 shrink-0">
                          {totalRawIssues > 0 && (
                            <button
                              type="button"
                              onClick={() =>
                                void copyTextToClipboard(
                                  buildSapCorrectionNote(),
                                  `SAP Correction Note (${
                                    keptIssueRows.length > 0
                                      ? keptIssueRows.length
                                      : activeIssueRows.length
                                  } lines)`
                                )
                              }
                              className="inline-flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-semibold text-teal-900 bg-teal-50 border border-teal-300 hover:bg-teal-100 rounded-md"
                            >
                              <MessageSquare className="w-3.5 h-3.5" />
                              Copy SAP Correction Note
                            </button>
                          )}
                          <button
                            type="button"
                            onClick={() =>
                              void copyTextToClipboard(
                                buildAuditTsv(),
                                `Detailed Audit (${filteredAudit.length} lines)`
                              )
                            }
                            className="inline-flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-semibold text-slate-800 bg-white border border-slate-300 hover:bg-slate-50 rounded-md"
                          >
                            <Copy className="w-3.5 h-3.5" />
                            Copy Audit TSV
                          </button>
                          <button
                            type="button"
                            onClick={() => void exportSapVl06oDateSummaryExcel(result)}
                            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-emerald-700 hover:bg-emerald-800 rounded-md"
                          >
                            <Download className="w-3.5 h-3.5" />
                            Export Full Audit (.xlsx)
                          </button>
                        </div>
                      </div>

                      {/* 0-Error Quick-Fix Action Bar */}
                      {isZeroErrorComplete ? (
                        <div className="mt-3 pt-2.5 border-t border-emerald-200/90 flex flex-wrap items-center justify-between gap-2 bg-emerald-100/70 rounded-md px-3 py-2">
                          <div className="flex items-center gap-2 text-xs font-bold text-emerald-900">
                            <CheckCircle2 className="w-4 h-4 text-emerald-700 shrink-0" />
                            <span>
                              {keptIssueRows.length > 0
                                ? `0 ACTIVE ERRORS — Demand untouched (${keptIssueRows.length} SAP Correction Note marked)`
                                : '100% 0-ERROR RECONCILIATION COMPLETE — Sabhi demands matched & OBDs punched hain!'}
                            </span>
                          </div>
                          <div className="flex flex-wrap items-center gap-2">
                            {keptIssueRows.length > 0 && (
                              <button
                                type="button"
                                onClick={() => clearKeptAuditRows(keptIssueRows)}
                                className="px-2 py-0.5 text-[11px] font-semibold text-slate-700 bg-white hover:bg-slate-100 border border-slate-300 rounded"
                              >
                                Undo Kept ({keptIssueRows.length})
                              </button>
                            )}
                            <span className="text-[11px] font-mono-num font-bold text-emerald-800 bg-white border border-emerald-300 px-2 py-0.5 rounded">
                              0 Active Errors · {visibleAllAuditCount} Lines
                            </span>
                          </div>
                        </div>
                      ) : (
                        <div className="mt-3 pt-2.5 border-t border-slate-200/90 space-y-2">
                          <div className="flex flex-wrap items-center gap-2">
                            <span className="inline-flex items-center gap-1 text-[11px] font-bold text-slate-800 mr-1">
                              <Sparkles className="w-3.5 h-3.5 text-amber-600" />
                              0-Error 1-Click Fix Suggestions:
                            </span>
                            {onFixDemandVehicles && unambiguousVehFixes.length > 0 && (
                              <button
                                type="button"
                                onClick={() =>
                                  onFixDemandVehicles(
                                    unambiguousVehFixes.map((f) => ({
                                      demandId: f.demandId,
                                      oldVehicleNo: f.oldVehicleNo,
                                      newVehicleNo: f.newVehicleNo,
                                    }))
                                  )
                                }
                                className="inline-flex items-center gap-1.5 px-2.5 py-1 text-[11px] font-bold text-white bg-red-700 hover:bg-red-800 rounded-md shadow-xs"
                                title={unambiguousVehFixes
                                  .map(
                                    (f) =>
                                      `${f.colorCode || f.demandId}: ${f.oldVehicleNo} → ${f.newVehicleNo} (${f.lineCount} lines)`
                                  )
                                  .join('\n')}
                              >
                                <Truck className="w-3.5 h-3.5" />
                                Fix All Veh Swaps ({unambiguousVehFixes.length} Truck ·{' '}
                                {unambiguousVehFixes.reduce((s, f) => s + f.lineCount, 0)} lines)
                              </button>
                            )}
                            {onSyncSapPlants && plantSyncItems.length > 0 && (
                              <button
                                type="button"
                                onClick={() => onSyncSapPlants(plantSyncItems)}
                                className="inline-flex items-center gap-1.5 px-2.5 py-1 text-[11px] font-bold text-white bg-indigo-700 hover:bg-indigo-800 rounded-md shadow-xs"
                              >
                                <Building2 className="w-3.5 h-3.5" />
                                Sync Plant → VL06O ({plantSyncItems.length} lines)
                              </button>
                            )}
                            {onSyncMismatchPlannedQty && qtyMismatchSyncItems.length > 0 && (
                              <button
                                type="button"
                                onClick={() => onSyncMismatchPlannedQty(qtyMismatchSyncItems)}
                                className="inline-flex items-center gap-1.5 px-2.5 py-1 text-[11px] font-bold text-white bg-blue-700 hover:bg-blue-800 rounded-md shadow-xs"
                              >
                                <Check className="w-3.5 h-3.5" />
                                Sync All Qty Diffs ({qtyMismatchSyncItems.length})
                              </button>
                            )}
                            {onSyncMismatchPlannedQty && unbilledLineReturnItems.length > 0 && (
                              <button
                                type="button"
                                onClick={() => onSyncMismatchPlannedQty(unbilledLineReturnItems)}
                                className="inline-flex items-center gap-1.5 px-2.5 py-1 text-[11px] font-bold text-rose-900 bg-rose-100 hover:bg-rose-200 border border-rose-300 rounded-md"
                              >
                                <RotateCcw className="w-3.5 h-3.5" />
                                Return Unbilled to Pending ({unbilledLineReturnItems.length})
                              </button>
                            )}
                            {onMarkCarryForwardNextDay && noVl06oDemandIds.length > 0 && (
                              <button
                                type="button"
                                onClick={() =>
                                  onMarkCarryForwardNextDay(
                                    noVl06oDemandIds,
                                    'VL06O Pending - Carry Forward Next Day'
                                  )
                                }
                                className="inline-flex items-center gap-1.5 px-2.5 py-1 text-[11px] font-bold text-amber-950 bg-amber-100 hover:bg-amber-200 border border-amber-300 rounded-md"
                              >
                                <Calendar className="w-3.5 h-3.5" />
                                Carry Forward Pending ({noVl06oDemandIds.length} Truck)
                              </button>
                            )}
                            {extraSapIssueCount > 0 && (
                              <button
                                type="button"
                                onClick={() => setActiveSubTab('unmatched')}
                                className="inline-flex items-center gap-1.5 px-2.5 py-1 text-[11px] font-bold text-purple-950 bg-purple-100 hover:bg-purple-200 border border-purple-300 rounded-md"
                              >
                                <PlusCircle className="w-3.5 h-3.5" />
                                Review Extra SAP ({extraSapIssueCount}) →
                              </button>
                            )}
                            {readyToPunchMatches.length > 0 && (
                              <button
                                type="button"
                                onClick={() => {
                                  onApplyMatchedObds(
                                    readyToPunchMatches.map((m) => ({
                                      demandId: m.demandId,
                                      obdNo: m.suggestedObdNos.join(', '),
                                      obdDateIso: m.suggestedObdDateIso || recoDateIso,
                                      matchedLineObds: m.matchedLineObds,
                                    }))
                                  );
                                }}
                                className="inline-flex items-center gap-1.5 px-2.5 py-1 text-[11px] font-bold text-white bg-emerald-700 hover:bg-emerald-800 rounded-md shadow-xs"
                              >
                                <ClipboardCheck className="w-3.5 h-3.5" />
                                Auto-Punch Ready OBDs ({readyToPunchMatches.length})
                              </button>
                            )}
                            {activeIssueRows.length > 0 && (
                              <button
                                type="button"
                                onClick={() => keepAllAuditRows(activeIssueRows)}
                                className="inline-flex items-center gap-1.5 px-2.5 py-1 text-[11px] font-bold text-slate-800 bg-white hover:bg-slate-100 border border-slate-400 rounded-md"
                                title="Demand mein koi badlav nahi karega — sabhi alerts ko 'Demand Kept (SAP Issue)' mark karega"
                              >
                                <CheckCircle2 className="w-3.5 h-3.5 text-teal-700" />
                                Keep Demand As-Is — No Change ({activeIssueRows.length})
                              </button>
                            )}
                          </div>
                          <div className="text-[10.5px] text-slate-600">
                            <strong>Demand nahi badalni?</strong> Kisi bhi row par{' '}
                            <span className="font-semibold text-teal-800">
                              Keep Demand (No Change)
                            </span>{' '}
                            dabayein — Demand bilkul touch nahi hogi aur aap{' '}
                            <span className="font-semibold text-teal-800">
                              Copy SAP Correction Note
                            </span>{' '}
                            se SAP team ko galti bhej sakte hain.
                          </div>
                        </div>
                      )}

                      {auditSum && (
                        <div className="grid grid-cols-2 sm:grid-cols-4 lg:grid-cols-8 gap-2 mt-3 pt-2.5 border-t border-slate-200/80 text-[11px] font-mono-num">
                          <div className="bg-white/90 rounded border border-slate-200 px-2 py-1.5">
                            <div className="text-[10px] text-slate-500">Exact OK</div>
                            <div className="font-bold text-emerald-700">{auditSum.matchedExactCount}</div>
                          </div>
                          <div className="bg-white/90 rounded border border-slate-200 px-2 py-1.5">
                            <div className="text-[10px] text-slate-500">ATP Split</div>
                            <div className="font-bold text-teal-700">{auditSum.atpSplitCount}</div>
                          </div>
                          <div className="bg-white/90 rounded border border-slate-200 px-2 py-1.5">
                            <div className="text-[10px] text-slate-500">Short Billed</div>
                            <div className="font-bold text-red-700">
                              {auditSum.shortBilledCount} (−{auditSum.totalShortBags}b)
                            </div>
                          </div>
                          <div className="bg-white/90 rounded border border-slate-200 px-2 py-1.5">
                            <div className="text-[10px] text-slate-500">Over Billed</div>
                            <div className="font-bold text-orange-700">
                              {auditSum.overBilledCount} (+{auditSum.totalOverBags}b)
                            </div>
                          </div>
                          <div className="bg-white/90 rounded border border-slate-200 px-2 py-1.5">
                            <div className="text-[10px] text-slate-500">Unbilled in Truck</div>
                            <div className="font-bold text-rose-700">
                              {auditSum.unbilledLineInBilledTruckCount}
                            </div>
                          </div>
                          <div className="bg-white/90 rounded border border-slate-200 px-2 py-1.5">
                            <div className="text-[10px] text-slate-500">Truck Pending</div>
                            <div className="font-bold text-amber-800">
                              {activeNoVl06oCount}
                              {nonIssueNoVl06oRows.length > 0 && (
                                <span className="ml-1 text-[9.5px] font-normal text-slate-500">
                                  (+{nonIssueNoVl06oRows.length} Old/Absent)
                                </span>
                              )}
                            </div>
                          </div>
                          <div className="bg-white/90 rounded border border-slate-200 px-2 py-1.5">
                            <div className="text-[10px] text-slate-500">Extra SAP</div>
                            <div className="font-bold text-purple-800">
                              {auditSum.extraUnplannedSapCount} ({auditSum.totalExtraSapBags}b)
                            </div>
                          </div>
                          <div className="bg-white/90 rounded border border-slate-200 px-2 py-1.5">
                            <div className="text-[10px] text-slate-500">Veh Swap</div>
                            <div className="font-bold text-red-700">{auditSum.vehicleMismatchCount}</div>
                          </div>
                        </div>
                      )}
                    </div>

                    {absentSapAuditDemandIds.length > 0 && (
                      <div className="rounded-lg border border-amber-300 bg-amber-50 px-3 py-2 flex flex-wrap items-center justify-between gap-2 text-[11px]">
                        <div className="text-amber-950">
                          <strong>{absentSapAuditDemandIds.length} SAP-Auto Demand(s)</strong>{' '}
                          aaj ki latest VL06O file mein nahi mili (purane VL06O export se auto-create hui thi — e.g.{' '}
                          <span className="font-mono-num font-semibold">
                            {absentSapAuditDemandIds.slice(0, 2).join(', ')}
                          </span>
                          {absentSapAuditDemandIds.length > 2
                            ? ` +${absentSapAuditDemandIds.length - 2}`
                            : ''}
                          ). Agar naye VL06O mein OBD/Demand hat gaya hai to Archive &amp; Backups se remove karein.
                        </div>
                        <div className="flex flex-wrap items-center gap-2 shrink-0">
                          <button
                            type="button"
                            onClick={() => updateHidePriorObdDone(!hidePriorObdDone)}
                            className="px-2 py-1 rounded border border-amber-400 bg-white hover:bg-amber-100 text-amber-950 font-semibold"
                          >
                            {hidePriorObdDone ? 'Show Old/Absent Rows' : 'Hide Old/Absent Rows'}
                          </button>
                          {onDeleteStaleSapDemands && (
                            <button
                              type="button"
                              onClick={() => onDeleteStaleSapDemands(absentSapAuditDemandIds)}
                              className="inline-flex items-center gap-1 px-2.5 py-1 rounded bg-red-700 hover:bg-red-800 text-white font-bold"
                            >
                              <Trash2 className="w-3 h-3" />
                              Remove {absentSapAuditDemandIds.length} Absent SAP Demand(s)
                            </button>
                          )}
                        </div>
                      </div>
                    )}

                    {/* Filter Pills + Search */}
                    <div className="flex flex-wrap items-center justify-between gap-2">
                      <div className="flex flex-wrap items-center gap-1.5 text-[11px]">
                        {[
                          { id: 'ALL', label: `All (${visibleAllAuditCount})` },
                          { id: 'ISSUES', label: `⚠️ Active Errors (${totalAuditIssues})` },
                          ...(keptIssueRows.length > 0
                            ? [
                                {
                                  id: 'KEPT_DEMAND',
                                  label: `Demand Kept (${keptIssueRows.length})`,
                                },
                              ]
                            : []),
                          {
                            id: 'SHORT_BILLED',
                            label: `Short (${auditSum?.shortBilledCount || 0})`,
                          },
                          {
                            id: 'UNBILLED_LINE',
                            label: `Unbilled in Truck (${auditSum?.unbilledLineInBilledTruckCount || 0})`,
                          },
                          {
                            id: 'OVER_BILLED',
                            label: `Over (${auditSum?.overBilledCount || 0})`,
                          },
                          {
                            id: 'EXTRA_UNPLANNED_SAP',
                            label: `Extra SAP (${auditSum?.extraUnplannedSapCount || 0})`,
                          },
                          {
                            id: 'NO_SAP_MATCH',
                            label: `No VL06O (${activeNoVl06oCount})`,
                          },
                          ...(absentSapAuditRows.length > 0
                            ? [
                                {
                                  id: 'SAP_ABSENT',
                                  label: `Absent SAP (${absentSapAuditRows.length})`,
                                },
                              ]
                            : []),
                          {
                            id: 'MATCHED_ATP_SPLIT',
                            label: `ATP Split (${auditSum?.atpSplitCount || 0})`,
                          },
                          {
                            id: 'MATCHED_EXACT',
                            label: `Exact (${auditSum?.matchedExactCount || 0})`,
                          },
                          ...(auditSum && auditSum.vehicleMismatchCount > 0
                            ? [
                                {
                                  id: 'VEH_MISMATCH',
                                  label: `Veh Swap (${auditSum.vehicleMismatchCount})`,
                                },
                              ]
                            : []),
                          ...(auditSum && (auditSum.plantMismatchCount || 0) > 0
                            ? [
                                {
                                  id: 'PLANT_MISMATCH',
                                  label: `Plant Shift (${auditSum.plantMismatchCount})`,
                                },
                              ]
                            : []),
                        ].map((f) => (
                          <button
                            key={f.id}
                            type="button"
                            onClick={() => setAuditStatusFilter(f.id)}
                            className={`px-2 py-1 rounded border font-semibold ${
                              auditStatusFilter === f.id
                                ? 'bg-purple-800 text-white border-purple-800'
                                : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
                            }`}
                          >
                            {f.label}
                          </button>
                        ))}
                      </div>

                      <div className="flex flex-wrap items-center gap-2">
                        {nonIssueNoVl06oRows.length > 0 && (
                          <label className="inline-flex items-center gap-1.5 text-[11px] font-semibold text-slate-700 cursor-pointer">
                            <input
                              type="checkbox"
                              checked={hidePriorObdDone}
                              onChange={(e) => updateHidePriorObdDone(e.target.checked)}
                              className="rounded border-slate-300 text-purple-700"
                            />
                            <span>Hide Old OBD / Absent ({nonIssueNoVl06oRows.length})</span>
                          </label>
                        )}
                        <label className="inline-flex items-center gap-1.5 text-[11px] font-semibold text-slate-700 cursor-pointer">
                          <input
                            type="checkbox"
                            checked={auditOnlyToday}
                            onChange={(e) => setAuditOnlyToday(e.target.checked)}
                            className="rounded border-slate-300 text-purple-700"
                          />
                          <span>Only {formatDisplayDate(recoDt)}</span>
                        </label>
                        <div className="relative">
                          <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
                          <input
                            type="text"
                            value={auditSearch}
                            onChange={(e) => setAuditSearch(e.target.value)}
                            placeholder="Search Gaadi, DR, Party, SO, OBD, SKU..."
                            className="pl-7 pr-2.5 py-1 text-xs border border-slate-300 rounded-md w-60 focus:outline-none focus:ring-2 focus:ring-purple-600"
                          />
                        </div>
                      </div>
                    </div>

                    {/* Granular Line-by-Line Audit Table */}
                    <div className="border border-slate-200 rounded-md overflow-x-auto max-h-[420px] overflow-y-auto">
                      <table className="w-full border-collapse text-xs">
                        <thead className="sticky top-0 z-10">
                          <tr className="bg-purple-950 text-white">
                            <th className="py-2 px-2 text-center">#</th>
                            <th className="py-2 px-2 text-left">Audit Status</th>
                            <th className="py-2 px-2 text-left">Demand / Gaadi / Date</th>
                            <th className="py-2 px-2 text-left">Party (DR/AG) &amp; SO</th>
                            <th className="py-2 px-2 text-left">SKU (Planned vs SAP)</th>
                            <th className="py-2 px-2 text-right">Plan</th>
                            <th className="py-2 px-2 text-right">SAP</th>
                            <th className="py-2 px-2 text-right">Diff</th>
                            <th className="py-2 px-2 text-left">OBD No(s)</th>
                            <th className="py-2 px-2 text-left">Galti / Suggestion &amp; 1-Click Fix</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-200">
                          {filteredAudit.length === 0 ? (
                            <tr>
                              <td colSpan={10} className="py-8 text-center text-slate-500">
                                Is filter mein koi audit line nahi mili.
                              </td>
                            </tr>
                          ) : (
                            (showAllAuditRows
                              ? filteredAudit
                              : filteredAudit.slice(0, 400)
                            ).map((r, idx) => {
                              const badge = auditStatusBadge(r.auditStatus, r);
                              const rowKept = isRowKept(r);
                              const rowSuggestions = rowKept ? [] : getRowSuggestions(r);
                              const vehEntry =
                                r.vehicleMismatch && r.demandId
                                  ? vehSwapFixByDemand.get(r.demandId)
                                  : undefined;
                              const singleTargetVeh =
                                vehEntry && vehEntry.sapVehicles.size === 1
                                  ? Array.from(vehEntry.sapVehicles)[0]
                                  : '';
                              return (
                                <tr
                                  key={r.auditId}
                                  className={
                                    rowKept
                                      ? 'bg-teal-50/45 hover:bg-teal-50/75'
                                      : r.isIssue
                                      ? r.auditStatus === 'EXTRA_UNPLANNED_SAP'
                                        ? 'bg-purple-50/40 hover:bg-purple-50/70'
                                        : 'bg-rose-50/35 hover:bg-rose-50/60'
                                      : 'hover:bg-slate-50'
                                  }
                                >
                                  <td className="py-1.5 px-2 text-center font-mono-num text-slate-500">
                                    {idx + 1}
                                  </td>
                                  <td className="py-1.5 px-2 whitespace-nowrap">
                                    <div className="flex flex-col items-start gap-1">
                                      <span
                                        className={`px-1.5 py-0.5 rounded text-[10px] font-bold ${badge.cls}`}
                                      >
                                        {badge.label}
                                      </span>
                                      {rowKept && (
                                        <span className="px-1.5 py-0.5 rounded text-[9.5px] font-bold bg-teal-100 text-teal-900 border border-teal-300">
                                          Demand Kept
                                        </span>
                                      )}
                                    </div>
                                  </td>
                                  <td className="py-1.5 px-2 font-mono-num whitespace-nowrap">
                                    <div className="font-semibold text-slate-900">
                                      {r.demandId ? (
                                        onLoadDemand ? (
                                          <button
                                            type="button"
                                            onClick={() => {
                                              onLoadDemand(r.demandId);
                                              onClose();
                                            }}
                                            className="text-blue-700 hover:underline"
                                          >
                                            {r.demandId}
                                          </button>
                                        ) : (
                                          r.demandId
                                        )
                                      ) : (
                                        <span className="text-purple-800">UNPLANNED</span>
                                      )}
                                      {r.colorCode ? ` · ${r.colorCode}` : ''}
                                    </div>
                                    <div className="text-[11px] text-slate-700">
                                      {r.vehicleNo || '—'}
                                      {r.vehicleMismatch && r.sapVehicleNo ? (
                                        <span className="ml-1 text-red-700 font-bold">
                                          ≠ SAP:{r.sapVehicleNo}
                                        </span>
                                      ) : null}
                                    </div>
                                    <div className="text-[10px] text-slate-500 flex flex-wrap items-center gap-1">
                                      <span>{r.demandDateIso ? formatDisplayDate(r.demandDateIso) : '—'}</span>
                                      {(r.plannedPlantCode || r.sapPlantCode) && (
                                        <span>
                                          · Plant {r.plannedPlantCode || r.sapPlantCode}
                                          {r.plantMismatch && r.sapPlantCode ? (
                                            <span className="text-indigo-700 font-bold">
                                              {' '}→ SAP:{r.sapPlantCode}
                                            </span>
                                          ) : null}
                                        </span>
                                      )}
                                    </div>
                                  </td>
                                  <td className="py-1.5 px-2">
                                    <div className="font-medium text-slate-900">
                                      {r.drCode || '—'}
                                      {r.agNo ? ` (${r.agNo})` : ''} · {r.partyName || '—'}
                                    </div>
                                    <div className="text-[10px] font-mono-num text-slate-500">
                                      SO: {r.salesOrder || '—'}
                                    </div>
                                  </td>
                                  <td className="py-1.5 px-2">
                                    <div className="font-medium text-slate-900">
                                      {r.productDescription || r.materialCode || r.sapMaterialCode}
                                    </div>
                                    <div className="text-[10px] font-mono-num text-slate-500">
                                      {r.materialCode || '—'}
                                      {r.sapMaterialCode && r.sapMaterialCode !== r.materialCode
                                        ? ` → SAP: ${r.sapMaterialCode}`
                                        : ''}
                                    </div>
                                  </td>
                                  <td className="py-1.5 px-2 text-right font-mono-num">
                                    {r.plannedQty}
                                  </td>
                                  <td className="py-1.5 px-2 text-right font-mono-num font-bold text-slate-900">
                                    {r.sapBilledQty}
                                  </td>
                                  <td
                                    className={`py-1.5 px-2 text-right font-mono-num font-bold ${
                                      r.diffQty < 0
                                        ? 'text-red-700'
                                        : r.diffQty > 0
                                        ? 'text-orange-700'
                                        : 'text-emerald-700'
                                    }`}
                                  >
                                    {r.diffQty > 0 ? `+${r.diffQty}` : r.diffQty}
                                  </td>
                                  <td className="py-1.5 px-2 font-mono-num">
                                    <div className="font-semibold text-slate-800">
                                      {r.obdNo || '—'}
                                    </div>
                                    {r.matchedRowDetails && (
                                      <div className="text-[10px] text-slate-500 font-sans">
                                        {r.matchedRowDetails}
                                      </div>
                                    )}
                                  </td>
                                  <td className="py-1.5 px-2 max-w-sm">
                                    <div className="text-[11px] text-slate-800 leading-snug">
                                      {r.diagnosisReason}
                                    </div>

                                    {rowKept ? (
                                      <div className="mt-1.5 flex flex-wrap items-center gap-1.5">
                                        <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-teal-100 border border-teal-300 text-[10px] font-bold text-teal-900">
                                          <CheckCircle2 className="w-3 h-3" />
                                          Demand Kept (No Change · SAP Issue)
                                        </span>
                                        <button
                                          type="button"
                                          onClick={() => toggleKeepDemandRow(r)}
                                          className="px-2 py-0.5 text-[10px] font-semibold text-slate-700 bg-white hover:bg-slate-100 border border-slate-300 rounded"
                                        >
                                          Undo Keep
                                        </button>
                                      </div>
                                    ) : (
                                      <>
                                        {/* Suggestion Mark Callout for every active error/pending row */}
                                        {rowSuggestions.length > 0 && (
                                          <div className="mt-1 px-2 py-1 rounded bg-amber-50 border border-amber-300/90 text-[10.5px] text-amber-950 leading-snug space-y-0.5">
                                            {rowSuggestions.map((tip, tipIdx) => (
                                              <div key={tipIdx} className="flex items-start gap-1">
                                                <Sparkles className="w-3 h-3 text-amber-600 shrink-0 mt-0.5" />
                                                <span>
                                                  <strong className="font-bold">Suggestion:</strong>{' '}
                                                  {tip}
                                                </span>
                                              </div>
                                            ))}
                                          </div>
                                        )}

                                        {/* Live 1-Click Fix Buttons + Keep Demand (No Change) option */}
                                        <div className="mt-1.5 flex flex-wrap items-center gap-1.5">
                                          {onFixDemandVehicles &&
                                            r.vehicleMismatch &&
                                            r.demandId &&
                                            singleTargetVeh && (
                                              <button
                                                type="button"
                                                onClick={() =>
                                                  onFixDemandVehicles([
                                                    {
                                                      demandId: r.demandId,
                                                      oldVehicleNo: r.vehicleNo || '',
                                                      newVehicleNo: singleTargetVeh,
                                                    },
                                                  ])
                                                }
                                                className="inline-flex items-center gap-1 px-2 py-0.5 text-[10px] font-bold text-white bg-red-700 hover:bg-red-800 rounded"
                                              >
                                                <Truck className="w-3 h-3" />
                                                Fix Gaadi → {singleTargetVeh}
                                              </button>
                                            )}

                                          {onSyncSapPlants &&
                                            r.plantMismatch &&
                                            r.sapPlantCode &&
                                            r.demandId && (
                                              <button
                                                type="button"
                                                onClick={() =>
                                                  onSyncSapPlants([
                                                    {
                                                      demandId: r.demandId,
                                                      salesOrder: r.salesOrder,
                                                      drCode: r.drCode,
                                                      materialCode: r.materialCode,
                                                      plantCode: r.sapPlantCode!,
                                                    },
                                                  ])
                                                }
                                                className="inline-flex items-center gap-1 px-2 py-0.5 text-[10px] font-bold text-white bg-indigo-700 hover:bg-indigo-800 rounded"
                                              >
                                                <Building2 className="w-3 h-3" />
                                                Sync Plant → {r.sapPlantCode}
                                              </button>
                                            )}

                                          {onSyncMismatchPlannedQty &&
                                            r.source === 'DEMAND_LINE' &&
                                            r.sapBilledQty > 0 &&
                                            Math.abs(r.diffQty) >= 0.001 && (
                                              <button
                                                type="button"
                                                onClick={() =>
                                                  onSyncMismatchPlannedQty([
                                                    {
                                                      demandId: r.demandId,
                                                      salesOrder: r.salesOrder,
                                                      drCode: r.drCode,
                                                      materialCode: r.materialCode,
                                                      sapBilledQty: r.sapBilledQty,
                                                      obdNo: r.obdNo,
                                                      plantCode: r.sapPlantCode || vl06oPlantOverride || undefined,
                                                    },
                                                  ])
                                                }
                                                className="inline-flex items-center gap-1 px-2 py-0.5 text-[10px] font-bold text-blue-900 bg-blue-50 hover:bg-blue-100 border border-blue-300 rounded"
                                              >
                                                <Check className="w-3 h-3" />
                                                Sync → {r.sapBilledQty} Bags
                                              </button>
                                            )}

                                          {onSyncMismatchPlannedQty &&
                                            r.source === 'DEMAND_LINE' &&
                                            r.auditStatus === 'UNBILLED_LINE' &&
                                            r.plannedQty > 0 && (
                                              <button
                                                type="button"
                                                onClick={() =>
                                                  onSyncMismatchPlannedQty([
                                                    {
                                                      demandId: r.demandId,
                                                      salesOrder: r.salesOrder,
                                                      drCode: r.drCode,
                                                      materialCode: r.materialCode,
                                                      sapBilledQty: 0,
                                                      obdNo: '',
                                                    },
                                                  ])
                                                }
                                                className="inline-flex items-center gap-1 px-2 py-0.5 text-[10px] font-bold text-rose-900 bg-rose-100 hover:bg-rose-200 border border-rose-300 rounded"
                                              >
                                                <RotateCcw className="w-3 h-3" />
                                                Set 0 (Return Pending)
                                              </button>
                                            )}

                                          {onMarkCarryForwardNextDay &&
                                            r.source === 'DEMAND_LINE' &&
                                            r.auditStatus === 'NO_SAP_MATCH' &&
                                            r.isIssue &&
                                            r.demandId && (
                                              <button
                                                type="button"
                                                onClick={() =>
                                                  onMarkCarryForwardNextDay(
                                                    [r.demandId],
                                                    'VL06O Pending - Carry Forward Next Day'
                                                  )
                                                }
                                                className="inline-flex items-center gap-1 px-2 py-0.5 text-[10px] font-bold text-amber-950 bg-amber-100 hover:bg-amber-200 border border-amber-300 rounded"
                                              >
                                                <Calendar className="w-3 h-3" />
                                                Carry Forward Next Day
                                              </button>
                                            )}

                                          {r.auditStatus === 'EXTRA_UNPLANNED_SAP' && r.isIssue && (
                                            <button
                                              type="button"
                                              onClick={() => setActiveSubTab('unmatched')}
                                              className="inline-flex items-center gap-1 px-2 py-0.5 text-[10px] font-bold text-purple-950 bg-purple-100 hover:bg-purple-200 border border-purple-300 rounded"
                                            >
                                              <PlusCircle className="w-3 h-3" />
                                              Open Unmatched Tab →
                                            </button>
                                          )}

                                          {r.isIssue && (
                                            <button
                                              type="button"
                                              onClick={() => toggleKeepDemandRow(r)}
                                              className="inline-flex items-center gap-1 px-2 py-0.5 text-[10px] font-bold text-teal-900 bg-teal-50 hover:bg-teal-100 border border-teal-300 rounded"
                                              title="Demand ko bilkul change nahi karega — is line ko SAP correction/verified mark karega"
                                            >
                                              <CheckCircle2 className="w-3 h-3" />
                                              Keep Demand (No Change)
                                            </button>
                                          )}

                                          {onDeleteStaleSapDemands &&
                                            r.isSapAutoAbsent &&
                                            r.demandId && (
                                              <button
                                                type="button"
                                                onClick={() => onDeleteStaleSapDemands([r.demandId])}
                                                className="inline-flex items-center gap-1 px-2 py-0.5 text-[10px] font-bold text-white bg-red-700 hover:bg-red-800 rounded"
                                              >
                                                <Trash2 className="w-3 h-3" />
                                                Remove Absent SAP
                                              </button>
                                            )}

                                          {onLoadDemand &&
                                            r.demandId &&
                                            (r.isSapAutoAbsent ||
                                              (r.isIssue &&
                                                (r.auditStatus === 'NO_SAP_MATCH' ||
                                                  r.auditStatus === 'UNBILLED_LINE' ||
                                                  (r.vehicleMismatch && !singleTargetVeh)))) && (
                                              <button
                                                type="button"
                                                onClick={() => {
                                                  onLoadDemand(r.demandId);
                                                  onClose();
                                                }}
                                                className="inline-flex items-center gap-1 px-2 py-0.5 text-[10px] font-semibold text-slate-700 bg-white hover:bg-slate-100 border border-slate-300 rounded"
                                              >
                                                Open Demand
                                              </button>
                                            )}
                                        </div>
                                      </>
                                    )}
                                  </td>
                                </tr>
                              );
                            })
                          )}
                        </tbody>
                      </table>
                      {filteredAudit.length > 400 && (
                        <div className="px-3 py-2 bg-purple-50 border-t border-purple-200 flex items-center justify-between text-[11px] text-purple-950">
                          <span>
                            Showing {showAllAuditRows ? filteredAudit.length : 400} of{' '}
                            <strong>{filteredAudit.length}</strong> audit lines.
                          </span>
                          <button
                            type="button"
                            onClick={() => setShowAllAuditRows((v) => !v)}
                            className="px-2.5 py-0.5 rounded bg-white border border-purple-300 font-semibold hover:bg-purple-100"
                          >
                            {showAllAuditRows ? 'Show First 400' : `Show All (${filteredAudit.length})`}
                          </button>
                        </div>
                      )}
                    </div>
                  </div>
                );
              })()}
            </>
          )}
        </div>

        <div className="px-5 py-3 border-t border-slate-200 bg-slate-50 flex flex-wrap items-center justify-between gap-2">
          <div className="text-[11px] text-slate-600 flex items-center gap-1.5">
            <AlertTriangle className="w-3.5 h-3.5 text-amber-600 shrink-0" />
            <span>
              Checkboxes pre-select un-punched demands; you can also re-punch/update OBD for already punched demands.
            </span>
          </div>
          <div className="flex items-center gap-2">
            {!embedded && (
              <button
                type="button"
                onClick={onClose}
                className="px-3.5 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-100 rounded-md"
              >
                Close
              </button>
            )}
            <button
              type="button"
              disabled={!result || selectedDemands.size === 0}
              onClick={handleApplySelected}
              className="inline-flex items-center gap-1.5 px-4 py-1.5 text-xs font-semibold text-white bg-emerald-700 hover:bg-emerald-800 disabled:opacity-45 rounded-md"
            >
              <ClipboardCheck className="w-3.5 h-3.5" />
              Auto-Punch {selectedDemands.size} Selected OBDs
            </button>
          </div>
        </div>
      </div>
    </div>
  );
});

export const SapBillingReconcilerModal: React.FC<SapBillingReconcilerModalProps> = (props) => {
  const latestRef = useRef(props);
  latestRef.current = props;

  const onClose = useCallback(() => latestRef.current.onClose(), []);
  const onPersistSnapshot = useCallback(
    (snap: PersistedSapBillingRecoSnapshot) => latestRef.current.onPersistSnapshot?.(snap),
    []
  );
  const onApplyMatchedObds = useCallback(
    (
      pairs: Array<{
        demandId: string;
        obdNo: string;
        obdDateIso?: string;
        matchedLineObds?: SapBillingMatchedLineObd[];
      }>
    ) => latestRef.current.onApplyMatchedObds(pairs),
    []
  );
  const onSyncMismatchPlannedQty = useCallback(
    (items: SapBillingMismatchSyncItem[]) => latestRef.current.onSyncMismatchPlannedQty?.(items),
    []
  );
  const onSyncSapPlants = useCallback(
    (items: SapBillingPlantSyncItem[]) => latestRef.current.onSyncSapPlants?.(items),
    []
  );
  const onCreateDemandsFromSap = useCallback(
    (
      groups: Array<{
        vehicleNo: string;
        route: string;
        demandDateIso: string;
        rows: SapBillingExcelLine[];
      }>,
      opts?: { openDemandView?: boolean }
    ): number => latestRef.current.onCreateDemandsFromSap?.(groups, opts) ?? 0,
    []
  );
  const onMergeUnmatchedIntoDemand = useCallback(
    (
      demandId: string,
      rows: SapBillingExcelLine[],
      opts?: { openDemandView?: boolean }
    ): boolean => latestRef.current.onMergeUnmatchedIntoDemand?.(demandId, rows, opts) ?? false,
    []
  );
  const onMarkCarryForwardNextDay = useCallback(
    (demandIds: string[], reason?: string) =>
      latestRef.current.onMarkCarryForwardNextDay?.(demandIds, reason),
    []
  );
  const onFixDemandVehicles = useCallback(
    (fixes: Array<{ demandId: string; oldVehicleNo: string; newVehicleNo: string }>) =>
      latestRef.current.onFixDemandVehicles?.(fixes),
    []
  );
  const onDeleteStaleSapDemands = useCallback(
    (demandIds: string[]) => latestRef.current.onDeleteStaleSapDemands?.(demandIds),
    []
  );
  const onLoadDemand = useCallback(
    (demandId: string) => latestRef.current.onLoadDemand?.(demandId),
    []
  );
  const onOpenFullReco360 = useCallback(() => latestRef.current.onOpenFullReco360?.(), []);
  const onSyncWatchFolder = useCallback(
    () => latestRef.current.watchSyncInfo?.onSyncWatchFolder(),
    []
  );
  const onOpenWatchModal = useCallback(
    () => latestRef.current.watchSyncInfo?.onOpenWatchModal?.(),
    []
  );

  const hasWatch = Boolean(props.watchSyncInfo);
  const watchActive = Boolean(props.watchSyncInfo?.active);
  const watchNeedsResume = Boolean(props.watchSyncInfo?.needsPermissionResume);
  const watchFolderLabel = props.watchSyncInfo?.folderLabel;
  const watchScanning = Boolean(props.watchSyncInfo?.scanning);
  const hasWatchModal = Boolean(props.watchSyncInfo?.onOpenWatchModal);

  const stableWatchSyncInfo = useMemo(
    () =>
      hasWatch
        ? {
            active: watchActive,
            needsPermissionResume: watchNeedsResume,
            folderLabel: watchFolderLabel,
            scanning: watchScanning,
            onSyncWatchFolder,
            onOpenWatchModal: hasWatchModal ? onOpenWatchModal : undefined,
          }
        : undefined,
    [
      hasWatch,
      watchActive,
      watchNeedsResume,
      watchFolderLabel,
      watchScanning,
      hasWatchModal,
      onSyncWatchFolder,
      onOpenWatchModal,
    ]
  );

  return (
    <SapBillingReconcilerModalInner
      open={props.open}
      embedded={props.embedded}
      onClose={onClose}
      archive={props.archive}
      backupDemandIds={props.backupDemandIds}
      cleanedData={props.cleanedData}
      partyRouteMaster={props.partyRouteMaster}
      historicalObdNos={props.historicalObdNos}
      initialSnapshot={props.initialSnapshot}
      initialSubTab={props.initialSubTab}
      onPersistSnapshot={props.onPersistSnapshot ? onPersistSnapshot : undefined}
      defaultBagWeightKg={props.defaultBagWeightKg}
      onApplyMatchedObds={onApplyMatchedObds}
      onSyncMismatchPlannedQty={props.onSyncMismatchPlannedQty ? onSyncMismatchPlannedQty : undefined}
      onSyncSapPlants={props.onSyncSapPlants ? onSyncSapPlants : undefined}
      onCreateDemandsFromSap={props.onCreateDemandsFromSap ? onCreateDemandsFromSap : undefined}
      onMergeUnmatchedIntoDemand={props.onMergeUnmatchedIntoDemand ? onMergeUnmatchedIntoDemand : undefined}
      onMarkCarryForwardNextDay={props.onMarkCarryForwardNextDay ? onMarkCarryForwardNextDay : undefined}
      onFixDemandVehicles={props.onFixDemandVehicles ? onFixDemandVehicles : undefined}
      onDeleteStaleSapDemands={props.onDeleteStaleSapDemands ? onDeleteStaleSapDemands : undefined}
      onLoadDemand={props.onLoadDemand ? onLoadDemand : undefined}
      onOpenFullReco360={props.onOpenFullReco360 ? onOpenFullReco360 : undefined}
      watchSyncInfo={stableWatchSyncInfo}
    />
  );
};

