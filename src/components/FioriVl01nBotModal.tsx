import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  ArrowRight,
  BookOpen,
  Bot,
  Check,
  CheckCircle2,
  ClipboardCheck,
  Cloud,
  Copy,
  Download,
  ExternalLink,
  FileSpreadsheet,
  FolderOpen,
  PauseCircle,
  Play,
  Plus,
  Printer,
  RefreshCw,
  RotateCcw,
  Save,
  Send,
  SkipForward,
  SlidersHorizontal,
  Sparkles,
  Terminal,
  Trash2,
  Truck,
  X,
  Zap,
} from 'lucide-react';
import { ArchiveRecord, CleanedOrderRow, DemandLogisticsMeta, DemandMatrixData } from '../types/demand';
import { copyTextToClipboard } from '../utils/clipboard';
import {
  applyDc10SplitsToQueuePayload,
  applySkuLedgerToQueuePayload,
  BatchSplitMode,
  buildFioriVl01nQueuePayload,
  buildForceObdBalanceGroups,
  buildSeedLedgerFromArchive,
  buildUnifiedVl01nQueueState,
  clearVl01nDemandMemoryInExtension,
  clearVl01nQueueInExtension,
  Dc10SplitConfig,
  DEFAULT_DC10_SEPARATE_OBD_SKUS,
  DemandBotSignalEntry,
  downloadFioriVl01nExtensionZip,
  VL01N_BOT_VERSIONS,
  type Vl01nBotVersionId,
  findSkuLedgerEntry,
  FioriVl01nSalesOrderJob,
  FioriVl01nTruckQueue,
  getTodayDemandSummaries,
  loadBatchSplitModeSetting,
  loadDc10SeparateSkuPatterns,
  loadPauseBeforePgiSetting,
  loadSaveObdOnlySetting,
  matchesDc10SeparateObdRule,
  NEW_ORDER_ALERTS_MIRROR_KEY,
  parseCapturedObdLines,
  parseDc10SeparateSkuPatterns,
  planAutoDc10OrderJobs,
  publishVl01nQueueToExtension,
  REOBD_DEMANDS_MIRROR_KEY,
  saveBatchSplitModeSetting,
  saveDc10SeparateSkuPatterns,
  savePauseBeforePgiSetting,
  saveSaveObdOnlySetting,
  seedVl01nLedgerInExtension,
  SKU_LEDGER_MIRROR_KEY,
  SkuLedgerEntry,
  syncLiveVl01nQueueToExtension,
} from '../utils/fioriVl01nExtension';
import {
  BILL_PRINT_BOT_VERSIONS,
  BillPrintBotVersionId,
  downloadChromeAutoPrintBat,
  downloadEdgeAutoPrintBat,
  downloadFioriBillPrintExtensionZip,
  downloadPermanentShortcutBat,
} from '../utils/fioriBillPrintExtension';
import {
  DELIVERY_PRINT_BOT_VERSIONS,
  DeliveryPrintBotVersionId,
  downloadFioriDeliveryPrintExtensionZip,
} from '../utils/fioriDeliveryPrintExtension';
import {
  downloadFioriSapSyncExtensionZip,
  SAP_SYNC_BOT_VERSIONS,
  SapSyncBotVersionId,
} from '../utils/fioriSapSyncExtension';
import {
  clearVl02nQueueInExtension,
  collectArchiveObdSummaries,
  downloadFioriVl02nExtensionZip,
  escapeRegexForPattern,
  loadSavedVl02nCustomFields,
  normalizeVl02nVehicleNo,
  parseBulkVl02nRows,
  publishVl02nQueueToExtension,
  saveVl02nCustomFields,
  VL02N_BOT_VERSIONS,
  Vl02nActionMode,
  Vl02nBotVersionId,
  Vl02nBulkEditJob,
  Vl02nCustomFieldRule,
  Vl02nQueuePayload,
} from '../utils/fioriVl02nExtension';
import { normalizeSalesOrderKey } from '../utils/soCopyTracker';
import { isAndroidMobileRuntime } from '../utils/watchFolderSync';

interface FioriVl01nBotModalProps {
  open: boolean;
  onClose: () => void;
  initialMode?: 'vl01n' | 'vl02n' | 'billing' | 'delivery_print' | 'sap_sync';
  currentMatrix: DemandMatrixData | null;
  archive: ArchiveRecord[];
  cleanedData: CleanedOrderRow[];
  materialSlocs: Record<string, string>;
  demandMeta?: Record<string, DemandLogisticsMeta>;
  externalSkuLedger?: Record<string, SkuLedgerEntry>;
  onSkuLedgerChange?: (ledger: Record<string, SkuLedgerEntry>) => void;
  externalReObdDemands?: Record<string, DemandBotSignalEntry>;
  onReObdDemandsChange?: (map: Record<string, DemandBotSignalEntry>) => void;
  externalNewOrderAlerts?: Record<string, DemandBotSignalEntry>;
  externalDc10SeparateSkus?: string[];
  onDc10SeparateSkusChange?: (patterns: string[]) => void;
  onSetOrderSkip?: (demandId: string, salesOrder: string, skip: boolean, reason?: string) => void;
  onMarkTrucksDone?: (trucks: FioriVl01nTruckQueue[]) => void;
  onMarkOrderDone?: (truck: FioriVl01nTruckQueue, order: FioriVl01nSalesOrderJob) => void;
  onRunTargetedOrder?: (demandId: string, salesOrder?: string) => void;
  cloudConnected?: boolean;
  syncBusy?: boolean;
  onPullCloudNow?: () => void;
  onOpenMultiSapDrop?: () => void;
  onOpenAndroidSyncCenter?: () => void;
  onApplyCapturedObds?: (
    pairs: Array<{ demandId: string; obdNo: string }>
  ) => void;
  onApplyPrintedBills?: (
    entries: Array<{ billNo: string; obdNo?: string; salesOrder?: string; partyName?: string; at?: string }>
  ) => void;
  onOpenBulkObdModal?: () => void;
  onOpenDemo?: () => void;
}

export const FioriVl01nBotModal: React.FC<FioriVl01nBotModalProps> = ({
  open,
  onClose,
  initialMode = 'vl01n',
  currentMatrix,
  archive,
  cleanedData,
  materialSlocs,
  demandMeta,
  externalSkuLedger,
  onSkuLedgerChange,
  externalReObdDemands,
  onReObdDemandsChange,
  externalNewOrderAlerts,
  externalDc10SeparateSkus,
  onDc10SeparateSkusChange,
  onSetOrderSkip,
  onMarkTrucksDone,
  onMarkOrderDone,
  onRunTargetedOrder,
  cloudConnected = false,
  syncBusy = false,
  onPullCloudNow,
  onOpenMultiSapDrop,
  onOpenAndroidSyncCenter,
  onApplyCapturedObds,
  onApplyPrintedBills,
  onOpenBulkObdModal,
  onOpenDemo,
}) => {
  const isAndroidRuntime = isAndroidMobileRuntime();
  const [activeBotTab, setActiveBotTab] = useState<
    'vl01n' | 'vl02n' | 'billing' | 'delivery_print' | 'sap_sync' | 'cheatsheet'
  >(initialMode);
  const getModalLocalDateIso = () => {
    const d = new Date();
    const y = d.getFullYear();
    const m = String(d.getMonth() + 1).padStart(2, '0');
    const day = String(d.getDate()).padStart(2, '0');
    return `${y}-${m}-${day}`;
  };
  const [scope, setScope] = useState<'current' | 'today_and_pending' | 'today' | 'date' | 'pending_all'>(
    'today_and_pending'
  );
  const [selectedDateIso, setSelectedDateIso] = useState<string>(getModalLocalDateIso);
  const [selectedDemandIds, setSelectedDemandIds] = useState<string[]>([]);
  const [ignoreDoneSku, setIgnoreDoneSku] = useState(true);
  const [confirmMarkAllDone, setConfirmMarkAllDone] = useState(false);
  const [pauseBeforePgi, setPauseBeforePgi] = useState<boolean>(() =>
    loadPauseBeforePgiSetting()
  );
  const [saveObdOnly, setSaveObdOnly] = useState<boolean>(() =>
    loadSaveObdOnlySetting()
  );
  const [batchSplitMode, setBatchSplitMode] = useState<BatchSplitMode>(() =>
    loadBatchSplitModeSetting()
  );
  const [skuLedger, setSkuLedger] = useState<Record<string, SkuLedgerEntry>>(() => {
    try {
      const raw = localStorage.getItem(SKU_LEDGER_MIRROR_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (parsed && typeof parsed === 'object') return parsed as Record<string, SkuLedgerEntry>;
      }
    } catch {
      // ignore storage errors
    }
    return {};
  });
  const [reObdDemands, setReObdDemands] = useState<Record<string, DemandBotSignalEntry>>(() => {
    try {
      const raw = localStorage.getItem(REOBD_DEMANDS_MIRROR_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (parsed && typeof parsed === 'object') return parsed as Record<string, DemandBotSignalEntry>;
      }
    } catch {
      // ignore
    }
    return {};
  });
  const [newOrderAlerts, setNewOrderAlerts] = useState<Record<string, DemandBotSignalEntry>>(() => {
    try {
      const raw = localStorage.getItem(NEW_ORDER_ALERTS_MIRROR_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (parsed && typeof parsed === 'object') return parsed as Record<string, DemandBotSignalEntry>;
      }
    } catch {
      // ignore
    }
    return {};
  });
  const [copiedQueue, setCopiedQueue] = useState(false);
  const [downloading, setDownloading] = useState(false);
  const [downloadMsg, setDownloadMsg] = useState('');
  const [billDownloading, setBillDownloading] = useState(false);
  const [billDownloadMsg, setBillDownloadMsg] = useState('');
  const [obdPrintDownloading, setObdPrintDownloading] = useState(false);
  const [obdPrintDownloadMsg, setObdPrintDownloadMsg] = useState('');
  const [syncDownloading, setSyncDownloading] = useState(false);
  const [syncDownloadMsg, setSyncDownloadMsg] = useState('');
  const [vl02nDownloading, setVl02nDownloading] = useState(false);
  const [vl02nDownloadMsg, setVl02nDownloadMsg] = useState('');
  const [vl02nFeedback, setVl02nFeedback] = useState('');
  const [vl02nActionMode, setVl02nActionMode] = useState<Vl02nActionMode>('save');
  const [vl02nNewVehicle, setVl02nNewVehicle] = useState('');
  const [vl02nOldVehicleFilter, setVl02nOldVehicleFilter] = useState('');
  const [vl02nOnlyIfOldMatches, setVl02nOnlyIfOldMatches] = useState(false);
  const [vl02nCustomFields, setVl02nCustomFields] = useState<Vl02nCustomFieldRule[]>(() =>
    loadSavedVl02nCustomFields()
  );
  const [vl02nNewFieldLabel, setVl02nNewFieldLabel] = useState('');
  const [vl02nNewFieldValue, setVl02nNewFieldValue] = useState('');
  const [vl02nRawObdInput, setVl02nRawObdInput] = useState('');
  const [vl02nSelectedArchiveObds, setVl02nSelectedArchiveObds] = useState<string[]>([]);
  const [vl02nArchiveSearch, setVl02nArchiveSearch] = useState('');
  const [copiedKioskFlag, setCopiedKioskFlag] = useState(false);
  const [capturedRaw, setCapturedRaw] = useState('');
  const [applyFeedback, setApplyFeedback] = useState('');
  const [copiedChecklist, setCopiedChecklist] = useState(false);
  const [dc10Configs, setDc10Configs] = useState<Record<string, Dc10SplitConfig>>({});
  const [dc10SeparateInput, setDc10SeparateInput] = useState<string>(() =>
    loadDc10SeparateSkuPatterns().join(', ')
  );
  const dc10SeparateSkus = useMemo(() => {
    const parsed = parseDc10SeparateSkuPatterns(dc10SeparateInput);
    return parsed.length > 0 ? parsed : DEFAULT_DC10_SEPARATE_OBD_SKUS;
  }, [dc10SeparateInput]);

  useEffect(() => {
    if (open) {
      setActiveBotTab(initialMode);
      setPauseBeforePgi(loadPauseBeforePgiSetting());
      setSaveObdOnly(loadSaveObdOnlySetting());
      setBatchSplitMode(loadBatchSplitModeSetting());
      try {
        const raw = localStorage.getItem(SKU_LEDGER_MIRROR_KEY);
        if (raw) {
          const parsed = JSON.parse(raw);
          if (parsed && typeof parsed === 'object') setSkuLedger(parsed as Record<string, SkuLedgerEntry>);
        }
      } catch {
        // ignore
      }
      try {
        const rawRe = localStorage.getItem(REOBD_DEMANDS_MIRROR_KEY);
        if (rawRe) {
          const parsed = JSON.parse(rawRe);
          if (parsed && typeof parsed === 'object') setReObdDemands(parsed as Record<string, DemandBotSignalEntry>);
        }
      } catch {
        // ignore
      }
      try {
        const rawNew = localStorage.getItem(NEW_ORDER_ALERTS_MIRROR_KEY);
        if (rawNew) {
          const parsed = JSON.parse(rawNew);
          if (parsed && typeof parsed === 'object') setNewOrderAlerts(parsed as Record<string, DemandBotSignalEntry>);
        }
      } catch {
        // ignore
      }
    }
  }, [open, initialMode]);

  useEffect(() => {
    const onMessage = (ev: MessageEvent) => {
      if (ev.data && ev.data.source === 'GD_BOT_SKU_LEDGER' && ev.data.ledger && typeof ev.data.ledger === 'object') {
        setSkuLedger(ev.data.ledger as Record<string, SkuLedgerEntry>);
      } else if (ev.data && ev.data.source === 'GD_BOT_REOBD_DEMANDS') {
        const map = (ev.data.reObdDemands || ev.data.map) as Record<string, DemandBotSignalEntry> | undefined;
        if (map && typeof map === 'object') setReObdDemands(map);
      } else if (ev.data && ev.data.source === 'GD_BOT_NEW_ORDER_ALERTS') {
        const map = (ev.data.newOrderAlerts || ev.data.map) as Record<string, DemandBotSignalEntry> | undefined;
        if (map && typeof map === 'object') setNewOrderAlerts(map);
      } else if (ev.data && ev.data.source === 'GD_BOT_PAUSE_BEFORE_PGI') {
        setPauseBeforePgi(Boolean(ev.data.enabled));
      } else if (ev.data && ev.data.source === 'GD_BOT_SAVE_OBD_ONLY') {
        setSaveObdOnly(Boolean(ev.data.enabled));
      } else if (ev.data && ev.data.source === 'GD_BOT_BATCH_SPLIT_MODE') {
        setBatchSplitMode(ev.data.mode === 'with_picking_plus' ? 'with_picking_plus' : 'button_only');
      }
    };
    const onSignal = (ev: Event) => {
      const detail = (ev as CustomEvent<DemandBotSignalEntry>).detail;
      if (!detail?.demandId) return;
      const dUp = detail.demandId.trim().toUpperCase();
      if (detail.type === 'REOBD_ACTIVE') {
        setReObdDemands((prev) => ({ ...prev, [dUp]: detail }));
      } else if (detail.type === 'NEW_ORDER_ADDED') {
        setNewOrderAlerts((prev) => ({ ...prev, [dUp]: detail }));
      }
    };
    window.addEventListener('message', onMessage);
    window.addEventListener('gd-vl01n-demand-signal', onSignal);
    return () => {
      window.removeEventListener('message', onMessage);
      window.removeEventListener('gd-vl01n-demand-signal', onSignal);
    };
  }, []);

  useEffect(() => {
    if (externalSkuLedger && Object.keys(externalSkuLedger).length > 0) {
      setSkuLedger(externalSkuLedger);
    }
  }, [externalSkuLedger]);

  useEffect(() => {
    if (externalReObdDemands && Object.keys(externalReObdDemands).length > 0) {
      setReObdDemands(externalReObdDemands);
    }
  }, [externalReObdDemands]);

  useEffect(() => {
    if (externalNewOrderAlerts && Object.keys(externalNewOrderAlerts).length > 0) {
      setNewOrderAlerts(externalNewOrderAlerts);
    }
  }, [externalNewOrderAlerts]);

  useEffect(() => {
    if (Array.isArray(externalDc10SeparateSkus) && externalDc10SeparateSkus.length > 0) {
      const joined = externalDc10SeparateSkus.join(', ');
      setDc10SeparateInput((prev) => (prev.trim() === joined.trim() ? prev : joined));
    }
  }, [externalDc10SeparateSkus]);

  const demandSummaries = useMemo(
    () => getTodayDemandSummaries(archive, currentMatrix, undefined, skuLedger, reObdDemands),
    [archive, currentMatrix, skuLedger, reObdDemands]
  );

  const toggleDemandSelection = (demandId: string) => {
    setSelectedDemandIds((prev) =>
      prev.includes(demandId) ? prev.filter((id) => id !== demandId) : [...prev, demandId]
    );
  };

  const unifiedQueue = useMemo(
    () =>
      buildUnifiedVl01nQueueState({
        scope,
        targetDateIso: selectedDateIso,
        selectedDemandIds:
          (scope === 'today' || scope === 'date' || scope === 'today_and_pending') && selectedDemandIds.length > 0
            ? selectedDemandIds
            : undefined,
        focusDemandId:
          currentMatrix && !currentMatrix.isMultiDemand ? currentMatrix.demandId : undefined,
        ignoreDoneSku,
        currentMatrix,
        archive,
        cleanedData,
        materialSlocs,
        demandMeta,
        skuLedger,
        dc10Configs,
        dc10SeparateSkus,
      }),
    [
      scope,
      selectedDateIso,
      selectedDemandIds,
      ignoreDoneSku,
      currentMatrix,
      archive,
      cleanedData,
      materialSlocs,
      demandMeta,
      skuLedger,
      dc10Configs,
      dc10SeparateSkus,
    ]
  );

  const {
    basePayload,
    ledgerFiltered,
    skippedInBase,
    skipFilteredPayload,
    effectivePayload,
    summary,
  } = unifiedQueue;

  const lastModalAutoSyncedSigRef = useRef<string>('');
  useEffect(() => {
    if (!open || activeBotTab !== 'vl01n' || isAndroidRuntime) return;
    const sig = effectivePayload.trucks
      .map((t) =>
        `${t.demandId}:${t.orders
          .map(
            (o) =>
              `${o.jobId}=${o.lines.map((l) => `${l.materialNorm}:${l.qty}`).join(',')}`
          )
          .join(';')}`
      )
      .join('|');
    if (sig === lastModalAutoSyncedSigRef.current) return;
    lastModalAutoSyncedSigRef.current = sig;
    syncLiveVl01nQueueToExtension(effectivePayload);
  }, [open, activeBotTab, isAndroidRuntime, effectivePayload]);

  const ledgerEntryCount = useMemo(() => Object.keys(skuLedger).length, [skuLedger]);

  const getDemandLedgerCount = (demandId: string) => {
    const wantD = String(demandId || '').trim().toUpperCase();
    return Object.values(skuLedger).filter(
      (e) => e && String(e.demandId || '').trim().toUpperCase() === wantD
    ).length;
  };

  const balanceGroups = useMemo(
    () => buildForceObdBalanceGroups(skuLedger),
    [skuLedger]
  );

  const totalBalanceBags = useMemo(
    () =>
      Math.round(
        balanceGroups.reduce((sum, g) => sum + (Number(g.totalRemainingBags) || 0), 0) * 100
      ) / 100,
    [balanceGroups]
  );

  // Set of demand IDs that have short-material / partial ATP balance entries in skuLedger or PARTIAL archive status
  const shortBalanceDemandIdSet = useMemo(() => {
    const s = new Set<string>();
    balanceGroups.forEach((g) => {
      if (g.demandId) s.add(g.demandId.trim().toUpperCase());
    });
    demandSummaries.forEach((ds) => {
      if (ds.obdState === 'PARTIAL') s.add(ds.demandId.trim().toUpperCase());
    });
    return s;
  }, [balanceGroups, demandSummaries]);

  const effectiveArchiveSeedLedger = useMemo(() => {
    const seed = buildSeedLedgerFromArchive(archive, skuLedger);
    return { ...skuLedger, ...seed };
  }, [archive, skuLedger]);

  // Split effective queue into STRICTLY SEPARATE Fresh-Only vs Short/Partial-ATP-Only payloads
  const freshOnlyStats = useMemo(() => {
    const raw = applySkuLedgerToQueuePayload(basePayload, effectiveArchiveSeedLedger, true).payload;
    const freshTrucks = raw.trucks.filter((t) => {
      const dUp = t.demandId.trim().toUpperCase();
      if (shortBalanceDemandIdSet.has(dUp)) return false;
      if (t.obdState === 'PARTIAL') return false;
      return t.orders.some((o) => o.lines.some((l) => !l.preFilteredByLedger));
    }).map((t) => ({
      ...t,
      orders: t.orders.filter((o) => !o.lines.some((l) => l.preFilteredByLedger)),
    })).filter((t) => t.orders.length > 0);
    const payload = applyDc10SplitsToQueuePayload({ ...raw, trucks: freshTrucks }, dc10Configs, dc10SeparateSkus);
    const orderCount = payload.trucks.reduce((sum, t) => sum + t.orders.length, 0);
    return { payload, truckCount: payload.trucks.length, orderCount };
  }, [basePayload, effectiveArchiveSeedLedger, shortBalanceDemandIdSet, dc10Configs, dc10SeparateSkus]);

  const shortPartialStats = useMemo(() => {
    const targetIds = Array.from(shortBalanceDemandIdSet);
    if (targetIds.length === 0) {
      return { payload: { ...basePayload, trucks: [] }, truckCount: 0, orderCount: 0 };
    }
    const rawShort = buildFioriVl01nQueuePayload({
      scope: 'pending_all',
      selectedDemandIds: targetIds,
      currentMatrix,
      archive,
      cleanedData,
      materialSlocs,
      demandMeta,
      skipAutoDc10Split: true,
      dc10SeparateSkus,
    });
    const filtered = applySkuLedgerToQueuePayload(rawShort, effectiveArchiveSeedLedger, true).payload;
    // Narrow to selectedDateIso only when user explicitly picked a specific Date tab
    const dateFilteredTrucks =
      scope === 'date' && selectedDateIso
        ? filtered.trucks.filter((t) => String(t.dateIso || '') === selectedDateIso)
        : filtered.trucks;
    const payload = applyDc10SplitsToQueuePayload(
      { ...filtered, trucks: dateFilteredTrucks },
      dc10Configs,
      dc10SeparateSkus
    );
    const orderCount = payload.trucks.reduce((sum, t) => sum + t.orders.length, 0);
    return { payload, truckCount: payload.trucks.length, orderCount };
  }, [
    shortBalanceDemandIdSet,
    basePayload,
    currentMatrix,
    archive,
    cleanedData,
    materialSlocs,
    demandMeta,
    dc10SeparateSkus,
    effectiveArchiveSeedLedger,
    scope,
    selectedDateIso,
    dc10Configs,
  ]);

  const visibleDemandSummaries = useMemo(() => {
    if (scope === 'date' && selectedDateIso) {
      return demandSummaries.filter((d) => d.dateIso === selectedDateIso);
    }
    if (scope === 'today') {
      return demandSummaries.filter((d) => d.isToday);
    }
    return demandSummaries;
  }, [demandSummaries, scope, selectedDateIso]);

  const handleSyncObdsAndLoadPending = () => {
    // 1. If user pasted any raw captured OBDs, apply them row-wise to App first
    if (parsedCaptured.length > 0 && onApplyCapturedObds) {
      handleApplyObds();
    }
    // 2. Seed all completed archive OBDs into extension skuLedger (fresh-install protection!)
    const activeReObdIds = Object.keys(reObdDemands || {});
    const { seededCount, mergedLedger } = seedVl01nLedgerInExtension(
      archive,
      skuLedger,
      activeReObdIds
    );
    setSkuLedger(mergedLedger);
    onSkuLedgerChange?.(mergedLedger);
    setIgnoreDoneSku(true);

    // 3. Build strictly un-punched Fresh Pending queue for selected Date (or active scope)
    const syncScope = scope === 'date' ? 'date' : scope === 'today' ? 'today' : 'today_and_pending';
    const rawSyncQueue = buildFioriVl01nQueuePayload({
      scope: syncScope,
      targetDateIso: selectedDateIso,
      currentMatrix,
      archive,
      cleanedData,
      materialSlocs,
      demandMeta,
      skipAutoDc10Split: true,
      dc10SeparateSkus,
    });
    const locked = applySkuLedgerToQueuePayload(rawSyncQueue, mergedLedger, true);
    const freshTrucks = locked.payload.trucks.filter((t) => {
      const dUp = t.demandId.trim().toUpperCase();
      return t.obdState !== 'PARTIAL' && !shortBalanceDemandIdSet.has(dUp);
    });
    const finalPayload = applyDc10SplitsToQueuePayload(
      { ...locked.payload, trucks: freshTrucks },
      dc10Configs,
      dc10SeparateSkus
    );
    if (finalPayload.trucks.length > 0) {
      publishVl01nQueueToExtension(finalPayload, false);
    }
    const jobs = finalPayload.trucks.reduce((s, t) => s + t.orders.length, 0);
    const dateLabel = syncScope === 'date' ? selectedDateIso : syncScope === 'today' ? 'Today' : 'Today+Pending';
    setApplyFeedback(
      `✓ Row-wise OBD sync complete (${seededCount} done SKU lines locked in bot)! ${dateLabel}: ${finalPayload.trucks.length} pending gadi (${jobs} fresh OBD jobs) loaded${shortPartialStats.truckCount > 0 ? ` · ${shortPartialStats.truckCount} short/partial alag rakhe gaye` : ''}.`
    );
  };

  const handleSendFreshOnlyQueue = () => {
    const { payload, truckCount, orderCount } = freshOnlyStats;
    if (truckCount === 0) {
      setApplyFeedback('Is date/filter me koi naya fresh un-punched demand nahi hai (done & short/partial alag rakhe gaye).');
      return;
    }
    publishVl01nQueueToExtension(payload, true);
    setApplyFeedback(
      `✓ Fresh Demands Only sent (${truckCount} gadi · ${orderCount} OBD jobs — done & short/partial excluded!).`
    );
  };

  const handleSendShortPartialOnlyQueue = (runImmediately?: boolean) => {
    const { payload, truckCount, orderCount } = shortPartialStats;
    if (truckCount === 0) {
      setApplyFeedback('Koi short-material / partial ATP demand baaki nahi hai.');
      return;
    }
    publishVl01nQueueToExtension(payload, true);
    setApplyFeedback(
      `⚡ Short / Partial ATP Queue sent (${truckCount} gadi · ${orderCount} balance jobs — done lines locked!).${
        runImmediately ? ' SAP VL01N Auto-Run start ho raha hai...' : ''
      }`
    );
    if (runImmediately) {
      window.setTimeout(() => {
        window.postMessage({ source: 'GD_APP_QUEUE', action: 'REMOTE_START_AUTORUN' }, '*');
      }, 280);
    }
  };

  const handleSendBalanceQueue = (onlyDemandId?: string, runImmediately?: boolean) => {
    const targetIds = onlyDemandId
      ? [onlyDemandId]
      : balanceGroups.map((g) => g.demandId).filter(Boolean);
    if (targetIds.length === 0) return;
    const rawBalQueue = buildFioriVl01nQueuePayload({
      scope: 'today_and_pending',
      selectedDemandIds: targetIds,
      focusDemandId: onlyDemandId || targetIds[0],
      currentMatrix,
      archive,
      cleanedData,
      materialSlocs,
      demandMeta,
      skipAutoDc10Split: true,
      dc10SeparateSkus,
    });
    const balFiltered = applySkuLedgerToQueuePayload(rawBalQueue, skuLedger, true);
    const balPayload = applyDc10SplitsToQueuePayload(
      balFiltered.payload,
      dc10Configs,
      dc10SeparateSkus
    );
    if (balPayload.trucks.length === 0) {
      setApplyFeedback(
        onlyDemandId
          ? `Demand ${onlyDemandId} ki balance qty current queue me nahi mili (pehle Pending/Stock sync ya Re-OBD check karein).`
          : 'Kisi bhi balance demand ke liye remaining qty queue me nahi mili.'
      );
      return;
    }
    publishVl01nQueueToExtension(balPayload, true);
    const totalJobs = balPayload.trucks.reduce((s, t) => s + t.orders.length, 0);
    setApplyFeedback(
      `Balance Queue sent (${balPayload.trucks.length} gadi · ${totalJobs} OBD jobs — done lines locked!).${
        runImmediately ? ' SAP VL01N Auto-Run start ho raha hai...' : ''
      }`
    );
    if (runImmediately) {
      window.setTimeout(() => {
        window.postMessage({ source: 'GD_APP_QUEUE', action: 'REMOTE_START_AUTORUN' }, '*');
      }, 280);
    }
  };

  const handleResetDemandMemory = (demandId: string) => {
    clearVl01nDemandMemoryInExtension(demandId);
    const dUp = String(demandId || '').trim().toUpperCase();
    if (dUp) {
      setReObdDemands((prev) => {
        const next = {
          ...prev,
          [dUp]: {
            demandId,
            type: 'REOBD_ACTIVE' as const,
            reason: 'Manual Re-OBD Reset',
            ts: Date.now(),
          },
        };
        onReObdDemandsChange?.(next);
        return next;
      });
    }
    setApplyFeedback(
      `Demand ${demandId} ka OBD memory reset ho gaya! Ab Re-OBD Ready hai.`
    );
  };

  const handleSendSingleFocusDemand = (demandId: string) => {
    const wantId = demandId.trim().toUpperCase();
    const hasTruck = effectivePayload.trucks.some(
      (t) => t.demandId.trim().toUpperCase() === wantId
    );
    const fallbackTrucks = hasTruck
      ? []
      : applyDc10SplitsToQueuePayload(
          {
            ...basePayload,
            trucks: basePayload.trucks.filter(
              (t) => t.demandId.trim().toUpperCase() === wantId
            ),
          },
          dc10Configs,
          dc10SeparateSkus
        ).trucks;
    const focusPayload = {
      ...effectivePayload,
      focusDemandId: demandId,
      trucks: hasTruck
        ? effectivePayload.trucks
        : [...effectivePayload.trucks, ...fallbackTrucks],
    };
    if (focusPayload.trucks.length === 0) return;
    publishVl01nQueueToExtension(focusPayload, true);
    setApplyFeedback(
      `Demand ${demandId} SAP extension par active set ho gaya (baaki pending demands bhi dropdown me safe hain).`
    );
  };

  const handleResetSkuLedger = () => {
    try {
      localStorage.removeItem(SKU_LEDGER_MIRROR_KEY);
    } catch {
      // ignore
    }
    setSkuLedger({});
    onSkuLedgerChange?.({});
    window.dispatchEvent(new CustomEvent('gd-vl01n-sku-ledger-clear'));
    setApplyFeedback('SKU OBD balance memory reset signal bhej diya gaya (sabhi SKU fresh load honge).');
  };

  const buildDefaultDc10Assign = (
    job: FioriVl01nSalesOrderJob,
    count: number,
    prevAssign?: Record<string, number>
  ): Record<string, number> => {
    const nextAssign: Record<string, number> = { ...(prevAssign || {}) };
    if (count <= 1) return nextAssign;
    const soloSlots = Math.max(1, count - 1);
    let usedSolo = 0;
    const assignedMap = new Set<string>();
    // Preserve valid existing manual choices
    job.lines.forEach((ln) => {
      const existing = nextAssign[ln.materialNorm];
      if (existing && existing >= 1 && existing <= count) {
        assignedMap.add(ln.materialNorm);
        if (existing <= soloSlots) usedSolo += 1;
      }
    });
    // 1st pass: assign Nestle DC 10 separate-OBD rule SKUs into solo OBDs
    job.lines.forEach((ln) => {
      if (assignedMap.has(ln.materialNorm)) return;
      if (usedSolo < soloSlots && matchesDc10SeparateObdRule(ln.materialCode || ln.materialNorm, dc10SeparateSkus)) {
        usedSolo += 1;
        nextAssign[ln.materialNorm] = usedSolo;
        assignedMap.add(ln.materialNorm);
      }
    });
    // 2nd pass: all remaining unassigned lines go together into ONE combined OBD (bucket = count)
    job.lines.forEach((ln) => {
      if (!assignedMap.has(ln.materialNorm)) {
        nextAssign[ln.materialNorm] = count;
        assignedMap.add(ln.materialNorm);
      }
    });
    return nextAssign;
  };

  const updateDc10Count = (job: FioriVl01nSalesOrderJob, count: number) => {
    setDc10Configs((prev) => {
      const existing = prev[job.jobId];
      const nextAssign = buildDefaultDc10Assign(job, count, existing?.lineAssignments);
      return {
        ...prev,
        [job.jobId]: {
          count,
          lineAssignments: nextAssign,
          confirmed: count === 1 || job.lines.length <= 1,
        },
      };
    });
  };

  const updateDc10LineBucket = (job: FioriVl01nSalesOrderJob, matNorm: string, bucket: number) => {
    setDc10Configs((prev) => {
      const existing = prev[job.jobId] || { count: 2, lineAssignments: {}, confirmed: false };
      return {
        ...prev,
        [job.jobId]: {
          ...existing,
          confirmed: false,
          lineAssignments: {
            ...existing.lineAssignments,
            [matNorm]: bucket,
          },
        },
      };
    });
  };

  const confirmDc10Config = (job: FioriVl01nSalesOrderJob) => {
    setDc10Configs((prev) => {
      const existing = prev[job.jobId] || { count: 1, lineAssignments: {}, confirmed: false };
      const nextAssign = buildDefaultDc10Assign(job, existing.count, existing.lineAssignments);
      return {
        ...prev,
        [job.jobId]: {
          ...existing,
          lineAssignments: nextAssign,
          confirmed: true,
        },
      };
    });
  };

  const resetDc10ToAutoRule = (jobId: string) => {
    setDc10Configs((prev) => {
      const next = { ...prev };
      delete next[jobId];
      return next;
    });
  };

  const unconfirmDc10Config = (jobId: string) => {
    setDc10Configs((prev) => {
      const existing = prev[jobId];
      if (!existing) return prev;
      return {
        ...prev,
        [jobId]: { ...existing, confirmed: false },
      };
    });
  };

  const parsedCaptured = useMemo(
    () => parseCapturedObdLines(capturedRaw),
    [capturedRaw]
  );

  const handleDownloadExtension = async (version: Vl01nBotVersionId = '8.17') => {
    setDownloading(true);
    setDownloadMsg('');
    try {
      const fileName = await downloadFioriVl01nExtensionZip(version);
      setDownloadMsg(`Downloaded ${fileName} (v${version}) — Unzip karke edge://extensions (ya chrome://extensions) me Load unpacked karein.`);
    } catch {
      setDownloadMsg(`Extension v${version} ZIP download failed. Kripya dubara try karein.`);
    } finally {
      setDownloading(false);
    }
  };

  const handleDownloadBillExtension = async (version: BillPrintBotVersionId = '3.4') => {
    setBillDownloading(true);
    setBillDownloadMsg('');
    try {
      const fileName = await downloadFioriBillPrintExtensionZip(version);
      setBillDownloadMsg(`Downloaded ${fileName} — Unzip karke edge://extensions (ya chrome://extensions) me Load unpacked karein.`);
    } catch {
      setBillDownloadMsg('Billing Print Extension ZIP download failed. Kripya dubara try karein.');
    } finally {
      setBillDownloading(false);
    }
  };

  const handleDownloadDeliveryPrintExtension = async (
    version: DeliveryPrintBotVersionId = '1.7'
  ) => {
    setObdPrintDownloading(true);
    setObdPrintDownloadMsg('');
    try {
      const fileName = await downloadFioriDeliveryPrintExtensionZip(version);
      setObdPrintDownloadMsg(
        `Downloaded ${fileName} — Unzip karke edge://extensions (ya chrome://extensions) me Load unpacked karein. Manage Output Items for Deliveries tab me Alt+Shift+D dabayein.`
      );
    } catch {
      setObdPrintDownloadMsg('Delivery Note Print Extension ZIP download failed. Kripya dubara try karein.');
    } finally {
      setObdPrintDownloading(false);
    }
  };

  const handleDownloadSapSyncExtension = async (version: SapSyncBotVersionId = '1.4') => {
    setSyncDownloading(true);
    setSyncDownloadMsg('');
    try {
      const fileName = await downloadFioriSapSyncExtensionZip(version);
      setSyncDownloadMsg(`Downloaded ${fileName} — Unzip karke edge://extensions (ya chrome://extensions) me Load unpacked karein.`);
    } catch {
      setSyncDownloadMsg('SAP Auto-Sync Extension ZIP download failed. Kripya dubara try karein.');
    } finally {
      setSyncDownloading(false);
    }
  };

  const vl02nArchiveObds = useMemo(
    () => collectArchiveObdSummaries(archive, currentMatrix),
    [archive, currentMatrix]
  );

  const vl02nFilteredArchiveObds = useMemo(() => {
    const q = vl02nArchiveSearch.trim().toUpperCase();
    const oldVehQ = normalizeVl02nVehicleNo(vl02nOldVehicleFilter);
    return vl02nArchiveObds.filter((item) => {
      if (oldVehQ && !item.vehicleNo.includes(oldVehQ)) return false;
      if (!q) return true;
      return (
        item.obdNo.includes(q) ||
        item.vehicleNo.includes(q) ||
        item.demandId.toUpperCase().includes(q) ||
        item.parties.some((p) => p.toUpperCase().includes(q)) ||
        item.salesOrders.some((s) => s.toUpperCase().includes(q))
      );
    });
  }, [vl02nArchiveObds, vl02nArchiveSearch, vl02nOldVehicleFilter]);

  const vl02nParsedPastedJobs = useMemo(
    () => parseBulkVl02nRows(vl02nRawObdInput),
    [vl02nRawObdInput]
  );

  const vl02nCombinedJobs = useMemo((): Vl02nBulkEditJob[] => {
    const map = new Map<string, Vl02nBulkEditJob>();
    for (const item of vl02nArchiveObds) {
      if (!vl02nSelectedArchiveObds.includes(item.obdNo)) continue;
      map.set(item.obdNo, {
        jobId: `VL02N_ARC_${item.obdNo}`,
        obdNo: item.obdNo,
        demandId: item.demandId,
        salesOrder: item.salesOrders.join(', '),
        partyName: item.parties[0] || '',
        oldVehicleNo: item.vehicleNo,
        onlyIfOldVehMatches: vl02nOnlyIfOldMatches,
      });
    }
    for (const pj of vl02nParsedPastedJobs) {
      const prev = map.get(pj.obdNo);
      map.set(pj.obdNo, {
        ...(prev || {}),
        ...pj,
        oldVehicleNo: prev?.oldVehicleNo || (normalizeVl02nVehicleNo(vl02nOldVehicleFilter) || undefined),
        onlyIfOldVehMatches: vl02nOnlyIfOldMatches,
      });
    }
    return Array.from(map.values());
  }, [
    vl02nArchiveObds,
    vl02nSelectedArchiveObds,
    vl02nParsedPastedJobs,
    vl02nOldVehicleFilter,
    vl02nOnlyIfOldMatches,
  ]);

  const updateVl02nCustomFields = (next: Vl02nCustomFieldRule[]) => {
    const saved = saveVl02nCustomFields(next);
    setVl02nCustomFields(saved);
  };

  const handleAddVl02nCustomField = () => {
    const label = vl02nNewFieldLabel.trim();
    if (!label) return;
    const id = `custom_${Date.now().toString(36)}`;
    const next: Vl02nCustomFieldRule[] = [
      ...vl02nCustomFields,
      {
        id,
        label,
        labelPattern: escapeRegexForPattern(label),
        value: vl02nNewFieldValue.trim(),
        enabled: true,
        uppercase: false,
      },
    ];
    updateVl02nCustomFields(next);
    setVl02nNewFieldLabel('');
    setVl02nNewFieldValue('');
  };

  const handleDownloadVl02nExtension = async (version: Vl02nBotVersionId = '1.0') => {
    setVl02nDownloading(true);
    setVl02nDownloadMsg('');
    try {
      const fileName = await downloadFioriVl02nExtensionZip(version);
      setVl02nDownloadMsg(
        `Downloaded ${fileName} — Unzip karke edge://extensions (ya chrome://extensions) me Load unpacked karein. SAP VL02N par Alt+Shift+V dabayein.`
      );
    } catch {
      setVl02nDownloadMsg('VL02N Bulk Edit Extension ZIP download failed. Kripya dubara try karein.');
    } finally {
      setVl02nDownloading(false);
    }
  };

  const handleSendVl02nQueue = async (alsoCopy: boolean) => {
    if (vl02nCombinedJobs.length === 0) {
      setVl02nFeedback('Kripya kam se kam 1 OBD select karein ya paste box me daalein.');
      return;
    }
    const cleanBulkVeh = normalizeVl02nVehicleNo(vl02nNewVehicle);
    const hasCustomVal = vl02nCustomFields.some((f) => f.enabled && f.value.trim());
    const hasRowVal = vl02nCombinedJobs.some(
      (j) => Boolean(j.newVehicleNo || j.driverMobile || j.driverName || j.transporter || j.lrNo)
    );
    if (!cleanBulkVeh && !hasCustomVal && !hasRowVal) {
      setVl02nFeedback('Swap Vehicle No ya koi enabled Custom Tab Field (jaise Driver Mobile) zaroor bharein.');
      return;
    }

    const payload: Vl02nQueuePayload = {
      app: 'GaadiDispatch-Fiori-VL02N',
      version: '1.0.0',
      createdAt: new Date().toISOString(),
      actionMode: vl02nActionMode,
      bulkVehicleNo: cleanBulkVeh,
      filterOldVehicleNo: normalizeVl02nVehicleNo(vl02nOldVehicleFilter) || undefined,
      onlyIfOldVehMatches: vl02nOnlyIfOldMatches,
      customFields: vl02nCustomFields,
      jobs: vl02nCombinedJobs,
    };

    publishVl02nQueueToExtension(payload, true);
    if (alsoCopy) {
      await copyTextToClipboard(
        JSON.stringify(payload, null, 2),
        `VL02N Queue (${vl02nCombinedJobs.length} OBDs)`
      );
    }
    setVl02nFeedback(
      `✓ ${vl02nCombinedJobs.length} OBD job(s) VL02N Bulk Edit Bot ko bhej diye gaye (${vl02nActionMode === 'pgi' ? 'Update + PGI' : 'Save Only'})${cleanBulkVeh ? ` · Veh → ${cleanBulkVeh}` : ''}! Ab SAP VL02N tab par Alt+Shift+V dabakar RUN AUTO karein.`
    );
  };

  const handleCopyKioskFlag = async () => {
    const ok = await copyTextToClipboard('--kiosk-printing', 'Edge --kiosk-printing flag');
    if (ok) {
      setCopiedKioskFlag(true);
      setTimeout(() => setCopiedKioskFlag(false), 2000);
    }
  };

  const handleCopyQueue = async () => {
    if (effectivePayload.trucks.length === 0) return;
    publishVl01nQueueToExtension(effectivePayload, true);
    const json = JSON.stringify(effectivePayload, null, 2);
    const ok = await copyTextToClipboard(
      json,
      `Fiori VL01N Queue (${summary.truckCount} truck, ${summary.totalOrders} OBD job)`
    );
    if (ok) {
      setCopiedQueue(true);
      setTimeout(() => setCopiedQueue(false), 2200);
    }
  };

  const handleClearExtensionQueue = () => {
    clearVl01nQueueInExtension();
    setApplyFeedback('Extension queue clear signal bhej diya gaya!');
  };

  const handleApplyObds = () => {
    if (parsedCaptured.length === 0 || !onApplyCapturedObds) return;
    const soToDemand = new Map<string, string>();
    for (const rec of archive) {
      const sk = normalizeSalesOrderKey(rec.salesOrder);
      if (sk && rec.demandId) soToDemand.set(sk, rec.demandId);
    }

    const byDemand = new Map<string, Set<string>>();
    for (const item of parsedCaptured) {
      const did =
        item.demandId ||
        soToDemand.get(normalizeSalesOrderKey(item.salesOrder)) ||
        (currentMatrix && !currentMatrix.isMultiDemand ? currentMatrix.demandId : '');
      if (!did || !item.obdNo) continue;
      let set = byDemand.get(did);
      if (!set) {
        set = new Set<string>();
        byDemand.set(did, set);
      }
      set.add(item.obdNo);
    }

    const pairs = Array.from(byDemand.entries()).map(([demandId, obds]) => ({
      demandId,
      obdNo: Array.from(obds).join(', '),
    }));

    if (pairs.length === 0) {
      setApplyFeedback('Koi matching Demand ID nahi mila. "Bulk Paste OBDs" try karein.');
      return;
    }

    onApplyCapturedObds(pairs);
    setApplyFeedback(`${pairs.length} demand(s) par captured OBD update kar diya gaya!`);
    setCapturedRaw('');
  };

  const handleExportShiftSummaryCsv = () => {
    const csvCell = (val: unknown): string => {
      const s = String(val ?? '');
      if (/[",\r\n]/.test(s)) return '"' + s.replace(/"/g, '""') + '"';
      return s;
    };

    const todayIso = new Date().toISOString().slice(0, 10);
    const ledgerValues = Object.values(skuLedger || {});
    const capturedBySo = new Map<string, Set<string>>();
    for (const c of parsedCaptured) {
      const sk = normalizeSalesOrderKey(c.salesOrder);
      if (!sk || !c.obdNo) continue;
      let set = capturedBySo.get(sk);
      if (!set) {
        set = new Set<string>();
        capturedBySo.set(sk, set);
      }
      set.add(c.obdNo);
    }

    const relevantArchive = archive.filter((rec) => {
      const d = String(rec.dateTime || '').slice(0, 10);
      const isPunched = Boolean((rec.sapObdNo || '').trim()) || /SAP\s*PUNCHED|BILLED/i.test(rec.status || '');
      return d === todayIso || !isPunched;
    });

    interface DetailRow {
      demandId: string;
      dateIso: string;
      vehicleNo: string;
      partyName: string;
      drCode: string;
      salesOrder: string;
      materialCode: string;
      productDescription: string;
      plannedQty: number;
      punchedQty: number;
      balanceQty: number;
      status: string;
      obdNo: string;
      billNo: string;
      billStatus: string;
    }

    const details: DetailRow[] = [];
    const obdSetAll = new Set<string>();

    for (const rec of relevantArchive) {
      const planned = Math.round((Number(rec.qty) || 0) * 100) / 100;
      const entry = findSkuLedgerEntry(
        skuLedger,
        rec.demandId,
        rec.salesOrder,
        rec.materialCode,
        rec.lineItemNo,
        rec.drCode
      );
      const recObds = String(rec.sapObdNo || '')
        .split(/[\s,;]+/)
        .map((x) => x.trim())
        .filter(Boolean);
      const extraObds = Array.from(capturedBySo.get(normalizeSalesOrderKey(rec.salesOrder)) || []);
      const ledgerObds = Array.isArray(entry?.obds)
        ? entry.obds.map((x) => String(x || '').trim()).filter(Boolean)
        : [];
      const mergedObds = Array.from(new Set([...recObds, ...ledgerObds, ...extraObds]));
      mergedObds.forEach((o) => obdSetAll.add(o));

      const isPunchedRec =
        recObds.length > 0 || /SAP\s*PUNCHED|BILLED/i.test(rec.status || '');
      const punched = isPunchedRec
        ? planned
        : entry
        ? Math.min(planned, Math.max(0, Math.round((Number(entry.punchedQty) || 0) * 100) / 100))
        : mergedObds.length > 0
        ? planned
        : 0;
      const balance = Math.max(0, Math.round((planned - punched) * 100) / 100);
      const statusLabel = balance <= 0 && planned > 0 ? 'PUNCHED' : punched > 0 ? 'PARTIAL' : 'OPEN';

      const billStr = String(rec.sapBillNo || '').trim();
      const billStatus = billStr ? 'PRINTED' : mergedObds.length > 0 ? 'BILL PENDING' : 'OPEN';

      details.push({
        demandId: String(rec.demandId || ''),
        dateIso: String(rec.dateTime || '').slice(0, 10),
        vehicleNo: String(rec.vehicleNo || '').trim().toUpperCase(),
        partyName: String(rec.partyName || ''),
        drCode: String(rec.drCode || ''),
        salesOrder: String(rec.salesOrder || ''),
        materialCode: String(rec.materialCode || ''),
        productDescription: String(rec.productDescription || ''),
        plannedQty: planned,
        punchedQty: punched,
        balanceQty: balance,
        status: statusLabel,
        obdNo: mergedObds.join(' | '),
        billNo: billStr,
        billStatus,
      });
    }

    if (
      currentMatrix &&
      !currentMatrix.isMultiDemand &&
      currentMatrix.demandId &&
      !relevantArchive.some((r) => r.demandId === currentMatrix.demandId)
    ) {
      for (const r of currentMatrix.rows) {
        for (const p of currentMatrix.products) {
          const planned = Math.round((Number(r.quantities[p.key]) || 0) * 100) / 100;
          if (planned <= 0) continue;
          const entry = findSkuLedgerEntry(
            skuLedger,
            currentMatrix.demandId,
            r.salesOrder,
            p.materialCode,
            r.lineItemNos?.[p.key],
            r.drCode
          );
          const punched = entry
            ? Math.min(planned, Math.max(0, Math.round((Number(entry.punchedQty) || 0) * 100) / 100))
            : 0;
          const balance = Math.max(0, Math.round((planned - punched) * 100) / 100);
          const obds = Array.isArray(entry?.obds)
            ? entry.obds.map((x) => String(x || '').trim()).filter(Boolean)
            : [];
          obds.forEach((o) => obdSetAll.add(o));
          details.push({
            demandId: currentMatrix.demandId,
            dateIso: todayIso,
            vehicleNo: String(r.vehicleNo || currentMatrix.vehicleNo || '').trim().toUpperCase(),
            partyName: String(r.partyName || ''),
            drCode: String(r.drCode || ''),
            salesOrder: String(r.salesOrder || ''),
            materialCode: p.materialCode,
            productDescription: p.productDescription,
            plannedQty: planned,
            punchedQty: punched,
            balanceQty: balance,
            status: balance <= 0 ? 'PUNCHED' : punched > 0 ? 'PARTIAL' : 'OPEN',
            obdNo: obds.join(' | '),
            billNo: '',
            billStatus: obds.length > 0 ? 'BILL PENDING' : 'OPEN',
          });
        }
      }
    }

    const demandRouteMap = new Map<string, string>();
    const demandObdMap = new Map<string, Set<string>>();
    const demandBillMap = new Map<string, Set<string>>();
    for (const rec of archive) {
      if (!rec.demandId) continue;
      if (rec.route && !demandRouteMap.has(rec.demandId)) {
        demandRouteMap.set(rec.demandId, rec.route);
      }
      if (rec.sapObdNo) {
        let s = demandObdMap.get(rec.demandId);
        if (!s) {
          s = new Set<string>();
          demandObdMap.set(rec.demandId, s);
        }
        String(rec.sapObdNo)
          .split(/[\s,;]+/)
          .map((x) => x.trim())
          .filter(Boolean)
          .forEach((o) => s!.add(o));
      }
      if (rec.sapBillNo) {
        let bs = demandBillMap.get(rec.demandId);
        if (!bs) {
          bs = new Set<string>();
          demandBillMap.set(rec.demandId, bs);
        }
        String(rec.sapBillNo)
          .split(/[\s,;]+/)
          .map((x) => x.trim())
          .filter(Boolean)
          .forEach((b) => bs!.add(b));
      }
    }
    if (currentMatrix && currentMatrix.demandId && currentMatrix.route && !demandRouteMap.has(currentMatrix.demandId)) {
      demandRouteMap.set(currentMatrix.demandId, currentMatrix.route);
    }
    for (const row of details) {
      if (!row.demandId || !row.obdNo) continue;
      let s = demandObdMap.get(row.demandId);
      if (!s) {
        s = new Set<string>();
        demandObdMap.set(row.demandId, s);
      }
      row.obdNo
        .split('|')
        .map((x) => x.trim())
        .filter(Boolean)
        .forEach((o) => s!.add(o));
    }

    const totalPlanned = Math.round(details.reduce((s, d) => s + d.plannedQty, 0) * 100) / 100;
    const totalPunched = Math.round(details.reduce((s, d) => s + d.punchedQty, 0) * 100) / 100;
    const totalBalance = Math.round(details.reduce((s, d) => s + d.balanceQty, 0) * 100) / 100;
    const punchedDemandCount = demandSummaries.filter((d) => d.obdState === 'PUNCHED').length;

    const rows: string[] = [
      ['GaadiDispatch VL01N Shift Summary', todayIso, '', '', '', '', '', '', '', '', '', '', '', '', ''].map(csvCell).join(','),
      [
        'Total Demands',
        demandSummaries.length,
        'Punched Demands',
        punchedDemandCount,
        'Total Planned Bags',
        totalPlanned,
        'Punched Bags',
        totalPunched,
        'Balance Bags',
        totalBalance,
        'Unique OBDs',
        obdSetAll.size,
        `SKU Memory Rows: ${ledgerValues.length}`,
      ]
        .map(csvCell)
        .join(','),
      '',
      ['DEMAND SUMMARY', 'Demand ID', 'Date', 'Vehicle No', 'Route', 'Color', 'Lines', 'Total Qty', 'OBD Status', 'OBD No', 'Bill No', 'Bill Print Status'].map(csvCell).join(','),
      ...demandSummaries.map((d) => {
        const dObds = Array.from(demandObdMap.get(d.demandId) || []);
        const dBills = Array.from(demandBillMap.get(d.demandId) || []);
        const dBillStatus = dBills.length > 0 ? 'PRINTED' : dObds.length > 0 ? 'BILL PENDING' : 'OPEN';
        return [
          'DEMAND',
          d.demandId,
          d.dateIso,
          d.vehicleNo,
          demandRouteMap.get(d.demandId) || '',
          d.colorCode,
          d.lineCount,
          d.totalQty,
          d.obdState,
          dObds.join(' | '),
          dBills.join(' | '),
          dBillStatus,
        ]
          .map(csvCell)
          .join(',');
      }),
      '',
      [
        'LINE DETAIL',
        'Demand ID',
        'Date',
        'Vehicle No',
        'Party Name',
        'DR Code',
        'Sales Order',
        'Material Code',
        'Product Description',
        'Planned Qty',
        'Punched Qty',
        'Balance Qty',
        'Status',
        'SAP OBD No',
        'Bill No',
        'Bill Print Status',
      ]
        .map(csvCell)
        .join(','),
      ...details.map((d) =>
        [
          'LINE',
          d.demandId,
          d.dateIso,
          d.vehicleNo,
          d.partyName,
          d.drCode,
          d.salesOrder,
          d.materialCode,
          d.productDescription,
          d.plannedQty,
          d.punchedQty,
          d.balanceQty,
          d.status,
          d.obdNo,
          d.billNo,
          d.billStatus,
        ]
          .map(csvCell)
          .join(',')
      ),
    ];

    const blob = new Blob(['\uFEFF' + rows.join('\r\n')], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `GaadiDispatch_Shift_Summary_${todayIso}.csv`;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1500);
    setApplyFeedback(
      `Shift Summary CSV download ho gaya (${demandSummaries.length} demands, ${totalPunched}/${totalPlanned} bags punched, ${obdSetAll.size} OBDs).`
    );
  };

  const shiftChecklist = useMemo(() => {
    const todayIso = new Date().toISOString().slice(0, 10);
    const items: Array<{
      demandId: string;
      vehicleNo: string;
      partyName: string;
      obdNos: string[];
      billNos: string[];
      totalBags: number;
      punchedBags: number;
      shortBags: number;
      balanceBags: number;
      tallyStatus: 'MATCH' | 'SHORT' | 'OPEN';
      obdState: 'OPEN' | 'PARTIAL' | 'PUNCHED';
      billState: 'PRINTED' | 'BILL_PENDING' | 'NO_OBD';
    }> = [];

    for (const ds of demandSummaries) {
      if (!ds.isToday && ds.obdState === 'PUNCHED') {
        const hasPendingBill = archive.some(
          (r) =>
            r.demandId === ds.demandId &&
            Boolean((r.sapObdNo || '').trim()) &&
            !String(r.sapBillNo || '').trim()
        );
        if (!hasPendingBill) continue;
      }

      const dRecs = archive.filter((r) => r.demandId === ds.demandId);
      const obdSet = new Set<string>();
      const billSet = new Set<string>();
      let firstParty = '';
      let balBags = 0;
      let punchedSum = 0;

      for (const r of dRecs) {
        if (!firstParty && r.partyName) firstParty = r.partyName;
        String(r.sapObdNo || '')
          .split(/[\s,;]+/)
          .map((x) => x.trim())
          .filter(Boolean)
          .forEach((o) => obdSet.add(o));
        String(r.sapBillNo || '')
          .split(/[\s,;]+/)
          .map((x) => x.trim())
          .filter(Boolean)
          .forEach((b) => billSet.add(b));
        const le = findSkuLedgerEntry(
          skuLedger,
          r.demandId,
          r.salesOrder,
          r.materialCode,
          r.lineItemNo,
          r.drCode
        );
        const recQty = Math.max(0, Number(r.qty) || 0);
        const isLinePunched =
          Boolean((r.sapObdNo || '').trim()) || /SAP\s*PUNCHED|BILLED/i.test(r.status || '');
        if (isLinePunched) {
          punchedSum += recQty;
        } else if (le) {
          punchedSum += Math.min(recQty, Math.max(0, Number(le.punchedQty) || 0));
        }
        if (le && Number(le.remainingQty || 0) > 0.001) {
          balBags = Math.round((balBags + Number(le.remainingQty || 0)) * 100) / 100;
        }
      }

      if (dRecs.length === 0 && currentMatrix && currentMatrix.demandId === ds.demandId) {
        firstParty = currentMatrix.rows[0]?.partyName || '';
      }

      const obdNos = Array.from(obdSet);
      const billNos = Array.from(billSet);
      const roundedTotal = Math.round(ds.totalQty * 100) / 100;
      const roundedPunched = Math.min(roundedTotal, Math.round(punchedSum * 100) / 100);
      const shortBags = Math.max(0, Math.round((roundedTotal - roundedPunched) * 100) / 100);
      const tallyStatus: 'MATCH' | 'SHORT' | 'OPEN' =
        roundedTotal <= 0 || roundedPunched <= 0
          ? 'OPEN'
          : shortBags <= 0.01
          ? 'MATCH'
          : 'SHORT';
      const billState: 'PRINTED' | 'BILL_PENDING' | 'NO_OBD' =
        billNos.length > 0 ? 'PRINTED' : obdNos.length > 0 || ds.obdState === 'PUNCHED' ? 'BILL_PENDING' : 'NO_OBD';

      items.push({
        demandId: ds.demandId,
        vehicleNo: ds.vehicleNo || 'NO-VEH',
        partyName: firstParty || '—',
        obdNos,
        billNos,
        totalBags: roundedTotal,
        punchedBags: roundedPunched,
        shortBags,
        balanceBags: balBags,
        tallyStatus,
        obdState: ds.obdState,
        billState,
      });
    }

    const obdPendingCount = items.filter((i) => i.obdState !== 'PUNCHED').length;
    const partialBalanceTotal = Math.round(items.reduce((s, i) => s + i.balanceBags, 0) * 100) / 100;
    const billPendingCount = items.filter((i) => i.billState === 'BILL_PENDING').length;
    const billPrintedCount = items.filter((i) => i.billState === 'PRINTED').length;
    const tallyShortCount = items.filter((i) => i.tallyStatus === 'SHORT').length;

    return {
      todayIso,
      items,
      obdPendingCount,
      partialBalanceTotal,
      billPendingCount,
      billPrintedCount,
      tallyShortCount,
    };
  }, [demandSummaries, archive, currentMatrix, skuLedger]);

  const handleCopyShiftChecklist = async () => {
    const lines = [
      `GaadiDispatch Shift Pending Checklist (${shiftChecklist.todayIso})`,
      `OBD Pending: ${shiftChecklist.obdPendingCount} | Tally Mismatches: ${shiftChecklist.tallyShortCount} | Partial Bal: ${shiftChecklist.partialBalanceTotal} bags | Bill Print Pending: ${shiftChecklist.billPendingCount} | Printed: ${shiftChecklist.billPrintedCount}`,
      '---',
      ...shiftChecklist.items.map(
        (i) =>
          `${i.demandId} | ${i.vehicleNo} | ${i.partyName} | Tally:${i.tallyStatus === 'MATCH' ? `OK(${i.punchedBags}/${i.totalBags})` : i.tallyStatus === 'SHORT' ? `SHORT(-${i.shortBags}, ${i.punchedBags}/${i.totalBags})` : `OPEN(0/${i.totalBags})`} | OBD:${i.obdNos.join(',') || i.obdState}${i.balanceBags > 0 ? ` (BAL:${i.balanceBags})` : ''} | Bill:${i.billNos.join(',') || (i.billState === 'BILL_PENDING' ? 'PRINT PENDING' : 'OPEN')}`
      ),
    ];
    const ok = await copyTextToClipboard(lines.join('\n'), 'Shift Pending Checklist');
    if (ok) {
      setCopiedChecklist(true);
      setTimeout(() => setCopiedChecklist(false), 2000);
    }
  };

  const handleSyncCachedPrintedBills = () => {
    if (!onApplyPrintedBills) return;
    try {
      const raw = localStorage.getItem('gd_bill_print_synced_bills_v1');
      if (!raw) {
        setBillDownloadMsg('Abhi Bill Print Bot ka koi synced bill cache me nahi hai — Bill Print Bot me "Sync→App" dabayein.');
        return;
      }
      const parsed = JSON.parse(raw);
      const entries = Array.isArray(parsed?.entries) ? parsed.entries : [];
      if (entries.length === 0) {
        setBillDownloadMsg('Bill cache khali hai.');
        return;
      }
      onApplyPrintedBills(entries);
      setBillDownloadMsg(`${entries.length} printed bill entry(ies) Demand Archive ke saath check & sync kar di gayi!`);
    } catch {
      setBillDownloadMsg('Printed bill cache read karne me error aaya.');
    }
  };

  if (!open) return null;

  return (
    <div
      className="fixed inset-0 z-[70] bg-slate-900/55 backdrop-blur-[1px] flex items-center justify-center p-4"
      onClick={onClose}
    >
      <div
        className="w-full max-w-4xl max-h-[90vh] bg-white rounded-xl border border-slate-300 shadow-2xl flex flex-col overflow-hidden"
        onClick={(e) => e.stopPropagation()}
      >
        {/* Header */}
        <div className="px-5 py-3.5 bg-slate-900 text-white flex items-center justify-between gap-3">
          <div className="flex items-center gap-2.5 min-w-0">
            <div
              className={`w-8 h-8 rounded-lg flex items-center justify-center shrink-0 ${
                activeBotTab === 'billing'
                  ? 'bg-teal-600'
                  : activeBotTab === 'sap_sync'
                  ? 'bg-sky-600'
                  : activeBotTab === 'vl02n'
                  ? 'bg-violet-600'
                  : 'bg-blue-600'
              }`}
            >
              {activeBotTab === 'billing' ? (
                <Printer className="w-4 h-4 text-white" />
              ) : activeBotTab === 'sap_sync' ? (
                <RefreshCw className="w-4 h-4 text-white" />
              ) : activeBotTab === 'vl02n' ? (
                <SlidersHorizontal className="w-4 h-4 text-white" />
              ) : (
                <Bot className="w-4 h-4 text-white" />
              )}
            </div>
            <div className="min-w-0">
              <h2 className="text-sm font-bold truncate">
                {activeBotTab === 'billing'
                  ? 'Edge & Chrome SAP Fiori Manage Billing Bulk Print Bot v3.4'
                  : activeBotTab === 'delivery_print'
                  ? 'Edge & Chrome SAP Fiori Delivery Note Print Bot v1.7'
                  : activeBotTab === 'sap_sync'
                  ? 'Edge & Chrome SAP Fiori Auto-Sync Bot v1.4 (Pending + Stock Multi-Material)'
                  : activeBotTab === 'vl02n'
                  ? 'Edge & Chrome SAP Fiori VL02N Bulk Edit & Vehicle Swap Bot v1.0'
                  : activeBotTab === 'cheatsheet'
                  ? 'VL01N Bot Operational Cheat Sheet & Daily Rule Book'
                  : 'Edge & Chrome SAP Fiori VL01N Auto-Punch Bot v8.17'}
              </h2>
              <p className="text-[11px] text-slate-300 truncate">
                {activeBotTab === 'billing'
                  ? 'Vehicle-No Guard · Zero Focus-Steal · Background-Safe Print · Powercut Guard · Anti-Double-Print'
                  : activeBotTab === 'delivery_print'
                  ? 'Fast Auto (1s/1.5s/4.5s/2×) · Zero Manual Next · Multi Loop · Landscape/Portrait · DESC List'
                  : activeBotTab === 'sap_sync'
                  ? 'Dual-Tab Hourly Cycle: Stock Multiple Material (stock.xlsx) + Pending Order (va05.xlsx) in D:\\SAP_Sync'
                  : activeBotTab === 'vl02n'
                  ? 'Bulk Vehicle Swap · Driver Mobile & Extensible Custom Tab Fields · Pick Calibration · Save / PGI'
                  : activeBotTab === 'cheatsheet'
                  ? 'Step-Barrier Lock · Vehicle-No Block · Real-Time Step Sync · Save-Guard · Tally'
                  : 'Step-Barrier Lock · Strict Vehicle-No Block · Real-Time Step Sync · OBD Save Toggle · Hotkeys'}
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Close Fiori Bot"
            className="p-1.5 rounded-md text-slate-300 hover:text-white hover:bg-slate-800"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        {/* Extension Switcher Bar */}
        <div className="px-5 py-2 bg-slate-100 border-b border-slate-200 flex flex-wrap items-center gap-2">
          <button
            type="button"
            onClick={() => setActiveBotTab('vl01n')}
            className={`inline-flex items-center gap-1.5 px-3 py-1.5 rounded-md text-xs font-bold transition-colors ${
              activeBotTab === 'vl01n'
                ? 'bg-indigo-700 text-white shadow-sm'
                : 'bg-white text-slate-700 border border-slate-300 hover:bg-slate-50'
            }`}
          >
            <Bot className="w-3.5 h-3.5" />
            1. VL01N Auto-Punch (v8.17)
          </button>
          <button
            type="button"
            onClick={() => setActiveBotTab('vl02n')}
            className={`inline-flex items-center gap-1.5 px-3 py-1.5 rounded-md text-xs font-bold transition-colors ${
              activeBotTab === 'vl02n'
                ? 'bg-violet-700 text-white shadow-sm'
                : 'bg-white text-violet-900 border border-violet-300 hover:bg-violet-50'
            }`}
          >
            <SlidersHorizontal className="w-3.5 h-3.5" />
            2. VL02N Bulk Edit &amp; Swap (v1.0)
          </button>
          <button
            type="button"
            onClick={() => setActiveBotTab('billing')}
            className={`inline-flex items-center gap-1.5 px-3 py-1.5 rounded-md text-xs font-bold transition-colors ${
              activeBotTab === 'billing'
                ? 'bg-teal-700 text-white shadow-sm'
                : 'bg-white text-slate-700 border border-slate-300 hover:bg-slate-50'
            }`}
          >
            <Printer className="w-3.5 h-3.5" />
            3. Billing Print (v3.4)
          </button>
          <button
            type="button"
            onClick={() => setActiveBotTab('delivery_print')}
            className={`inline-flex items-center gap-1.5 px-3 py-1.5 rounded-md text-xs font-bold transition-colors ${
              activeBotTab === 'delivery_print'
                ? 'bg-orange-700 text-white shadow-sm'
                : 'bg-white text-orange-900 border border-orange-300 hover:bg-orange-50'
            }`}
          >
            <Printer className="w-3.5 h-3.5" />
            4. Delivery Print (v1.7)
          </button>
          <button
            type="button"
            onClick={() => setActiveBotTab('sap_sync')}
            className={`inline-flex items-center gap-1.5 px-3 py-1.5 rounded-md text-xs font-bold transition-colors ${
              activeBotTab === 'sap_sync'
                ? 'bg-sky-700 text-white shadow-sm'
                : 'bg-white text-slate-700 border border-slate-300 hover:bg-slate-50'
            }`}
          >
            <RefreshCw className="w-3.5 h-3.5" />
            5. SAP Auto-Sync (v1.4)
          </button>
          <button
            type="button"
            onClick={() => setActiveBotTab('cheatsheet')}
            className={`inline-flex items-center gap-1.5 px-3 py-1.5 rounded-md text-xs font-bold transition-colors ${
              activeBotTab === 'cheatsheet'
                ? 'bg-emerald-700 text-white shadow-sm'
                : 'bg-white text-emerald-900 border border-emerald-300 hover:bg-emerald-50'
            }`}
          >
            <BookOpen className="w-3.5 h-3.5" />
            6. Cheat Sheet
          </button>
          <div className="ml-auto flex flex-wrap items-center gap-1.5">
            {onOpenDemo && (
              <button
                type="button"
                onClick={onOpenDemo}
                className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-md text-xs font-bold bg-amber-600 hover:bg-amber-700 text-white shadow-sm transition-colors"
                title="Office hours ke bina yahan SAP VL01N jaisa live demo chala kar saare 7 OBD cases test karein"
              >
                <Play className="w-3.5 h-3.5" />
                Live SAP Demo
              </button>
            )}
            <a
              href="?sap-vl01n-demo=1"
              target="_blank"
              rel="noopener noreferrer"
              className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-md text-xs font-semibold bg-white border border-slate-300 text-slate-800 hover:bg-slate-50 transition-colors"
              title="Alag browser tab me khol kar Alt+Shift+B se apni asli v8.17 extension test karein"
            >
              <ExternalLink className="w-3.5 h-3.5 text-indigo-700" />
              New Tab SAP Test
            </a>
          </div>
        </div>

        {/* Body */}
        <div className="flex-1 overflow-y-auto p-5 space-y-4 text-xs">
          {activeBotTab === 'cheatsheet' ? (
            <div className="space-y-4">
              {/* Top Quick Steps */}
              <div className="p-3.5 rounded-lg border border-emerald-300 bg-emerald-50/70 space-y-2.5">
                <div className="font-bold text-emerald-950 text-sm flex items-center gap-2">
                  <BookOpen className="w-4 h-4 text-emerald-700" />
                  <span>VL01N Bot v8.17 Chalane Ka Sahi Tarika (Daily Workflow)</span>
                </div>
                <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-2 text-[11px]">
                  <div className="bg-white border border-emerald-200 rounded p-2.5 space-y-1">
                    <div className="font-bold text-slate-900">Step 1 · App Se Queue Bhejein</div>
                    <p className="text-slate-600">
                      Main screen par Pin bar me <strong>Send Q</strong> ya yahan <strong>Today+Pending → Send &amp; Copy Queue</strong> dabayein.
                    </p>
                  </div>
                  <div className="bg-white border border-emerald-200 rounded p-2.5 space-y-1">
                    <div className="font-bold text-slate-900">Step 2 · SAP VL01N Kholna</div>
                    <p className="text-slate-600">
                      SAP VL01N tab par <strong className="font-mono">Alt+Shift+B</strong> dabakar Bot panel kholein. Pehli baar 1-time Pick Buttons se fields sikha sakte hain.
                    </p>
                  </div>
                  <div className="bg-white border border-emerald-200 rounded p-2.5 space-y-1">
                    <div className="font-bold text-slate-900">Step 3 · Verify Mode (Optional)</div>
                    <p className="text-slate-600">
                      Check karna ho to <strong>Pause @ PGI: ON</strong> rakhein (Bot Vehicle Out ke baad PGI se pehle ruk jayega). Full auto ke liye <strong>OFF</strong> rakhein.
                    </p>
                  </div>
                  <div className="bg-white border border-emerald-200 rounded p-2.5 space-y-1">
                    <div className="font-bold text-slate-900">Step 4 · Auto-Run &amp; Capture</div>
                    <p className="text-slate-600">
                      <strong>▶ RUN AUTO</strong> dabayein. PGI ke baad OBD number app me auto-sync hota hai (emergency stop: <strong className="font-mono">Esc</strong>).
                    </p>
                  </div>
                </div>
              </div>

              {/* Cheat Sheet Decision Table */}
              <div className="border border-slate-300 rounded-lg overflow-hidden">
                <div className="bg-slate-900 text-white px-3.5 py-2 font-bold text-xs flex items-center justify-between">
                  <span>Kis Case Me Kya Setting Rakhein? (Daily Operational Cheat Sheet)</span>
                  <span className="text-[10px] font-normal text-slate-300">Default Best Practice Ready</span>
                </div>
                <div className="overflow-x-auto">
                  <table className="w-full text-[11px] border-collapse">
                    <thead>
                      <tr className="bg-slate-100 border-b border-slate-300 text-left text-slate-800">
                        <th className="px-3 py-2 border-r border-slate-200 w-44">Case / Situation</th>
                        <th className="px-3 py-2 border-r border-slate-200 w-52">Recommended Bot Setting</th>
                        <th className="px-3 py-2">Bot Kya Karega?</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-200 bg-white">
                      <tr>
                        <td className="px-3 py-2 border-r border-slate-200 font-bold text-slate-900">
                          Normal Daily Dispatch
                        </td>
                        <td className="px-3 py-2 border-r border-slate-200 font-mono-num text-emerald-800 font-semibold">
                          Force OBD (ATP) · Auto-Skip ON · Ignore Done ON
                        </td>
                        <td className="px-3 py-2 text-slate-700">
                          Demand ke mutabik extra lines delete, Batch Split + Picking complete, Vehicle Out fill aur PGI karke OBD save karega.
                        </td>
                      </tr>
                      <tr className="bg-amber-50/40">
                        <td className="px-3 py-2 border-r border-slate-200 font-bold text-amber-950">
                          Bot Sahi Kaam Kar Raha Hai Ya Nahi Check Karna Hai
                        </td>
                        <td className="px-3 py-2 border-r border-slate-200 font-mono-num text-amber-900 font-semibold">
                          Pause @ PGI: ON (Persistent Saved Default)
                        </td>
                        <td className="px-3 py-2 text-slate-700">
                          Bot SO, Extra Delete, Batch Split (9000..), Picking (Status C) aur Header Vehicle Out sab bhar kar <strong>Post Goods Issue se pehle ruk jayega</strong>. Aap screen check karke khud <strong className="font-mono">4. Post Goods Issue</strong> daba sakte hain. Jo ON/OFF set karenge woh refresh par bhi saved rahega.
                        </td>
                      </tr>
                      <tr>
                        <td className="px-3 py-2 border-r border-slate-200 font-bold text-slate-900">
                          Partial Qty (e.g. 300 → 50) ya Multi-Batch (104+96)
                        </td>
                        <td className="px-3 py-2 border-r border-slate-200 font-mono-num text-blue-800 font-semibold">
                          Automatic (6-Step SAP Flow)
                        </td>
                        <td className="px-3 py-2 text-slate-700">
                          Overview par (+) band rakh kar item select → Batch Split → 900001 edit &amp; extra batch (-) Delete → Back (F3) → Picking tab → (+) expand → leftover qty box (250) blank clear + Picked Qty 50 (Status C) → (+) close → Header → Veh Out → PGI.
                        </td>
                      </tr>
                      <tr>
                        <td className="px-3 py-2 border-r border-slate-200 font-bold text-slate-900">
                          Stock Kam / 0 Stock (e.g. 7/10 Available)
                        </td>
                        <td className="px-3 py-2 border-r border-slate-200 font-mono-num text-slate-800 font-semibold">
                          Force OBD (ATP) · Ya Skip Short / Strict
                        </td>
                        <td className="px-3 py-2 text-slate-700">
                          <strong>Force OBD (ATP):</strong> 7 ka OBD banakar 3 baaki Balance Ledger me save karega (stock aane par <strong>Load Balance</strong>). <strong>Skip Short:</strong> kam/0 wali line chhod dega. <strong>Strict:</strong> kam stock par turant pause.
                        </td>
                      </tr>
                      <tr>
                        <td className="px-3 py-2 border-r border-slate-200 font-bold text-slate-900">
                          Nestle DC 10 Party Orders
                        </td>
                        <td className="px-3 py-2 border-r border-slate-200 font-mono-num text-indigo-800 font-semibold">
                          Auto DC 10 Rule (Editable List)
                        </td>
                        <td className="px-3 py-2 text-slate-700">
                          Sirf <strong>FG500012, FG500001, FG500023, FG500039, FG500014N*</strong> ka 1-1 alag OBD banega; inke alawa party ke baaki sab SKUs ek hi Single Combined OBD me jayenge (manual 2/3/4 override bhi available).
                        </td>
                      </tr>
                      <tr>
                        <td className="px-3 py-2 border-r border-slate-200 font-bold text-slate-900">
                          SKU Variant / Cancelled OBD / Material Swap
                        </td>
                        <td className="px-3 py-2 border-r border-slate-200 font-mono-num text-amber-800 font-semibold">
                          Auto-Match + Demand "Re-OBD"
                        </td>
                        <td className="px-3 py-2 text-slate-700">
                          <span className="font-mono">FG500014</span> ↔ <span className="font-mono">FG500014N08</span> auto-match hota hai. Agar koi OBD SAP me cancel ya SKU badal diya jaye to Demand chip par <strong>Re-OBD</strong> dabakar fresh punch karein.
                        </td>
                      </tr>
                      <tr>
                        <td className="px-3 py-2 border-r border-slate-200 font-bold text-slate-900">
                          Kisi Ek Order Par SAP Error / Lock Aaye
                        </td>
                        <td className="px-3 py-2 border-r border-slate-200 font-mono-num text-rose-800 font-semibold">
                          Auto-Skip Err: ON
                        </td>
                        <td className="px-3 py-2 text-slate-700">
                          Truck queue rukta nahi — error wale SO ko <strong>Skipped Orders</strong> box me dal kar turant agla SO chalata hai; baad me 1-click <strong>Retry</strong> ya <strong>Retry All</strong> se sab dubara chalayein.
                        </td>
                      </tr>
                    </tbody>
                  </table>
                </div>
              </div>

              {/* Shortcuts & Tips */}
              <div className="grid grid-cols-1 md:grid-cols-2 gap-3 text-[11px]">
                <div className="p-3 rounded-lg border border-slate-200 bg-slate-50 space-y-1.5">
                  <div className="font-bold text-slate-900">Floor Hotkeys (Bina Mouse Control) &amp; HUD Resize</div>
                  <div><strong className="font-mono bg-white px-1.5 py-0.5 rounded border">Alt + Shift + B</strong> / <strong className="font-mono bg-white px-1.5 py-0.5 rounded border">Alt + Shift + P</strong> → Bot HUD Open / Close</div>
                  <div><strong className="font-mono bg-white px-1.5 py-0.5 rounded border">Alt + P</strong> → Start / Pause Toggle · <strong className="font-mono bg-white px-1.5 py-0.5 rounded border">Alt + N</strong> → Next / Skip · <strong className="font-mono bg-white px-1.5 py-0.5 rounded border">Alt + M</strong> → Mini-Pill</div>
                  <div><strong className="font-mono bg-white px-1.5 py-0.5 rounded border">Esc</strong> → Emergency Stop · Top Header <strong>Live Bot Strip</strong> se App se hi Stop &amp; Tally dekhein</div>
                </div>
                <div className="p-3 rounded-lg border border-blue-200 bg-blue-50/50 space-y-1.5">
                  <div className="font-bold text-blue-950">Truck Tally Check &amp; Print Presets</div>
                  <p className="text-slate-700">
                    Har truck par <strong>Ordered vs Punched CS Tally Check</strong> apne aap hota hai (<strong>✓ Tally OK</strong> vs <strong>⚠ Short: -Y CS</strong>). Bill Print Bot v3.4 me <strong>60+ Bill Batch Back &amp; Full Deselect Fix</strong>, <strong>Auto-Go &amp; Go Auto-Print dono Default OFF (+ auto-migration)</strong>, <strong>🚛 Veh Check Guard</strong>, <strong>Strict Print Verification (Zero Silent Skips)</strong>, <strong>Fast Multi Mode &amp; &quot;🚀 Multi&quot; Preset</strong>, <strong>Double-Print Guard</strong>, <strong>Sequence Lock</strong>, aur <strong>Created-By Filter Guard</strong> milta hai!
                  </p>
                </div>
              </div>
            </div>
          ) : activeBotTab === 'billing' ? (
            <div className="space-y-4">
              {/* Billing 4-Step Flow Strip */}
              <div className="grid grid-cols-1 sm:grid-cols-4 gap-2">
                {[
                  { n: '1', title: 'Go → Scan New Bills', sub: 'Queues all > last printed' },
                  { n: '2', title: 'Tick 1 Bill → Display', sub: '1-by-1 proven single path' },
                  { n: '3', title: 'Preview → Iframe Print', sub: 'Auto-prints & saves last bill' },
                  { n: '4', title: 'Next Bill → Deselect', sub: 'Loops all, unchecks at end' },
                ].map((s, idx) => (
                  <div
                    key={s.n}
                    className="relative flex items-center gap-2 px-3 py-2 rounded-lg border border-teal-200 bg-teal-50/60"
                  >
                    <span className="w-5 h-5 rounded-full bg-teal-700 text-white text-[11px] font-bold flex items-center justify-center shrink-0">
                      {s.n}
                    </span>
                    <div className="min-w-0">
                      <div className="font-bold text-slate-900 truncate">{s.title}</div>
                      <div className="text-[10.5px] text-slate-600 truncate">{s.sub}</div>
                    </div>
                    {idx < 3 && (
                      <ArrowRight className="hidden sm:block w-3.5 h-3.5 text-teal-500 shrink-0 ml-auto" />
                    )}
                  </div>
                ))}
              </div>

              {/* Billing Download + Shortcut / Memory Cards */}
              <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
                <div className="p-3.5 rounded-lg border border-teal-200 bg-teal-50/50 space-y-2.5">
                  <div className="flex items-center justify-between gap-2">
                    <div className="font-bold text-teal-950">Step 1 · Billing Print Extension</div>
                    <span className="text-[10px] font-semibold px-1.5 py-0.5 rounded bg-white border border-teal-200 text-teal-800">
                      Edge + Chrome · Alt+Shift+P
                    </span>
                  </div>
                  <p className="text-[11px] text-slate-700 leading-relaxed">
                    Alag ZIP folder me extract karein → <strong className="font-mono">edge://extensions</strong> (ya{' '}
                    <strong className="font-mono">chrome://extensions</strong>) → <strong>Developer mode ON</strong> →{' '}
                    <strong>Load unpacked</strong>. Manage Billing Documents wale alag tab me{' '}
                    <strong className="font-mono">Alt+Shift+P</strong> dabakar panel kholein.
                  </p>
                  <div className="flex flex-wrap gap-2">
                    <button
                      type="button"
                      onClick={() => void handleDownloadBillExtension()}
                      disabled={billDownloading}
                      className="flex-1 inline-flex items-center justify-center gap-1.5 px-3 py-2 text-xs font-bold text-white bg-teal-700 hover:bg-teal-800 disabled:opacity-60 rounded-md transition-colors"
                    >
                      <Download className="w-3.5 h-3.5" />
                      {billDownloading
                        ? 'Preparing Billing Print ZIP...'
                        : 'Download Bill Print Bot v3.4 (.zip)'}
                    </button>
                    {onApplyPrintedBills && (
                      <button
                        type="button"
                        onClick={handleSyncCachedPrintedBills}
                        className="inline-flex items-center justify-center gap-1 px-2.5 py-2 text-xs font-bold text-teal-900 bg-white hover:bg-teal-100 border border-teal-300 rounded-md transition-colors"
                        title="Bill Print Bot se aaye printed bills ko turant Demand Archive me sync karein"
                      >
                        <CheckCircle2 className="w-3.5 h-3.5 text-teal-700" />
                        Sync Printed Bills
                      </button>
                    )}
                  </div>
                  <div className="text-[10.5px] text-teal-950 bg-white/80 border border-teal-200 rounded px-2.5 py-1.5">
                    <strong>New v3.4 Upgrades:</strong> <strong>60+ Bill Back &amp; Deselect Fix</strong> (bade batch print ke baad filters safe rakhte hue seedha list par Back + &quot;More&quot; / Header Select-All se sabhi rows Deselect) · <strong>🚛 Veh Check: ON</strong> · <strong>Auto-Go &amp; Go Auto-Print Default OFF</strong> · <strong>Strict %PDF- Verification</strong>!
                  </div>
                  <div className="rounded border border-teal-200 bg-white/90 px-2.5 py-2 space-y-1.5">
                    <div className="flex items-center justify-between gap-2 text-[10.5px] font-bold text-slate-700">
                      <span>Rollback Archive (Saved Versions)</span>
                      <span className="text-[9.5px] font-semibold text-slate-500">1-click ZIP</span>
                    </div>
                    <div className="grid grid-cols-1 sm:grid-cols-2 gap-1.5">
                      {BILL_PRINT_BOT_VERSIONS.map((v) => (
                        <button
                          key={v.id}
                          type="button"
                          disabled={billDownloading}
                          onClick={() => void handleDownloadBillExtension(v.id)}
                          className="flex items-center justify-between gap-2 px-2.5 py-1.5 rounded border border-teal-200 bg-teal-50/40 hover:bg-teal-50 text-left disabled:opacity-60 transition-colors"
                        >
                          <div className="min-w-0">
                            <div className="flex items-center gap-1.5 text-[11px] font-bold text-slate-900">
                              <span>Bill Print {v.label}</span>
                              <span className="text-[9px] font-semibold px-1 py-0.5 rounded bg-teal-100 text-teal-800">{v.tag}</span>
                            </div>
                            <div className="text-[9.5px] text-slate-600 truncate">{v.note}</div>
                          </div>
                          <Download className="w-3.5 h-3.5 text-teal-700 shrink-0" />
                        </button>
                      ))}
                    </div>
                    <div className="text-[9.5px] text-slate-500">
                      Ab se har naye update par purana version yahan automatic rollback ke liye save hoga.
                    </div>
                  </div>
                  {billDownloadMsg && (
                    <div className="text-[11px] font-medium text-teal-900 bg-white border border-teal-200 rounded px-2.5 py-1.5">
                      {billDownloadMsg}
                    </div>
                  )}
                </div>

                <div className="p-3.5 rounded-lg border border-slate-200 bg-slate-50 space-y-2.5">
                  <div className="font-bold text-slate-900">Step 2 · Last Printed Memory &amp; Floor Hotkeys</div>
                  <div className="space-y-1.5 text-[11px] text-slate-700">
                    <div className="flex items-start gap-2">
                      <span className="font-mono font-bold px-1.5 py-0.5 rounded bg-white border border-slate-300 text-slate-900 shrink-0">
                        Alt+Shift+P
                      </span>
                      <span>Billing Print HUD kholein/band karein (Last Printed Bill memory + Set/Reset HUD me hai).</span>
                    </div>
                    <div className="flex items-start gap-2">
                      <span className="font-mono font-bold px-1.5 py-0.5 rounded bg-white border border-slate-300 text-slate-900 shrink-0">
                        Alt+P / N / M
                      </span>
                      <span><strong>Alt+P:</strong> Start/Pause · <strong>Alt+N:</strong> Mark &amp; Next · <strong>Alt+M:</strong> Mini-Pill · <strong>Esc:</strong> Emergency Stop.</span>
                    </div>
                    <div className="flex items-start gap-2">
                      <span className="font-mono font-bold px-1.5 py-0.5 rounded bg-white border border-slate-300 text-slate-900 shrink-0">
                        Alt+Shift+N
                      </span>
                      <span>Current bill ko Printed mark karke PDF tab band kare &amp; Display tab me agla Preview khole.</span>
                    </div>
                  </div>
                  <div className="text-[10.5px] text-slate-600 bg-white border border-slate-200 rounded px-2.5 py-1.5">
                    Agar kisi custom Fiori theme me button na mile to HUD ke neeche{' '}
                    <strong>Pick Go / Pick Display / Pick Preview</strong> se 1-click button sikha sakte hain.
                  </div>
                </div>
              </div>

              {/* Zero-Click Kiosk Printing Info Card */}
              <div className="p-3.5 rounded-lg border border-emerald-300 bg-emerald-50/70 space-y-2.5">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <div className="font-bold text-emerald-950 flex items-center gap-1.5">
                    <Terminal className="w-4 h-4 text-emerald-700" />
                    <span>100% AUTO ENTER / ZERO-CLICK PRINT (1-Click Launcher)</span>
                  </div>
                  <button
                    type="button"
                    onClick={() => void handleCopyKioskFlag()}
                    className="inline-flex items-center gap-1 px-2 py-1 text-[10.5px] font-mono font-bold bg-white border border-emerald-300 text-emerald-900 hover:bg-emerald-100 rounded"
                  >
                    {copiedKioskFlag ? <Check className="w-3 h-3 text-emerald-600" /> : <Copy className="w-3 h-3" />}
                    {copiedKioskFlag ? 'Copied flag!' : 'Copy --kiosk-printing'}
                  </button>
                </div>
                <p className="text-[11px] text-emerald-950 leading-relaxed">
                  Chrome/Edge extension Print dialog ke blue button par khud click nahi kar sakta —{' '}
                  <strong>lekin neeche wala 1-Click launcher chalane se Print dialog aayega hi nahi!</strong>{' '}
                  Sabhi bills seedha aapke Default Printer par bina ek bhi Enter dabaye loop me print honge.
                </p>
                <div className="flex flex-wrap items-center gap-2">
                  <button
                    type="button"
                    onClick={() => {
                      const f = downloadPermanentShortcutBat();
                      setBillDownloadMsg(
                        `Downloaded ${f} — Sirf 1 baar chalayein: Desktop par permanent "Chrome (SAP Auto-Print)" / "Edge (SAP Auto-Print)" shortcut ban jayega, roz .bat nahi chalani padegi!`
                      );
                    }}
                    className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-bold text-white bg-teal-800 hover:bg-teal-900 rounded-md shadow-sm"
                  >
                    <Download className="w-3.5 h-3.5" />
                    1-Time Permanent Desktop Shortcut (.bat)
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      const f = downloadChromeAutoPrintBat();
                      setBillDownloadMsg(`Downloaded ${f} — Double-click karein: Chrome automatically --kiosk-printing mode me aapke tabs ke saath khul jayega!`);
                    }}
                    className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-bold text-white bg-emerald-700 hover:bg-emerald-800 rounded-md shadow-sm"
                  >
                    <Download className="w-3.5 h-3.5" />
                    Quick Chrome Restart (.bat)
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      const f = downloadEdgeAutoPrintBat();
                      setBillDownloadMsg(`Downloaded ${f} — Double-click karein: Edge automatically --kiosk-printing mode me aapke tabs ke saath khul jayega!`);
                    }}
                    className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-bold text-emerald-950 bg-white hover:bg-emerald-100 border border-emerald-400 rounded-md"
                  >
                    <Download className="w-3.5 h-3.5" />
                    Quick Edge Restart (.bat)
                  </button>
                </div>
                <div className="grid grid-cols-1 sm:grid-cols-3 gap-2 text-[10.5px]">
                  <div className="bg-white border border-emerald-200 rounded p-2">
                    <div className="font-bold text-slate-900">1. Default Printer Set</div>
                    <p className="text-slate-600 mt-0.5">
                      Windows Settings → Printers me apna printer (e.g. Canon) Default set karein.
                    </p>
                  </div>
                  <div className="bg-white border border-emerald-200 rounded p-2">
                    <div className="font-bold text-slate-900">2. Ek Baar Shortcut Banayein</div>
                    <p className="text-slate-600 mt-0.5">
                      <strong>MAKE_PERMANENT_AUTO_PRINT_SHORTCUT.bat</strong> sirf 1 baar chalayein (ya Desktop shortcut Target me <span className="font-mono">--kiosk-printing</span> jodein) — roz .bat nahi chalani padegi!
                    </p>
                  </div>
                  <div className="bg-white border border-emerald-200 rounded p-2">
                    <div className="font-bold text-slate-900">3. Auto 4s / 6s + Start</div>
                    <p className="text-slate-600 mt-0.5">
                      Bot me <strong>Auto 4s / 6s</strong> chunein → Start! Bina Enter dabaye sab print &amp; deselect!
                    </p>
                  </div>
                </div>
              </div>
            </div>
          ) : activeBotTab === 'delivery_print' ? (
            <div className="space-y-4">
              {/* Delivery Note 4-Step Flow Strip */}
              <div className="grid grid-cols-1 sm:grid-cols-4 gap-2">
                {[
                  { n: '1', title: 'Go + Scan Output Items', sub: 'Finds new Completed PNL*' },
                  { n: '2', title: 'Document → Display', sub: 'Skips Log column strictly' },
                  { n: '3', title: 'No Save-As / Auto-Open', sub: 'Landscape A4 silent print' },
                  { n: '4', title: 'Next Delivery Loop', sub: 'Saves history & skips done' },
                ].map((s, idx) => (
                  <div
                    key={s.n}
                    className="relative flex items-center gap-2 px-3 py-2 rounded-lg border border-orange-200 bg-orange-50/70"
                  >
                    <span className="w-5 h-5 rounded-full bg-orange-700 text-white text-[11px] font-bold flex items-center justify-center shrink-0">
                      {s.n}
                    </span>
                    <div className="min-w-0">
                      <div className="font-bold text-slate-900 truncate">{s.title}</div>
                      <div className="text-[10.5px] text-slate-600 truncate">{s.sub}</div>
                    </div>
                    {idx < 3 && (
                      <ArrowRight className="hidden sm:block w-3.5 h-3.5 text-orange-500 shrink-0 ml-auto" />
                    )}
                  </div>
                ))}
              </div>

              <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
                <div className="p-3.5 rounded-lg border border-orange-200 bg-orange-50/50 space-y-2.5">
                  <div className="flex items-center justify-between gap-2">
                    <div className="font-bold text-orange-950">Step 1 · Delivery Note Print Extension</div>
                    <span className="text-[10px] font-semibold px-1.5 py-0.5 rounded bg-white border border-orange-200 text-orange-800">
                      Edge + Chrome · Alt+Shift+D
                    </span>
                  </div>
                  <p className="text-[11px] text-slate-700 leading-relaxed">
                    Alag ZIP folder me extract karein → <strong className="font-mono">edge://extensions</strong> (ya{' '}
                    <strong className="font-mono">chrome://extensions</strong>) → <strong>Developer mode ON</strong> →{' '}
                    <strong>Load unpacked</strong>. SAP <strong>Manage Output Items for Deliveries</strong> tab me{' '}
                    <strong className="font-mono">Alt+Shift+D</strong> dabakar bot panel kholein.
                  </p>
                  <button
                    type="button"
                    onClick={() => void handleDownloadDeliveryPrintExtension()}
                    disabled={obdPrintDownloading}
                    className="w-full inline-flex items-center justify-center gap-1.5 px-3 py-2 text-xs font-bold text-white bg-orange-700 hover:bg-orange-800 disabled:opacity-60 rounded-md transition-colors"
                  >
                    <Download className="w-3.5 h-3.5" />
                    {obdPrintDownloading
                      ? 'Preparing Delivery Note Print ZIP...'
                      : 'Download Delivery Note Print Bot v1.7 (.zip)'}
                  </button>
                  <div className="text-[10.5px] text-orange-950 bg-white/90 border border-orange-200 rounded px-2.5 py-1.5 space-y-1">
                    <div>
                      <strong>New v1.7 Fix (10+ OBD Complete Scan):</strong> Ab <strong>Go+Scan</strong>, <strong>Auto-Print</strong> aur <strong>Multi Loop</strong> apne aap SAP <strong>"More"</strong> button expand karke aur poori table scroll karke sabhi OBDs scan karte hain (aur off-screen row ko scroll karke dhoondh kar print karte hain) — 10 se zyada OBD hone par shuru ke OBD kabhi skip nahi honge!
                    </div>
                    <div>
                      <strong>🎯 v1.6 Speed Presets &amp; Upgrades (Preserved):</strong>{' '}
                      <strong>🚀 1s · ⚡ 1.5s · ✅ 4.5s · 📄 2× · 🖨 Dlg</strong> presets, isolated 25s iframe spool cleanup, 3× retry, fast <strong>Multi Loop (5s–60s)</strong>, <strong>↔ Landscape / ↕ Portrait Toggle</strong>, aur <strong>Descending Delivery No List</strong>!
                    </div>
                  </div>
                  <div className="rounded border border-orange-200 bg-white/90 px-2.5 py-2 space-y-1.5">
                    <div className="flex items-center justify-between gap-2 text-[10.5px] font-bold text-slate-700">
                      <span>Rollback Archive (Purane Versions — kabhi bhi wapas jayein)</span>
                      <span className="text-[9.5px] font-semibold text-slate-500">1-click ZIP</span>
                    </div>
                    <div className="grid grid-cols-1 sm:grid-cols-2 gap-1.5">
                      {DELIVERY_PRINT_BOT_VERSIONS.filter((v) => v.id !== '1.7').map((v) => (
                        <button
                          key={v.id}
                          type="button"
                          disabled={obdPrintDownloading}
                          onClick={() => void handleDownloadDeliveryPrintExtension(v.id)}
                          className="flex items-center justify-between gap-2 px-2.5 py-1.5 rounded border border-orange-200 bg-orange-50/50 hover:bg-orange-50 text-left disabled:opacity-60 transition-colors"
                        >
                          <div className="min-w-0">
                            <div className="flex items-center gap-1.5 text-[11px] font-bold text-slate-900">
                              <span>Delivery Print {v.label}</span>
                              <span className="text-[9px] font-semibold px-1 py-0.5 rounded bg-orange-100 text-orange-900">{v.tag}</span>
                            </div>
                            <div className="text-[9.5px] text-slate-600 truncate">{v.note}</div>
                          </div>
                          <Download className="w-3.5 h-3.5 text-orange-700 shrink-0" />
                        </button>
                      ))}
                    </div>
                  </div>
                  {obdPrintDownloadMsg && (
                    <div className="text-[11px] font-medium text-orange-900 bg-white border border-orange-200 rounded px-2.5 py-1.5">
                      {obdPrintDownloadMsg}
                    </div>
                  )}
                </div>

                <div className="p-3.5 rounded-lg border border-slate-200 bg-slate-50 space-y-2.5">
                  <div className="font-bold text-slate-900">Step 2 · Powercut / Printer Recovery &amp; Hotkeys</div>
                  <div className="space-y-1.5 text-[11px] text-slate-700">
                    <div className="p-2 rounded bg-amber-50 border border-amber-200 text-amber-950">
                      <strong>Zaroori (1-Time):</strong> Bot me <strong>↔ Landscape / ↕ Portrait</strong> toggle diya gaya hai — Windows / Edge printer settings me apna printer (e.g. <strong>Canon iR2224 UFR II</strong>) par wahi matching layout select rakhein.
                    </div>
                    <div className="flex items-start gap-2">
                      <span className="font-mono font-bold px-1.5 py-0.5 rounded bg-white border border-slate-300 text-slate-900 shrink-0">
                        Alt+Shift+D
                      </span>
                      <span>Delivery Note Print Bot panel kholein / band karein.</span>
                    </div>
                    <div className="flex items-start gap-2">
                      <span className="font-mono font-bold px-1.5 py-0.5 rounded bg-white border border-slate-300 text-slate-900 shrink-0">
                        Alt+P / N / M
                      </span>
                      <span><strong>Alt+P:</strong> Start/Stop · <strong>Alt+N:</strong> Confirm Printed &amp; Next · <strong>Alt+M:</strong> Mini-Pill · <strong>Esc:</strong> Stop.</span>
                    </div>
                    <div className="text-[10.5px] text-slate-600 bg-white border border-slate-200 rounded px-2.5 py-1.5">
                      <strong>Powercut / Paper / Network Safe:</strong> Light cut ya error par restart ke baad bot blindly reprint nahi karta — 2-button recovery (<strong>✓ Print Nikal Gaya</strong> vs <strong>🔁 Nahi Nikla</strong>) + sticky SAP header <strong>Document → Display</strong> (Log nahi) + Printed <strong>PNL*</strong> anti-double lock!
                    </div>
                  </div>
                </div>
              </div>

              {/* Zero-Click Kiosk Launcher reuse */}
              <div className="p-3.5 rounded-lg border border-emerald-300 bg-emerald-50/70 space-y-2">
                <div className="font-bold text-emerald-950 flex items-center gap-1.5">
                  <Terminal className="w-4 h-4 text-emerald-700" />
                  <span>Zero-Click Silent Printing Launcher (Same Shortcut as Billing Bot)</span>
                </div>
                <p className="text-[11px] text-emerald-950">
                  Agar aap pehle se <strong>Edge (SAP Auto-Print)</strong> / <strong>Chrome (SAP Auto-Print)</strong> shortcut use kar rahe hain, to Delivery Note Print Bot bhi bina Print popup dabaye seedha Default Printer par print karega.
                </p>
                <div className="flex flex-wrap gap-2">
                  <button
                    type="button"
                    onClick={() => {
                      const f = downloadPermanentShortcutBat();
                      setObdPrintDownloadMsg(`Downloaded ${f} — 1 baar chala kar permanent Auto-Print shortcut banayein.`);
                    }}
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-bold text-white bg-teal-800 hover:bg-teal-900 rounded-md"
                  >
                    <Download className="w-3.5 h-3.5" />
                    Permanent Shortcut (.bat)
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      const f = downloadEdgeAutoPrintBat();
                      setObdPrintDownloadMsg(`Downloaded ${f} — Edge Auto-Print mode restart.`);
                    }}
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-bold text-emerald-950 bg-white hover:bg-emerald-100 border border-emerald-400 rounded-md"
                  >
                    <Download className="w-3.5 h-3.5" />
                    Quick Edge Restart (.bat)
                  </button>
                </div>
              </div>
            </div>
          ) : activeBotTab === 'sap_sync' ? (
            <div className="space-y-4">
              {isAndroidRuntime && (
                <div className="p-4 rounded-xl border border-sky-300 bg-sky-50/80 space-y-2.5">
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <div className="font-bold text-slate-900 text-sm flex items-center gap-2">
                      <Cloud className="w-4 h-4 text-sky-700" />
                      Android Phone SAP Sync Mode
                    </div>
                    <span
                      className={`px-2 py-0.5 text-[10px] font-bold rounded border ${
                        cloudConnected
                          ? 'bg-emerald-100 text-emerald-900 border-emerald-300'
                          : 'bg-amber-100 text-amber-950 border-amber-300'
                      }`}
                    >
                      {cloudConnected ? 'PC Cloud Connected' : 'Use Phone Sync / Cloud'}
                    </span>
                  </div>
                  <p className="text-[11.5px] text-slate-700 leading-relaxed">
                    Edge/Chrome Extension (.zip) aur <b>D:\SAP_Sync</b> sirf Windows/Mac Desktop browser par chalte hain. Android phone par SAP data laane ke liye neeche ke direct options use karein:
                  </p>
                  <div className="flex flex-wrap items-center gap-2">
                    {onPullCloudNow && (
                      <button
                        type="button"
                        disabled={syncBusy}
                        onClick={onPullCloudNow}
                        className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-bold text-white bg-blue-700 hover:bg-blue-800 rounded-md disabled:opacity-50"
                      >
                        <Download className="w-3.5 h-3.5" />
                        {syncBusy ? 'Pulling...' : 'Pull SAP from PC Cloud'}
                      </button>
                    )}
                    {onOpenMultiSapDrop && (
                      <button
                        type="button"
                        onClick={onOpenMultiSapDrop}
                        className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-bold text-white bg-emerald-700 hover:bg-emerald-800 rounded-md"
                      >
                        <FileSpreadsheet className="w-3.5 h-3.5" />
                        Pick SAP Excel Files (Phone)
                      </button>
                    )}
                    {onOpenAndroidSyncCenter && (
                      <button
                        type="button"
                        onClick={onOpenAndroidSyncCenter}
                        className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-bold text-slate-800 bg-white hover:bg-slate-100 border border-slate-300 rounded-md"
                      >
                        <FolderOpen className="w-3.5 h-3.5 text-sky-700" />
                        Android Sync Center
                      </button>
                    )}
                  </div>
                </div>
              )}

              {/* SAP Auto-Sync 4-Step Flow Strip */}
              <div className="grid grid-cols-1 sm:grid-cols-4 gap-2">
                {[
                  { n: '1', title: 'Stock Multi-Mat Tab', sub: 'Smart Go 13s → stock.xlsx' },
                  { n: '2', title: 'Pending Order Tab', sub: 'Smart Go 13s → va05.xlsx' },
                  { n: '3', title: 'Export / Overflow Menu', sub: 'Direct + Export As + More...' },
                  { n: '4', title: 'Direct Live + D:\\SAP_Sync', sub: 'Iframe-safe sync + Overwrite' },
                ].map((s, idx) => (
                  <div
                    key={s.n}
                    className="relative flex items-center gap-2 px-3 py-2 rounded-lg border border-sky-200 bg-sky-50/60"
                  >
                    <span className="w-5 h-5 rounded-full bg-sky-700 text-white text-[11px] font-bold flex items-center justify-center shrink-0">
                      {s.n}
                    </span>
                    <div className="min-w-0">
                      <div className="font-bold text-slate-900 truncate">{s.title}</div>
                      <div className="text-[10.5px] text-slate-600 truncate">{s.sub}</div>
                    </div>
                    {idx < 3 && (
                      <ArrowRight className="hidden sm:block w-3.5 h-3.5 text-sky-500 shrink-0 ml-auto" />
                    )}
                  </div>
                ))}
              </div>

              {/* SAP Auto-Sync Download + Workflow Cards */}
              <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
                <div className="p-3.5 rounded-lg border border-sky-200 bg-sky-50/50 space-y-2.5">
                  <div className="flex items-center justify-between gap-2">
                    <div className="font-bold text-sky-950">Step 1 · SAP Auto-Sync Extension v1.4</div>
                    <span className="text-[10px] font-semibold px-1.5 py-0.5 rounded bg-white border border-sky-200 text-sky-800">
                      Edge + Chrome · Alt+Shift+Y
                    </span>
                  </div>
                  <p className="text-[11px] text-slate-700 leading-relaxed">
                    Alag ZIP folder me extract karein → <strong className="font-mono">edge://extensions</strong> (ya{' '}
                    <strong className="font-mono">chrome://extensions</strong>) → <strong>Developer mode ON</strong> →{' '}
                    <strong>Load unpacked</strong>. SAP tabs par{' '}
                    <strong className="font-mono">Alt+Shift+Y</strong> dabakar Sync Bot kholein.
                  </p>
                  <button
                    type="button"
                    onClick={() => void handleDownloadSapSyncExtension()}
                    disabled={syncDownloading}
                    className="w-full inline-flex items-center justify-center gap-1.5 px-3 py-2 text-xs font-bold text-white bg-sky-700 hover:bg-sky-800 disabled:opacity-60 rounded-md transition-colors"
                  >
                    <Download className="w-3.5 h-3.5" />
                    {syncDownloading
                      ? 'Preparing SAP Auto-Sync ZIP...'
                      : 'Download SAP Auto-Sync Bot v1.4 (.zip)'}
                  </button>
                  <div className="text-[10.5px] text-sky-950 bg-white/80 border border-sky-200 rounded px-2.5 py-1.5">
                    <strong>Smart Dual-Tab Sequence:</strong> Jab SAP page par Go button alive ho to Bot bina page reload kiye (unsaved Plant/Filter safe rakhkar) seedha <strong>Go + 13s wait</strong>, Table scrape/live sync aur <strong className="font-mono">stock.xlsx / va05.xlsx</strong> overwrite karta hai!
                  </div>
                  <div className="rounded border border-sky-200 bg-white/90 px-2.5 py-2 space-y-1.5">
                    <div className="flex items-center justify-between gap-2 text-[10.5px] font-bold text-slate-700">
                      <span>Rollback Archive (Saved Versions)</span>
                      <span className="text-[9.5px] font-semibold text-slate-500">1-click ZIP</span>
                    </div>
                    <div className="grid grid-cols-1 sm:grid-cols-2 gap-1.5">
                      {SAP_SYNC_BOT_VERSIONS.map((v) => (
                        <button
                          key={v.id}
                          type="button"
                          disabled={syncDownloading}
                          onClick={() => void handleDownloadSapSyncExtension(v.id)}
                          className="flex items-center justify-between gap-2 px-2.5 py-1.5 rounded border border-sky-200 bg-sky-50/40 hover:bg-sky-50 text-left disabled:opacity-60 transition-colors"
                        >
                          <div className="min-w-0">
                            <div className="flex items-center gap-1.5 text-[11px] font-bold text-slate-900">
                              <span>SAP Sync {v.label}</span>
                              <span className="text-[9px] font-semibold px-1 py-0.5 rounded bg-sky-100 text-sky-800">{v.tag}</span>
                            </div>
                            <div className="text-[9.5px] text-slate-600 truncate">{v.note}</div>
                          </div>
                          <Download className="w-3.5 h-3.5 text-sky-700 shrink-0" />
                        </button>
                      ))}
                    </div>
                    <div className="text-[9.5px] text-slate-500">
                      Ab se har naye update par purana version yahan automatic rollback ke liye save hoga.
                    </div>
                  </div>
                  {syncDownloadMsg && (
                    <div className="text-[11px] font-medium text-sky-900 bg-white border border-sky-200 rounded px-2.5 py-1.5">
                      {syncDownloadMsg}
                    </div>
                  )}
                </div>

                <div className="p-3.5 rounded-lg border border-slate-200 bg-slate-50 space-y-2.5">
                  <div className="font-bold text-slate-900">Step 2 · Pending + Stock Tab Pinning &amp; D:\SAP_Sync</div>
                  <div className="space-y-1.5 text-[11px] text-slate-700">
                    <div className="flex items-start gap-2">
                      <span className="font-mono font-bold px-1.5 py-0.5 rounded bg-white border border-slate-300 text-slate-900 shrink-0">
                        Tab 1 (VA05)
                      </span>
                      <span>
                        Pending Order tab par <strong>Pin VA05</strong> + <strong>Go</strong> + <strong>Exp v</strong> (Excel arrow) sikhayein; file name <strong className="font-mono">va05</strong> rakhein.
                      </span>
                    </div>
                    <div className="flex items-start gap-2">
                      <span className="font-mono font-bold px-1.5 py-0.5 rounded bg-white border border-slate-300 text-slate-900 shrink-0">
                        Tab 2 (Stock)
                      </span>
                      <span>
                        Stock Multiple Material tab par <strong>Pin Stock</strong> + <strong>Go</strong> + <strong>Exp</strong> (Excel icon) sikhayein; file name <strong className="font-mono">stock</strong> rakhein.
                      </span>
                    </div>
                    <div className="flex items-start gap-2">
                      <span className="font-mono font-bold px-1.5 py-0.5 rounded bg-white border border-slate-300 text-slate-900 shrink-0">
                        13s + 1 Hr
                      </span>
                      <span>
                        <strong>Wait Go: 13s</strong> aur <strong>1 Hr (60m)</strong> chunein → <strong>Run Auto Cycle Now (Stock + VA05)</strong> se test karein.
                      </span>
                    </div>
                  </div>
                  <div className="text-[10.5px] text-amber-950 bg-amber-50 border border-amber-200 rounded px-2.5 py-1.5 leading-relaxed">
                    <strong>D:\SAP_Sync Setup:</strong> Chrome/Edge Settings → Downloads me <strong>Location = <span className="font-mono">D:\</span></strong> (Bot Folder: <span className="font-mono">SAP_Sync</span>) <strong>YA</strong> <strong>Location = <span className="font-mono">D:\SAP_Sync</span></strong> (Folder blank) + <strong>"Ask where to save"</strong> <strong>OFF</strong> rakhein.
                  </div>
                </div>
              </div>
            </div>
          ) : activeBotTab === 'vl02n' ? (
            <div className="space-y-4">
              {/* 4-Step Flow Strip */}
              <div className="grid grid-cols-1 sm:grid-cols-4 gap-2">
                {[
                  { n: '1', title: 'Select / Paste OBDs', sub: 'Archive se pick ya raw paste' },
                  { n: '2', title: 'Swap Veh & Fields', sub: 'Vehicle Out + Driver Mobile' },
                  { n: '3', title: 'Header → Custom Tab', sub: 'Har field readback verify' },
                  { n: '4', title: 'Auto Save / PGI Loop', sub: 'Next OBD automatic loop' },
                ].map((s, idx) => (
                  <div
                    key={s.n}
                    className="relative flex items-center gap-2 px-3 py-2 rounded-lg border border-violet-200 bg-violet-50/70"
                  >
                    <span className="w-5 h-5 rounded-full bg-violet-700 text-white text-[11px] font-bold flex items-center justify-center shrink-0">
                      {s.n}
                    </span>
                    <div className="min-w-0">
                      <div className="font-bold text-slate-900 truncate">{s.title}</div>
                      <div className="text-[10.5px] text-slate-600 truncate">{s.sub}</div>
                    </div>
                    {idx < 3 && (
                      <ArrowRight className="hidden sm:block w-3.5 h-3.5 text-violet-500 shrink-0 ml-auto" />
                    )}
                  </div>
                ))}
              </div>

              {/* Download & Hotkeys */}
              <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
                <div className="p-3.5 rounded-lg border border-violet-200 bg-violet-50/50 space-y-2.5">
                  <div className="flex items-center justify-between gap-2">
                    <div className="font-bold text-violet-950">Step 1 · VL02N Bulk Edit Extension</div>
                    <span className="text-[10px] font-semibold px-1.5 py-0.5 rounded bg-white border border-violet-200 text-violet-800">
                      Edge + Chrome · Alt+Shift+V
                    </span>
                  </div>
                  <p className="text-[11px] text-slate-700 leading-relaxed">
                    Alag standalone bot (VL01N v8.17 bilkul untouched rahega!). Unzip →{' '}
                    <strong className="font-mono">edge://extensions</strong> /{' '}
                    <strong className="font-mono">chrome://extensions</strong> → <strong>Load unpacked</strong>. SAP VL02N (Change Outbound Delivery) tab me <strong className="font-mono">Alt+Shift+V</strong> dabayein.
                  </p>
                  <button
                    type="button"
                    onClick={() => void handleDownloadVl02nExtension()}
                    disabled={vl02nDownloading}
                    className="w-full inline-flex items-center justify-center gap-1.5 px-3 py-2 text-xs font-bold text-white bg-violet-700 hover:bg-violet-800 disabled:opacity-60 rounded-md transition-colors"
                  >
                    <Download className="w-3.5 h-3.5" />
                    {vl02nDownloading
                      ? 'Preparing VL02N Bot ZIP...'
                      : 'Download VL02N Bulk Edit & Vehicle Swap Bot v1.0 (.zip)'}
                  </button>
                  <div className="rounded border border-violet-200 bg-white/90 px-2.5 py-2 space-y-1.5">
                    <div className="flex items-center justify-between gap-2 text-[10.5px] font-bold text-slate-700">
                      <span>Rollback Archive (Saved Versions)</span>
                      <span className="text-[9.5px] font-semibold text-slate-500">1-click ZIP</span>
                    </div>
                    <div className="grid grid-cols-1 sm:grid-cols-2 gap-1.5">
                      {VL02N_BOT_VERSIONS.map((v) => (
                        <button
                          key={v.id}
                          type="button"
                          disabled={vl02nDownloading}
                          onClick={() => void handleDownloadVl02nExtension(v.id)}
                          className="flex items-center justify-between gap-2 px-2.5 py-1.5 rounded border border-violet-200 bg-violet-50/40 hover:bg-violet-50 text-left disabled:opacity-60 transition-colors"
                        >
                          <div className="min-w-0">
                            <div className="flex items-center gap-1.5 text-[11px] font-bold text-slate-900">
                              <span>VL02N {v.label}</span>
                              <span className="text-[9px] font-semibold px-1 py-0.5 rounded bg-violet-100 text-violet-800">{v.tag}</span>
                            </div>
                            <div className="text-[9.5px] text-slate-600 truncate">{v.note}</div>
                          </div>
                          <Download className="w-3.5 h-3.5 text-violet-700 shrink-0" />
                        </button>
                      ))}
                    </div>
                    <div className="text-[9.5px] text-slate-500">
                      Ab se har naye update par purana version yahan automatic rollback ke liye save hoga.
                    </div>
                  </div>
                  {vl02nDownloadMsg && (
                    <div className="text-[11px] font-medium text-violet-900 bg-white border border-violet-200 rounded px-2.5 py-1.5">
                      {vl02nDownloadMsg}
                    </div>
                  )}
                </div>

                {/* Vehicle Swap & Action Settings */}
                <div className="p-3.5 rounded-lg border border-slate-200 bg-slate-50 space-y-2.5">
                  <div className="font-bold text-slate-900">Step 2 · Bulk Vehicle Swap &amp; Save Mode</div>
                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-2">
                    <label className="block space-y-1">
                      <span className="text-[10.5px] font-bold text-slate-700">New Swap Vehicle No (Bulk)</span>
                      <input
                        type="text"
                        value={vl02nNewVehicle}
                        onChange={(e) => setVl02nNewVehicle(e.target.value.toUpperCase())}
                        placeholder="e.g. RJ14GA9999 (optional)"
                        className="w-full px-2.5 py-1.5 text-xs font-mono font-bold border border-slate-300 rounded bg-white uppercase focus:outline-none focus:ring-1 focus:ring-violet-600"
                      />
                    </label>
                    <label className="block space-y-1">
                      <span className="text-[10.5px] font-bold text-slate-700">Filter / Old Vehicle Check (Optional)</span>
                      <input
                        type="text"
                        value={vl02nOldVehicleFilter}
                        onChange={(e) => setVl02nOldVehicleFilter(e.target.value.toUpperCase())}
                        placeholder="e.g. RJ14GA1234"
                        className="w-full px-2.5 py-1.5 text-xs font-mono border border-slate-300 rounded bg-white uppercase focus:outline-none focus:ring-1 focus:ring-violet-600"
                      />
                    </label>
                  </div>
                  <div className="flex flex-wrap items-center justify-between gap-2 pt-1">
                    <div className="inline-flex rounded-md border border-slate-300 bg-white overflow-hidden">
                      <button
                        type="button"
                        onClick={() => setVl02nActionMode('save')}
                        className={`px-2.5 py-1 text-[10.5px] font-bold ${
                          vl02nActionMode === 'save' ? 'bg-violet-700 text-white' : 'text-slate-700 hover:bg-slate-50'
                        }`}
                      >
                        Update &amp; Save Only
                      </button>
                      <button
                        type="button"
                        onClick={() => setVl02nActionMode('pgi')}
                        className={`px-2.5 py-1 text-[10.5px] font-bold ${
                          vl02nActionMode === 'pgi' ? 'bg-amber-700 text-white' : 'text-slate-700 hover:bg-slate-50'
                        }`}
                      >
                        Update + Post Goods Issue
                      </button>
                    </div>
                    <label className="inline-flex items-center gap-1.5 text-[10.5px] font-semibold text-slate-700 cursor-pointer">
                      <input
                        type="checkbox"
                        checked={vl02nOnlyIfOldMatches}
                        onChange={(e) => setVl02nOnlyIfOldMatches(e.target.checked)}
                        className="rounded border-slate-400 text-violet-700 focus:ring-violet-600"
                      />
                      <span>Strict Old Veh Match Guard</span>
                    </label>
                  </div>
                </div>
              </div>

              {/* Extensible Custom Tab Fields Builder (Driver Mobile + Any Future SAP Custom Tab Fields) */}
              <div className="p-3.5 rounded-lg border border-indigo-200 bg-white space-y-2.5">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <div>
                    <div className="font-bold text-slate-900">
                      Custom Tab Extra Fields (Driver Mobile + Future Extra SAP Fields)
                    </div>
                    <div className="text-[10.5px] text-slate-500">
                      Jo fields tick (ON) rahengi aur value bhari hogi, bot VL02N Header → Custom tab me automatically fill &amp; verify karega. Future me naya field aaye to neeche Add karein ya HUD me 1-click <strong>Pick</strong> dabayein.
                    </div>
                  </div>
                </div>
                <div className="grid grid-cols-1 md:grid-cols-2 gap-2">
                  {vl02nCustomFields.map((field) => (
                    <div
                      key={field.id}
                      className={`flex items-center gap-2 p-2 rounded border ${
                        field.enabled ? 'border-indigo-300 bg-indigo-50/40' : 'border-slate-200 bg-slate-50/60'
                      }`}
                    >
                      <input
                        type="checkbox"
                        checked={field.enabled}
                        onChange={(e) => {
                          const next = vl02nCustomFields.map((x) =>
                            x.id === field.id ? { ...x, enabled: e.target.checked } : x
                          );
                          updateVl02nCustomFields(next);
                        }}
                        className="rounded border-slate-400 text-indigo-700 focus:ring-indigo-600"
                      />
                      <span className="text-[11px] font-bold text-slate-800 w-28 truncate" title={field.label}>
                        {field.label}
                      </span>
                      <input
                        type="text"
                        value={field.value}
                        onChange={(e) => {
                          const v = e.target.value;
                          const next = vl02nCustomFields.map((x) =>
                            x.id === field.id ? { ...x, value: v, enabled: Boolean(v.trim()) || x.enabled } : x
                          );
                          updateVl02nCustomFields(next);
                        }}
                        placeholder={field.id === 'driverMobile' ? 'e.g. 9876543210' : `Enter ${field.label}...`}
                        className="flex-1 min-w-0 px-2 py-1 text-[11px] font-mono border border-slate-300 rounded bg-white focus:outline-none focus:ring-1 focus:ring-indigo-600"
                      />
                      {!['driverMobile', 'driverName', 'transporter', 'lrNo', 'sealNo'].includes(field.id) && (
                        <button
                          type="button"
                          onClick={() =>
                            updateVl02nCustomFields(vl02nCustomFields.filter((x) => x.id !== field.id))
                          }
                          className="p-1 text-rose-600 hover:bg-rose-50 rounded"
                          title="Remove custom field"
                        >
                          <Trash2 className="w-3.5 h-3.5" />
                        </button>
                      )}
                    </div>
                  ))}
                </div>
                {/* Add new future Custom Field */}
                <div className="flex flex-wrap items-center gap-2 pt-1 border-t border-slate-200">
                  <input
                    type="text"
                    value={vl02nNewFieldLabel}
                    onChange={(e) => setVl02nNewFieldLabel(e.target.value)}
                    placeholder="New SAP Custom Tab Label (e.g. Gate Pass No / Driver DL)"
                    className="flex-1 min-w-[200px] px-2.5 py-1.5 text-[11px] border border-slate-300 rounded bg-slate-50 focus:bg-white focus:outline-none focus:ring-1 focus:ring-indigo-600"
                  />
                  <input
                    type="text"
                    value={vl02nNewFieldValue}
                    onChange={(e) => setVl02nNewFieldValue(e.target.value)}
                    placeholder="Default Value (optional)"
                    className="w-48 px-2.5 py-1.5 text-[11px] border border-slate-300 rounded bg-slate-50 focus:bg-white focus:outline-none focus:ring-1 focus:ring-indigo-600"
                  />
                  <button
                    type="button"
                    onClick={handleAddVl02nCustomField}
                    disabled={!vl02nNewFieldLabel.trim()}
                    className="inline-flex items-center gap-1 px-3 py-1.5 text-[11px] font-bold text-white bg-indigo-700 hover:bg-indigo-800 disabled:opacity-40 rounded transition-colors"
                  >
                    <Plus className="w-3.5 h-3.5" />
                    Add Custom Field
                  </button>
                </div>
              </div>

              {/* Target OBDs: Archive Picker + Raw Bulk Paste */}
              <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
                {/* Archive Punched OBDs Picker */}
                <div className="p-3 rounded-lg border border-slate-200 bg-white space-y-2">
                  <div className="flex items-center justify-between gap-2">
                    <div className="font-bold text-slate-900">
                      Option A · Select from Punched OBDs ({vl02nSelectedArchiveObds.length} selected)
                    </div>
                    <div className="flex gap-1.5">
                      <button
                        type="button"
                        onClick={() =>
                          setVl02nSelectedArchiveObds(vl02nFilteredArchiveObds.map((x) => x.obdNo))
                        }
                        className="px-2 py-0.5 text-[10px] font-bold rounded bg-violet-100 text-violet-900 hover:bg-violet-200"
                      >
                        Select Filtered ({vl02nFilteredArchiveObds.length})
                      </button>
                      <button
                        type="button"
                        onClick={() => setVl02nSelectedArchiveObds([])}
                        className="px-2 py-0.5 text-[10px] font-bold rounded bg-slate-100 text-slate-700 hover:bg-slate-200"
                      >
                        Clear
                      </button>
                    </div>
                  </div>
                  <input
                    type="text"
                    value={vl02nArchiveSearch}
                    onChange={(e) => setVl02nArchiveSearch(e.target.value)}
                    placeholder="Search OBD, Old Vehicle No, Demand ID, Party..."
                    className="w-full px-2.5 py-1 text-[11px] border border-slate-300 rounded bg-slate-50 focus:bg-white focus:outline-none focus:ring-1 focus:ring-violet-600"
                  />
                  <div className="max-h-40 overflow-y-auto divide-y divide-slate-100 border border-slate-200 rounded">
                    {vl02nFilteredArchiveObds.length === 0 ? (
                      <div className="p-3 text-[11px] text-slate-500 text-center">
                        Archive me matching punched OBDs nahi mile — right side me OBDs seedha paste bhi kar sakte hain.
                      </div>
                    ) : (
                      vl02nFilteredArchiveObds.slice(0, 80).map((item) => {
                        const checked = vl02nSelectedArchiveObds.includes(item.obdNo);
                        return (
                          <label
                            key={item.obdNo}
                            className={`flex items-center gap-2 px-2.5 py-1.5 text-[11px] cursor-pointer hover:bg-violet-50/50 ${
                              checked ? 'bg-violet-50' : ''
                            }`}
                          >
                            <input
                              type="checkbox"
                              checked={checked}
                              onChange={() =>
                                setVl02nSelectedArchiveObds((prev) =>
                                  prev.includes(item.obdNo)
                                    ? prev.filter((x) => x !== item.obdNo)
                                    : [...prev, item.obdNo]
                                )
                              }
                              className="rounded border-slate-400 text-violet-700 focus:ring-violet-600"
                            />
                            <span className="font-mono font-bold text-slate-900">{item.obdNo}</span>
                            <span className="font-mono text-[10px] px-1.5 py-0.5 rounded bg-slate-100 text-slate-700">
                              {item.vehicleNo || 'NO-VEH'}
                            </span>
                            <span className="text-slate-600 truncate flex-1">
                              {item.parties[0] || item.demandId}
                            </span>
                            <span className="font-mono text-[10px] text-slate-500">{item.dateIso}</span>
                          </label>
                        );
                      })
                    )}
                  </div>
                </div>

                {/* Raw Paste Box */}
                <div className="p-3 rounded-lg border border-slate-200 bg-white space-y-2">
                  <div className="flex items-center justify-between gap-2">
                    <div className="font-bold text-slate-900">
                      Option B · Paste OBDs (Ya Per-Row Vehicle / Mobile)
                    </div>
                    <span className="text-[10px] font-mono text-slate-500">
                      {vl02nParsedPastedJobs.length} parsed
                    </span>
                  </div>
                  <textarea
                    rows={6}
                    value={vl02nRawObdInput}
                    onChange={(e) => setVl02nRawObdInput(e.target.value)}
                    placeholder={`Ek ya zyada OBDs paste karein (comma / line-by-line / Excel copy):\n8000123456\n8000123457, RJ14GA9999, 9876543210\n8000123458\tRJ14GA8888\t9876500001\tRamesh`}
                    className="w-full p-2 text-[11px] font-mono border border-slate-300 rounded bg-slate-50 focus:bg-white focus:outline-none focus:ring-1 focus:ring-violet-600"
                  />
                </div>
              </div>

              {/* Send Bar */}
              <div className="p-3 rounded-lg border border-violet-300 bg-violet-50/70 flex flex-wrap items-center justify-between gap-2">
                <div className="text-[11px] font-bold text-violet-950">
                  Total Ready Queue: <span className="font-mono">{vl02nCombinedJobs.length} OBD(s)</span>
                  {vl02nNewVehicle.trim() && (
                    <span className="ml-2 px-1.5 py-0.5 rounded bg-white border border-violet-200 font-mono">
                      Swap → {normalizeVl02nVehicleNo(vl02nNewVehicle)}
                    </span>
                  )}
                </div>
                <div className="flex flex-wrap items-center gap-2">
                  <button
                    type="button"
                    onClick={() => {
                      clearVl02nQueueInExtension();
                      setVl02nFeedback('VL02N Bot queue clear kar diya gaya.');
                    }}
                    className="px-2.5 py-1.5 text-[11px] font-bold text-slate-700 bg-white hover:bg-slate-100 border border-slate-300 rounded"
                  >
                    Clear Bot Queue
                  </button>
                  <button
                    type="button"
                    onClick={() => void handleSendVl02nQueue(true)}
                    className="inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-bold text-white bg-violet-700 hover:bg-violet-800 rounded shadow-sm transition-colors"
                  >
                    <Send className="w-3.5 h-3.5" />
                    Send &amp; Copy Queue to VL02N Bot ({vl02nCombinedJobs.length})
                  </button>
                </div>
              </div>
              {vl02nFeedback && (
                <div className="text-[11px] font-semibold text-violet-950 bg-violet-50 border border-violet-300 rounded px-3 py-2">
                  {vl02nFeedback}
                </div>
              )}
            </div>
          ) : (
            <>
              {/* Exact 4-Step Flow Strip */}
          <div className="grid grid-cols-1 sm:grid-cols-4 gap-2">
            {[
              { n: '1', title: 'Party Alag · DC 10/03', sub: 'Har party alag · POS item sort' },
              { n: '2', title: 'DC 10 Multi-OBD', sub: 'Kitne OBD aur kis line item ka' },
              { n: '3', title: 'Delete + Batch/Pick', sub: 'Extra delete · 9000.. partial' },
              { n: '4', title: 'All Items → PGI', sub: 'Re-verify karke Veh Out → PGI' },
            ].map((s, idx) => (
              <div
                key={s.n}
                className="relative flex items-center gap-2 px-3 py-2 rounded-lg border border-slate-200 bg-slate-50"
              >
                <span className="w-5 h-5 rounded-full bg-blue-700 text-white text-[11px] font-bold flex items-center justify-center shrink-0">
                  {s.n}
                </span>
                <div className="min-w-0">
                  <div className="font-bold text-slate-900 truncate">{s.title}</div>
                  <div className="text-[10.5px] text-slate-500 truncate">{s.sub}</div>
                </div>
                {idx < 3 && (
                  <ArrowRight className="hidden sm:block w-3.5 h-3.5 text-slate-400 shrink-0 ml-auto" />
                )}
              </div>
            ))}
          </div>

          {/* Step 1 & Step 2 Action Cards */}
          <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
            {/* Extension Download */}
            <div className="p-3.5 rounded-lg border border-indigo-200 bg-indigo-50/50 space-y-2.5">
              <div className="flex items-center justify-between gap-2">
                <div className="font-bold text-indigo-950">Step A · Edge / Chrome Extension</div>
                <span className="text-[10px] font-semibold px-1.5 py-0.5 rounded bg-white border border-indigo-200 text-indigo-800">
                  Edge + Chrome · Alt+Shift+B
                </span>
              </div>
              <p className="text-[11px] text-slate-700 leading-relaxed">
                Unzip karein → Edge me <strong className="font-mono">edge://extensions</strong> (ya Chrome me{' '}
                <strong className="font-mono">chrome://extensions</strong>) → <strong>Developer mode ON</strong> →{' '}
                <strong>Load unpacked</strong>. Open/Close shortcut: <strong className="font-mono">Alt+Shift+B</strong>{' '}
                · Emergency Stop: <strong className="font-mono">Esc</strong>.
              </p>
              <div className="flex flex-wrap gap-2">
                <button
                  type="button"
                  onClick={() => void handleDownloadExtension()}
                  disabled={downloading}
                  className="flex-1 min-w-[200px] inline-flex items-center justify-center gap-1.5 px-3 py-2 text-xs font-bold text-white bg-indigo-700 hover:bg-indigo-800 disabled:opacity-60 rounded-md transition-colors"
                >
                  <Download className="w-3.5 h-3.5" />
                  {downloading ? 'Preparing Extension ZIP...' : 'Download Fiori VL01N Bot v8.17 (.zip)'}
                </button>
                {onOpenDemo && (
                  <button
                    type="button"
                    onClick={onOpenDemo}
                    className="inline-flex items-center justify-center gap-1.5 px-3 py-2 text-xs font-bold text-amber-950 bg-amber-100 hover:bg-amber-200 border border-amber-400 rounded-md transition-colors"
                  >
                    <Play className="w-3.5 h-3.5 text-amber-800" />
                    Test SAP Demo
                  </button>
                )}
              </div>
              <div className="text-[10.5px] text-slate-900 bg-white border border-slate-300 rounded px-2.5 py-1.5">
                <strong>New v8.17 Update:</strong> <strong>True 2-Way Sync (App ↔ Cloud ↔ Mobile APK ↔ VL01N Bot)</strong> — Bot-Done &amp; OBD completion ab turant sabhi devices par sync hota hai, har 10s idle auto-pull se baar-baar &quot;Sync App&quot; dabane ki zaroorat khatam, aur stale clipboard hijack fix! · Baaki v8.16–v8.9 8+ line features &amp; <strong>Alt+S</strong> Sync 100% preserved!
              </div>
              {/* In-App Rollback / Previous Versions Archive */}
              <div className="rounded border border-slate-300 bg-white/90 px-2.5 py-2 space-y-1.5">
                <div className="flex items-center justify-between gap-2 text-[10.5px] font-bold text-slate-700">
                  <span>Rollback Archive (Purane Versions — kabhi bhi wapas jayein)</span>
                  <span className="text-[9.5px] font-semibold text-slate-500">1-click ZIP</span>
                </div>
                <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-7 gap-1.5">
                  {VL01N_BOT_VERSIONS.filter((v) => v.id !== '8.17').map((v) => (
                    <button
                      key={v.id}
                      type="button"
                      disabled={downloading}
                      onClick={() => void handleDownloadExtension(v.id)}
                      className="flex items-center justify-between gap-2 px-2.5 py-1.5 rounded border border-slate-300 bg-slate-50 hover:bg-indigo-50 hover:border-indigo-300 text-left disabled:opacity-60 transition-colors"
                    >
                      <div className="min-w-0">
                        <div className="flex items-center gap-1.5 text-[11px] font-bold text-slate-900">
                          <span>VL01N {v.label}</span>
                          <span className="text-[9px] font-semibold px-1 py-0.5 rounded bg-slate-200 text-slate-700">{v.tag}</span>
                        </div>
                        <div className="text-[9.5px] text-slate-600 truncate">{v.note}</div>
                      </div>
                      <Download className="w-3.5 h-3.5 text-indigo-700 shrink-0" />
                    </button>
                  ))}
                </div>
              </div>
              {downloadMsg && (
                <div className="text-[11px] font-medium text-indigo-900 bg-white border border-indigo-200 rounded px-2.5 py-1.5">
                  {downloadMsg}
                </div>
              )}
            </div>

            {/* Queue Builder & Copy */}
            <div className="p-3.5 rounded-lg border border-blue-200 bg-blue-50/50 space-y-2.5">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div className="font-bold text-blue-950">Step B · Send Truck Queue to Bot</div>
                <div className="inline-flex rounded-md border border-blue-300 bg-white overflow-hidden">
                  <button
                    type="button"
                    disabled={!currentMatrix || currentMatrix.isMultiDemand}
                    onClick={() => setScope('current')}
                    className={`px-2 py-0.5 text-[10px] font-semibold disabled:opacity-40 ${
                      scope === 'current' ? 'bg-blue-700 text-white' : 'text-slate-700 hover:bg-slate-50'
                    }`}
                  >
                    Active
                  </button>
                  <button
                    type="button"
                    onClick={() => setScope('today_and_pending')}
                    className={`px-2 py-0.5 text-[10px] font-semibold ${
                      scope === 'today_and_pending' ? 'bg-blue-700 text-white' : 'text-slate-700 hover:bg-slate-50'
                    }`}
                  >
                    Today+Pending
                  </button>
                  <button
                    type="button"
                    onClick={() => setScope('today')}
                    className={`px-2 py-0.5 text-[10px] font-semibold ${
                      scope === 'today' ? 'bg-blue-700 text-white' : 'text-slate-700 hover:bg-slate-50'
                    }`}
                  >
                    Today
                  </button>
                  <button
                    type="button"
                    onClick={() => setScope('date')}
                    className={`px-2 py-0.5 text-[10px] font-semibold ${
                      scope === 'date' ? 'bg-blue-700 text-white' : 'text-slate-700 hover:bg-slate-50'
                    }`}
                  >
                    Date
                  </button>
                  <button
                    type="button"
                    onClick={() => setScope('pending_all')}
                    className={`px-2 py-0.5 text-[10px] font-semibold ${
                      scope === 'pending_all' ? 'bg-blue-700 text-white' : 'text-slate-700 hover:bg-slate-50'
                    }`}
                  >
                    All Pending
                  </button>
                </div>
              </div>

              {/* Date Picker Row + 1-Click Sync Row-Wise & Load Pending */}
              <div className="flex flex-wrap items-center gap-2 px-2 py-1.5 bg-white border border-blue-200 rounded">
                <label className="inline-flex items-center gap-1.5 text-[10.5px] font-bold text-slate-800 shrink-0">
                  <span>Date:</span>
                  <input
                    type="date"
                    value={selectedDateIso}
                    onChange={(e) => {
                      const v = e.target.value || getModalLocalDateIso();
                      setSelectedDateIso(v);
                      setScope('date');
                      setSelectedDemandIds([]);
                    }}
                    className="px-1.5 py-0.5 text-[10.5px] font-mono-num font-bold border border-blue-300 rounded bg-blue-50/40 text-slate-900 focus:outline-none focus:ring-1 focus:ring-blue-600"
                  />
                </label>
                <button
                  type="button"
                  onClick={handleSyncObdsAndLoadPending}
                  className="flex-1 min-w-[180px] inline-flex items-center justify-center gap-1.5 px-2.5 py-1 text-[10.5px] font-bold text-white bg-emerald-700 hover:bg-emerald-800 rounded transition-colors shadow-sm"
                  title="Sabhi punched OBDs row-wise app & bot me sync/lock karein aur sirf un-punched date-wise pending gadiyan 1 click me load karein"
                >
                  <RefreshCw className="w-3 h-3" />
                  Sync All OBDs &amp; Load Pending ({scope === 'date' ? selectedDateIso : scope === 'today' ? 'Today' : 'Pending'})
                </button>
              </div>

              <div className="space-y-1.5">
                <div className="flex flex-wrap items-center justify-between gap-2 px-2 py-1.5 bg-white border border-blue-200 rounded">
                  <label className="inline-flex items-center gap-1.5 text-[10.5px] font-bold text-slate-800 cursor-pointer select-none">
                    <input
                      type="checkbox"
                      checked={ignoreDoneSku}
                      onChange={(e) => setIgnoreDoneSku(e.target.checked)}
                      className="rounded border-slate-400 text-blue-700 focus:ring-blue-600"
                    />
                    <span>Ignore Done &amp; Load Balance Only</span>
                  </label>
                  {ledgerEntryCount > 0 && (
                    <button
                      type="button"
                      onClick={handleResetSkuLedger}
                      className="inline-flex items-center gap-1 px-1.5 py-0.5 text-[10px] font-semibold text-slate-700 bg-slate-100 hover:bg-slate-200 border border-slate-300 rounded"
                      title="Reset saved OBD SKU balance memory"
                    >
                      <RotateCcw className="w-2.5 h-2.5" />
                      Reset Memory ({ledgerEntryCount})
                    </button>
                  )}
                </div>

                {/* Optional Persistent Pause @ PGI & Batch Split Mode Toggles */}
                <div className="space-y-1.5">
                  <div
                    className={`flex flex-wrap items-center justify-between gap-2 px-2 py-1.5 border rounded transition-colors ${
                      pauseBeforePgi
                        ? 'bg-amber-50 border-amber-400'
                        : 'bg-white border-slate-200'
                    }`}
                  >
                    <button
                      type="button"
                      onClick={() => {
                        const next = savePauseBeforePgiSetting(!pauseBeforePgi);
                        setPauseBeforePgi(next);
                        setApplyFeedback(
                          next
                            ? '⏸ Pause @ PGI: ON default set ho gaya (refresh ke baad bhi saved rahega). Bot PGI se pehle check ke liye rukega.'
                            : '▶ Pause @ PGI: OFF default set ho gaya (refresh ke baad bhi saved rahega). Bot seedha Auto PGI karega.'
                        );
                      }}
                      className={`inline-flex items-center gap-1.5 px-2.5 py-1 rounded text-[10.5px] font-bold border transition-colors ${
                        pauseBeforePgi
                          ? 'bg-amber-700 text-white border-amber-800 hover:bg-amber-800'
                          : 'bg-slate-700 text-white border-slate-800 hover:bg-slate-800'
                      }`}
                      title="Optional Verify Mode: ON par Bot PGI dabane se pehle rukega taaki aap check kar sakein (Default Saved across Refresh)"
                    >
                      <PauseCircle className="w-3.5 h-3.5" />
                      {pauseBeforePgi ? 'Pause @ PGI: ON (Verify Mode)' : 'Pause @ PGI: OFF (Full Auto)'}
                    </button>
                    <span className="text-[10px] font-semibold text-slate-600">
                      Optional · Default saved on refresh
                    </span>
                  </div>

                  <div
                    className={`flex flex-wrap items-center justify-between gap-2 px-2 py-1.5 border rounded transition-colors ${
                      saveObdOnly
                        ? 'bg-sky-50 border-sky-400'
                        : 'bg-white border-slate-200'
                    }`}
                  >
                    <button
                      type="button"
                      onClick={() => {
                        const next = saveSaveObdOnlySetting(!saveObdOnly);
                        setSaveObdOnly(next);
                        setApplyFeedback(
                          next
                            ? '💾 OBD Save (No PGI): ON set ho gaya — Bot Demand + Vehicle Out ke baad SAP Save button se sirf OBD save karega.'
                            : '🚚 OBD Save (No PGI): OFF — Bot normal Post Goods Issue (PGI) mode par chalega.'
                        );
                      }}
                      className={`inline-flex items-center gap-1.5 px-2.5 py-1 rounded text-[10.5px] font-bold border transition-colors ${
                        saveObdOnly
                          ? 'bg-sky-700 text-white border-sky-800 hover:bg-sky-800'
                          : 'bg-slate-700 text-white border-slate-800 hover:bg-slate-800'
                      }`}
                      title="ON par Post Goods Issue ki jagah SAP VL01N bottom Save button click karke sirf OBD number save hoga (Exit/Back save popup protection 100% safe rahegi)"
                    >
                      <Save className="w-3.5 h-3.5" />
                      {saveObdOnly ? 'OBD Save (No PGI): ON' : 'OBD Save (No PGI): OFF (Auto PGI)'}
                    </button>
                    <span className="text-[10px] font-semibold text-slate-600">
                      {saveObdOnly ? 'Sirf OBD Save hoga (No PGI)' : 'Default: Auto PGI karega'}
                    </span>
                  </div>

                  <div
                    className={`flex flex-wrap items-center justify-between gap-2 px-2 py-1.5 border rounded transition-colors ${
                      batchSplitMode === 'button_only'
                        ? 'bg-teal-50 border-teal-400'
                        : 'bg-indigo-50 border-indigo-300'
                    }`}
                  >
                    <button
                      type="button"
                      onClick={() => {
                        const nextMode: BatchSplitMode =
                          batchSplitMode === 'with_picking_plus' ? 'button_only' : 'with_picking_plus';
                        const saved = saveBatchSplitModeSetting(nextMode);
                        setBatchSplitMode(saved);
                        setApplyFeedback(
                          saved === 'with_picking_plus'
                            ? 'Batch Split Mode: + Picking (Default Saved) — Batch Split → Back (< / F3) → Picking (+) → 9000.. Picked Qty → Clear Upper Qty → Close (+).'
                            : 'Batch Split Mode: Simple · No + (Saved) — Sirf line select karke Batch Split button daba kar modify karega.'
                        );
                      }}
                      className={`inline-flex items-center gap-1.5 px-2.5 py-1 rounded text-[10.5px] font-bold border transition-colors ${
                        batchSplitMode === 'button_only'
                          ? 'bg-teal-700 text-white border-teal-800 hover:bg-teal-800'
                          : 'bg-indigo-700 text-white border-indigo-800 hover:bg-indigo-800'
                      }`}
                      title="Simple (Default): Item Overview ya Picking me kabhi (+) expand ya All items nahi dabayega — seedha toolbar Batch Split button use karega."
                    >
                      <CheckCircle2 className="w-3.5 h-3.5" />
                      {batchSplitMode === 'button_only'
                        ? 'Batch Split: Simple · No + (Saved)'
                        : 'Batch Split: + Picking Expand (Saved)'}
                    </button>
                    <span className="text-[10px] font-semibold text-slate-600">
                      {batchSplitMode === 'button_only'
                        ? 'Line select → Batch Split button only'
                        : 'Picking tab me (+) expand karega'}
                    </span>
                  </div>
                </div>
              </div>

              {(ledgerFiltered.stats.doneLines > 0 || ledgerFiltered.stats.partialBalanceLines > 0) && (
                <div className="text-[10.5px] font-semibold text-emerald-900 bg-emerald-50 border border-emerald-300 rounded px-2.5 py-1 flex flex-wrap items-center gap-x-2">
                  <span>{ledgerFiltered.stats.doneLines} done ignored</span>
                  <span>·</span>
                  <span>{ledgerFiltered.stats.partialBalanceLines} partial balance</span>
                  <span>·</span>
                  <span>{ledgerFiltered.stats.remainingBags} baaki bags</span>
                </div>
              )}

              <div className="grid grid-cols-4 gap-1.5 text-center font-mono-num">
                <div className="bg-white border border-blue-100 rounded py-1.5">
                  <div className="text-sm font-bold text-slate-900">{summary.truckCount}</div>
                  <div className="text-[10px] text-slate-500 font-sans">Trucks</div>
                </div>
                <div className="bg-white border border-blue-100 rounded py-1.5">
                  <div className="text-sm font-bold text-blue-800">{summary.totalOrders}</div>
                  <div className="text-[10px] text-slate-500 font-sans">OBD Jobs</div>
                </div>
                <div className="bg-white border border-blue-100 rounded py-1.5">
                  <div className="text-sm font-bold text-amber-700">{summary.partialOrders}</div>
                  <div className="text-[10px] text-slate-500 font-sans">Partial</div>
                </div>
                <div className="bg-white border border-blue-100 rounded py-1.5">
                  <div className="text-sm font-bold text-emerald-700">{summary.totalBags}</div>
                  <div className="text-[10px] text-slate-500 font-sans">Bags</div>
                </div>
              </div>

              <div className="space-y-1.5">
                <div className="grid grid-cols-1 sm:grid-cols-2 gap-1.5">
                  <button
                    type="button"
                    onClick={handleSendFreshOnlyQueue}
                    disabled={freshOnlyStats.truckCount === 0}
                    className="inline-flex items-center justify-center gap-1.5 px-2.5 py-2 text-[11px] font-bold text-white bg-blue-700 hover:bg-blue-800 disabled:opacity-50 rounded-md transition-colors"
                    title="Sirf naye Fresh un-punched demands bhejein — Done aur Short/Partial ATP mix nahi honge!"
                  >
                    <Truck className="w-3.5 h-3.5" />
                    Fresh Demands Only ({freshOnlyStats.truckCount}g · {freshOnlyStats.orderCount})
                  </button>
                  <button
                    type="button"
                    onClick={() => handleSendShortPartialOnlyQueue(false)}
                    disabled={shortPartialStats.truckCount === 0}
                    className="inline-flex items-center justify-center gap-1.5 px-2.5 py-2 text-[11px] font-bold text-white bg-amber-600 hover:bg-amber-700 disabled:opacity-50 rounded-md transition-colors"
                    title="Sirf Short-Material / Partial ATP balance orders alag se bhejein (Fresh ke sath mix nahi honge!)"
                  >
                    <Zap className="w-3.5 h-3.5" />
                    Short / Partial ATP ({shortPartialStats.truckCount}g · {shortPartialStats.orderCount})
                  </button>
                </div>
                <div className="flex items-center gap-2">
                  <button
                    type="button"
                    onClick={() => void handleCopyQueue()}
                    disabled={effectivePayload.trucks.length === 0}
                    className="flex-1 inline-flex items-center justify-center gap-1.5 px-2.5 py-1.5 text-[10.5px] font-bold text-blue-900 bg-white hover:bg-blue-50 border border-blue-300 disabled:opacity-50 rounded-md transition-colors"
                  >
                    {copiedQueue ? <Check className="w-3 h-3" /> : <Copy className="w-3 h-3" />}
                    {copiedQueue
                      ? 'Auto-Loaded & Copied!'
                      : 'Send & Copy Combined Queue (JSON)'}
                  </button>
                  <button
                    type="button"
                    onClick={handleClearExtensionQueue}
                    className="px-3 py-1.5 text-[10.5px] font-bold text-red-700 bg-red-50 hover:bg-red-100 border border-red-200 rounded-md transition-colors shrink-0"
                  >
                    Clear Queue
                  </button>
                </div>
              </div>
              {summary.unconfirmedDc10 > 0 && (
                <div className="text-[10.5px] font-semibold text-amber-900 bg-amber-100 border border-amber-300 rounded px-2.5 py-1.5">
                  {summary.unconfirmedDc10} DC 10 multi-OBD split draft unconfirmed hai — neeche Confirm Split dabayein.
                </div>
              )}
            </div>
          </div>

          {/* Demand-Wise Selector Chips (Today / Selected Date / Pending Demands) */}
          {(scope === 'today' || scope === 'date' || scope === 'today_and_pending') && visibleDemandSummaries.length > 0 && (
            <div className="p-3 rounded-lg border border-blue-200 bg-blue-50/40 space-y-2">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div className="text-[11px] font-bold text-blue-950">
                  Demand-wise Filter ({selectedDemandIds.length === 0 ? (scope === 'date' ? `Date ${selectedDateIso} (${visibleDemandSummaries.length})` : scope === 'today' ? "All Today's Demands" : 'Today + All Pending Demands') : `${selectedDemandIds.length} Selected`})
                </div>
                {selectedDemandIds.length > 0 && (
                  <button
                    type="button"
                    onClick={() => setSelectedDemandIds([])}
                    className="text-[10.5px] font-semibold text-blue-800 hover:underline"
                  >
                    Clear Selection
                  </button>
                )}
              </div>
              <div className="flex flex-wrap gap-1.5 max-h-28 overflow-y-auto">
                {visibleDemandSummaries.map((d) => {
                  const isSel = selectedDemandIds.includes(d.demandId);
                  const dLedCount = getDemandLedgerCount(d.demandId);
                  const dUp = d.demandId.trim().toUpperCase();
                  const isReObdActive = Boolean(reObdDemands[dUp]);
                  const hasNewOrder = Boolean(newOrderAlerts[dUp]);
                  return (
                    <div
                      key={d.demandId}
                      className={`inline-flex items-center rounded border text-[10.5px] font-semibold overflow-hidden ${
                        isSel
                          ? 'bg-blue-700 text-white border-blue-800'
                          : isReObdActive
                          ? 'bg-amber-50 text-amber-950 border-amber-400'
                          : hasNewOrder
                          ? 'bg-sky-50 text-sky-950 border-sky-400'
                          : d.isToday
                          ? 'bg-white text-slate-800 border-blue-300'
                          : d.obdState !== 'PUNCHED'
                          ? 'bg-amber-50 text-slate-800 border-amber-300'
                          : 'bg-slate-50 text-slate-600 border-slate-200'
                      }`}
                    >
                      <button
                        type="button"
                        onClick={() => toggleDemandSelection(d.demandId)}
                        className="inline-flex items-center gap-1.5 px-2 py-1 hover:opacity-90"
                      >
                        <span className="font-mono-num font-bold">{d.demandId}</span>
                        <span>{d.vehicleNo || 'NO-VEH'}</span>
                        <span
                          className={`px-1 rounded text-[9px] font-bold ${
                            isSel
                              ? 'bg-white/20 text-white'
                              : d.obdState === 'PUNCHED'
                              ? 'bg-emerald-100 text-emerald-800'
                              : d.obdState === 'PARTIAL'
                              ? 'bg-amber-100 text-amber-800'
                              : 'bg-slate-200 text-slate-700'
                          }`}
                        >
                          {d.isToday ? 'TODAY · ' : ''}
                          {d.obdState}
                        </span>
                        {isReObdActive && (
                          <span className="px-1 rounded text-[9px] font-bold bg-amber-500 text-slate-950">
                            ⚡ Re-OBD
                          </span>
                        )}
                        {hasNewOrder && (
                          <span className="px-1 rounded text-[9px] font-bold bg-sky-600 text-white">
                            New Order
                          </span>
                        )}
                        <span className="font-mono-num opacity-80">{d.totalQty}</span>
                      </button>
                      {(dLedCount > 0 || isReObdActive) && (
                        <button
                          type="button"
                          onClick={() => handleResetDemandMemory(d.demandId)}
                          title="Reset memory for this demand (cancelled/reversed OBD re-punch)"
                          className={`px-1.5 py-1 text-[9.5px] font-bold border-l ${
                            isReObdActive
                              ? 'border-amber-400 bg-amber-500 text-slate-950 hover:bg-amber-400'
                              : isSel
                              ? 'border-white/25 bg-amber-500 text-slate-950 hover:bg-amber-400'
                              : 'border-amber-200 bg-amber-100 text-amber-900 hover:bg-amber-200'
                          }`}
                        >
                          Re-OBD
                        </button>
                      )}
                    </div>
                  );
                })}
              </div>
            </div>
          )}

          {/* Nestle DC 10 Separate-OBD SKU Rule */}
          <div className="px-3.5 py-2.5 rounded-lg border border-indigo-200 bg-indigo-50/40 space-y-1.5">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="text-[11px] font-bold text-indigo-950">
                Nestle DC 10 Rule · Alag OBD wale SKUs (baaki sab 1 Combined OBD):
              </div>
              <button
                type="button"
                onClick={() => {
                  const reset = saveDc10SeparateSkuPatterns(DEFAULT_DC10_SEPARATE_OBD_SKUS);
                  setDc10SeparateInput(reset.join(', '));
                  onDc10SeparateSkusChange?.(reset);
                }}
                className="text-[10px] font-semibold text-indigo-800 hover:underline"
              >
                Reset Default
              </button>
            </div>
            <div className="flex flex-wrap items-center gap-2">
              <input
                type="text"
                value={dc10SeparateInput}
                onChange={(e) => {
                  const val = e.target.value;
                  setDc10SeparateInput(val);
                  const saved = saveDc10SeparateSkuPatterns(val);
                  onDc10SeparateSkusChange?.(saved);
                }}
                placeholder="FG500012, FG500001, FG500023, FG500039, FG500014N*"
                className="flex-1 min-w-[240px] px-2.5 py-1 text-[11px] font-mono-num bg-white border border-indigo-300 rounded focus:outline-none focus:ring-2 focus:ring-indigo-600"
              />
              <span className="text-[10.5px] text-slate-600">
                In codes (aur Demand me <strong>FG500014 ↔ FG500014N*</strong>) ka <strong>1-1 alag OBD</strong> banega; baaki sab SKUs <strong>1 single OBD</strong> me jayenge.
              </span>
            </div>
          </div>

          {/* Dedicated Force-OBD (ATP) Balance List (Vehicle -> Order -> Remaining SKUs) */}
          {balanceGroups.length > 0 && (
            <div className="border border-amber-300 bg-amber-50/60 rounded-lg overflow-hidden">
              <div className="px-3.5 py-2 bg-amber-100/90 border-b border-amber-300 flex flex-wrap items-center justify-between gap-2">
                <div className="font-bold text-amber-950 flex items-center gap-1.5 text-[11.5px]">
                  <Zap className="w-3.5 h-3.5 text-amber-700" />
                  <span>
                    Force-OBD (ATP) Balance List · {balanceGroups.length} Vehicle(s) ·{' '}
                    <span className="font-mono-num">{totalBalanceBags}</span> Remaining Bags
                  </span>
                </div>
                <div className="flex flex-wrap items-center gap-1.5">
                  <button
                    type="button"
                    onClick={() => handleSendBalanceQueue(undefined, false)}
                    className="px-2.5 py-1 rounded text-[10px] font-bold bg-white text-amber-950 border border-amber-400 hover:bg-amber-50"
                    title="Sirf bache hue Force-OBD Balance orders SAP Bot me load karein (done lines locked)"
                  >
                    Send Balance Q
                  </button>
                  <button
                    type="button"
                    onClick={() => handleSendBalanceQueue(undefined, true)}
                    className="inline-flex items-center gap-1 px-2.5 py-1 rounded text-[10px] font-bold bg-amber-700 text-white hover:bg-amber-800 shadow-sm"
                    title="Stock aane par 1 click me saare gadi/order ke remaining Balance OBDs run karein"
                  >
                    <Play className="w-3 h-3 fill-current" />
                    Send &amp; Run All Balance OBDs
                  </button>
                </div>
              </div>
              <div className="max-h-56 overflow-y-auto divide-y divide-amber-200 bg-white/80">
                {balanceGroups.map((g) => (
                  <div key={g.demandId} className="p-2.5 space-y-1.5">
                    <div className="flex flex-wrap items-center justify-between gap-2">
                      <div className="flex items-center gap-1.5 text-[11px] font-bold text-slate-900 font-mono-num">
                        <Truck className="w-3.5 h-3.5 text-amber-700 shrink-0" />
                        <span>{g.vehicleNo || 'NO-VEHICLE'}</span>
                        <span className="text-slate-400">·</span>
                        <span className="text-slate-600 font-normal">{g.demandId}</span>
                        <span className="px-1.5 py-0.5 rounded bg-amber-100 text-amber-900 border border-amber-300 text-[9.5px]">
                          Bal {g.totalRemainingBags} Bags
                        </span>
                      </div>
                      <button
                        type="button"
                        onClick={() => handleSendBalanceQueue(g.demandId, true)}
                        className="inline-flex items-center gap-1 px-2 py-0.5 rounded text-[10px] font-bold bg-amber-600 hover:bg-amber-700 text-white"
                      >
                        <Play className="w-2.5 h-2.5 fill-current" />
                        Run Vehicle Balance
                      </button>
                    </div>
                    <div className="grid grid-cols-1 gap-1 pl-4">
                      {g.orders.map((ord, ordIdx) => (
                        <div
                          key={`${g.demandId}_${ord.salesOrder}_${ordIdx}`}
                          className="flex flex-wrap items-center justify-between gap-2 px-2 py-1 rounded bg-amber-50/70 border border-amber-200 text-[10.5px]"
                        >
                          <div className="flex flex-wrap items-center gap-1.5 min-w-0">
                            <span className="font-mono-num font-bold text-slate-900">
                              SO {ord.salesOrder}
                            </span>
                            {ord.partyName && (
                              <span className="text-slate-600 truncate max-w-[200px]">
                                {ord.partyName}
                              </span>
                            )}
                            <span className="px-1.5 py-0.5 rounded bg-white border border-amber-300 font-mono-num font-bold text-amber-900 text-[9.5px]">
                              {ord.remainingBags} Bal
                            </span>
                          </div>
                          <div className="flex flex-wrap gap-1">
                            {ord.items.map((it) => (
                              <span
                                key={it.key}
                                className="px-1.5 py-0.5 rounded bg-white border border-slate-300 font-mono-num text-[9.5px] text-slate-800"
                              >
                                {it.materialCode}: <strong>{it.remainingQty}</strong>/{it.demandQty}
                              </span>
                            ))}
                          </div>
                        </div>
                      ))}
                    </div>
                  </div>
                ))}
              </div>
            </div>
          )}

          {/* Live Queue Preview Table */}
          <div className="border border-slate-200 rounded-lg overflow-hidden">
            <div className="px-3.5 py-2 bg-slate-100 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2">
              <div className="font-bold text-slate-800 flex items-center gap-1.5">
                <Truck className="w-3.5 h-3.5 text-slate-600" />
                <span>Queue Preview ({summary.totalLines} SKU lines · {summary.totalOrders} OBD jobs)</span>
              </div>
              <div className="flex flex-wrap items-center gap-1.5">
                {onMarkTrucksDone && skipFilteredPayload.trucks.length > 0 && (
                  confirmMarkAllDone ? (
                    <div className="inline-flex items-center gap-1">
                      <button
                        type="button"
                        onClick={() => {
                          onMarkTrucksDone(skipFilteredPayload.trucks);
                          setConfirmMarkAllDone(false);
                        }}
                        className="inline-flex items-center gap-1 px-2 py-0.5 rounded text-[10px] font-bold bg-emerald-700 hover:bg-emerald-800 text-white"
                      >
                        <CheckCircle2 className="w-3 h-3" />
                        Confirm {skipFilteredPayload.trucks.length} Done
                      </button>
                      <button
                        type="button"
                        onClick={() => setConfirmMarkAllDone(false)}
                        className="px-2 py-0.5 rounded text-[10px] font-bold bg-white border border-slate-300 text-slate-700"
                      >
                        Cancel
                      </button>
                    </div>
                  ) : (
                    <button
                      type="button"
                      onClick={() => setConfirmMarkAllDone(true)}
                      className="inline-flex items-center gap-1 px-2 py-0.5 rounded text-[10px] font-bold bg-emerald-50 hover:bg-emerald-100 text-emerald-800 border border-emerald-300"
                    >
                      <CheckCircle2 className="w-3 h-3" />
                      Mark All Done ({skipFilteredPayload.trucks.length})
                    </button>
                  )
                )}
                {summary.partialOrders > 0 && (
                  <span className="inline-flex items-center gap-1 text-[10.5px] font-semibold text-amber-800 bg-amber-100 border border-amber-300 px-2 py-0.5 rounded">
                    <AlertTriangle className="w-3 h-3" />
                    {summary.partialOrders} Partial / Split (extra lines delete hongi)
                  </span>
                )}
              </div>
            </div>
            <div className="max-h-72 overflow-y-auto divide-y divide-slate-200">
              {skipFilteredPayload.trucks.length === 0 ? (
                <div className="p-6 text-center text-slate-500">
                  {basePayload.trucks.length > 0 && ignoreDoneSku
                    ? skippedInBase.length > 0
                      ? 'Is queue ke remaining orders abhi Skipped marked hain — neeche se Unskip ya Retry SO kar sakte hain.'
                      : 'Is selection ke sabhi SKU ka OBD complete ho chuka hai (Ignore Done ON hai). Agar koi OBD cancel/change kiya hai to upar Demand chip par Re-OBD dabayein.'
                    : 'Is scope me koi un-punched pending truck demand nahi hai.'}
                </div>
              ) : (
                skipFilteredPayload.trucks.map((t) => {
                  const effTruck = effectivePayload.trucks.find((x) => x.demandId === t.demandId);
                  const tLedCount = getDemandLedgerCount(t.demandId);
                  const tUp = t.demandId.trim().toUpperCase();
                  const reSig = reObdDemands[tUp];
                  const newSig = newOrderAlerts[tUp];
                  return (
                    <div key={t.demandId} className="p-2.5 space-y-2">
                      <div className="flex flex-wrap items-center justify-between gap-2 text-[11px]">
                        <div className="flex flex-wrap items-center gap-1.5">
                          <span className="font-mono-num font-bold text-slate-900">
                            {t.vehicleNo || 'NO-VEHICLE'} · {t.colorCode || '—'} ·{' '}
                            <span className="text-slate-500 font-normal">{t.demandId}</span>
                          </span>
                          {reSig && (
                            <span
                              className="inline-flex items-center gap-1 px-1.5 py-0.5 rounded text-[9.5px] font-bold bg-amber-100 text-amber-950 border border-amber-400"
                              title={reSig.reason || 'OBD cancelled/updated — Re-OBD Active'}
                            >
                              <RotateCcw className="w-2.5 h-2.5" />
                              Re-OBD Active
                            </span>
                          )}
                          {newSig && (
                            <span
                              className="inline-flex items-center gap-1 px-1.5 py-0.5 rounded text-[9.5px] font-bold bg-sky-100 text-sky-950 border border-sky-400"
                              title={newSig.reason || 'Naya Party / Order added'}
                            >
                              <Sparkles className="w-2.5 h-2.5" />
                              New Party / Order
                            </span>
                          )}
                        </div>
                        <div className="flex items-center gap-1.5">
                          <button
                            type="button"
                            onClick={() => handleSendSingleFocusDemand(t.demandId)}
                            className="px-2 py-0.5 rounded text-[10px] font-bold bg-blue-700 text-white hover:bg-blue-800"
                            title="Is Demand ko SAP Bot me turant active karein (baaki pending bhi dropdown me rahenge)"
                          >
                            Load in Bot
                          </button>
                          {onMarkTrucksDone && (
                            <button
                              type="button"
                              onClick={() => onMarkTrucksDone([t])}
                              className="inline-flex items-center gap-1 px-2 py-0.5 rounded text-[10px] font-bold bg-emerald-50 text-emerald-800 border border-emerald-300 hover:bg-emerald-100"
                              title="OBD ban chuka hai — DONE mark karke Cloud/Mobile/Bot me sync karein"
                            >
                              <CheckCircle2 className="w-2.5 h-2.5" />
                              Done
                            </button>
                          )}
                          {onRunTargetedOrder && (
                            <button
                              type="button"
                              onClick={() => onRunTargetedOrder(t.demandId)}
                              className="inline-flex items-center gap-1 px-2 py-0.5 rounded text-[10px] font-bold bg-emerald-700 text-white hover:bg-emerald-800"
                              title="Sirf is Gaadi ke non-skipped Pending orders SAP par chalayein"
                            >
                              <Play className="w-2.5 h-2.5 fill-current" />
                              Run Gaadi
                            </button>
                          )}
                          {(tLedCount > 0 || reSig) && (
                            <button
                              type="button"
                              onClick={() => handleResetDemandMemory(t.demandId)}
                              className={`px-2 py-0.5 rounded text-[10px] font-bold border ${
                                reSig
                                  ? 'bg-amber-500 text-slate-950 border-amber-600 hover:bg-amber-400'
                                  : 'bg-amber-100 text-amber-900 border-amber-300 hover:bg-amber-200'
                              }`}
                              title="Sirf is Demand ka Done/Balance memory reset karein (cancelled/changed OBD re-punch)"
                            >
                              Re-OBD
                            </button>
                          )}
                          <span className="font-mono-num text-[10.5px] font-semibold text-blue-800">
                            {effTruck ? effTruck.orders.length : t.orders.length} OBD job(s)
                          </span>
                        </div>
                      </div>
                      <div className="grid grid-cols-1 gap-1.5">
                        {t.orders.map((o) => {
                          const isDc10 = o.distChl === '10';
                          const isDc03 = o.distChl === '03';
                          const cfg = dc10Configs[o.jobId];
                          const draftCount = cfg?.count || 1;
                          const isConfirmed = !cfg || cfg.count === 1 || Boolean(cfg.confirmed);
                          const splitPreview = effTruck
                            ? effTruck.orders.filter(
                                (eo) => eo.jobId === o.jobId || eo.jobId.startsWith(`${o.jobId}__OBD`)
                              )
                            : [];
                          return (
                            <div
                              key={o.jobId}
                              className={`px-2.5 py-2 rounded border text-[11px] space-y-1.5 ${
                                isDc10 && !isConfirmed
                                  ? 'bg-amber-50/90 border-amber-400'
                                  : o.isPartialOrder
                                  ? 'bg-amber-50/60 border-amber-300'
                                  : 'bg-emerald-50/60 border-emerald-200'
                              }`}
                            >
                              <div className="flex flex-wrap items-center justify-between gap-2">
                                <div className="min-w-0 flex flex-wrap items-center gap-1.5">
                                  <span className="font-mono-num font-bold text-slate-900">
                                    SO {o.salesOrder}
                                  </span>
                                  {o.distChl && (
                                    <span
                                      className={`px-1.5 py-0.5 rounded text-[9.5px] font-bold border ${
                                        isDc10
                                          ? 'bg-blue-100 text-blue-800 border-blue-300'
                                          : isDc03
                                          ? 'bg-emerald-100 text-emerald-800 border-emerald-300'
                                          : 'bg-slate-100 text-slate-700 border-slate-300'
                                      }`}
                                    >
                                      DC {o.distChl}
                                    </span>
                                  )}
                                  {o.minItemNo > 10 && (
                                    <span className="px-1.5 py-0.5 rounded text-[9.5px] font-mono-num font-bold bg-indigo-50 text-indigo-800 border border-indigo-200">
                                      From #{o.minItemNo}
                                    </span>
                                  )}
                                  <span className="text-slate-600">{o.partyName}</span>
                                </div>
                                <div className="flex items-center gap-1.5 shrink-0">
                                  {onMarkOrderDone && (
                                    <button
                                      type="button"
                                      onClick={() => onMarkOrderDone(t, o)}
                                      className="inline-flex items-center gap-0.5 px-1.5 py-0.5 rounded text-[10px] font-bold bg-emerald-50 text-emerald-800 border border-emerald-300 hover:bg-emerald-100"
                                      title="Is order ka OBD ban chuka hai — DONE mark karein"
                                    >
                                      <CheckCircle2 className="w-2.5 h-2.5" />
                                      Done
                                    </button>
                                  )}
                                  {onSetOrderSkip && (
                                    <button
                                      type="button"
                                      onClick={() =>
                                        onSetOrderSkip(
                                          t.demandId,
                                          o.salesOrder,
                                          true,
                                          'Skipped by User'
                                        )
                                      }
                                      className="inline-flex items-center gap-0.5 px-1.5 py-0.5 rounded text-[10px] font-bold bg-rose-50 text-rose-800 border border-rose-300 hover:bg-rose-100"
                                      title="Is order ko Skip karein (Run All me nahi chalega)"
                                    >
                                      <SkipForward className="w-2.5 h-2.5" />
                                      Skip
                                    </button>
                                  )}
                                  {onRunTargetedOrder && (
                                    <button
                                      type="button"
                                      onClick={() => onRunTargetedOrder(t.demandId, o.salesOrder)}
                                      className="inline-flex items-center gap-0.5 px-1.5 py-0.5 rounded text-[10px] font-bold bg-indigo-700 text-white hover:bg-indigo-800"
                                      title="Sirf ye ek Sales Order SAP Bot me run karein"
                                    >
                                      <Play className="w-2.5 h-2.5 fill-current" />
                                      Run SO
                                    </button>
                                  )}
                                  {isDc10 && isConfirmed && splitPreview.length > 1 && (
                                    <span className="px-1.5 py-0.5 rounded text-[9.5px] font-bold bg-blue-700 text-white">
                                      {splitPreview.length} OBDs Planned
                                    </span>
                                  )}
                                  <span
                                    className={`px-1.5 py-0.5 rounded text-[10px] font-bold border ${
                                      o.isPartialOrder
                                        ? 'bg-amber-200 text-amber-950 border-amber-400'
                                        : 'bg-emerald-100 text-emerald-900 border-emerald-300'
                                    }`}
                                  >
                                    {o.isPartialOrder
                                      ? `PARTIAL · ${o.lines.length}/${o.sapTotalLinesOnOrder || o.lines.length}`
                                      : `FULL · ${o.lines.length} SKU`}
                                  </span>
                                </div>
                              </div>

                              <div className="font-mono-num text-[10px] text-slate-700 flex flex-wrap gap-x-2.5 gap-y-0.5">
                                {o.lines.map((l) => {
                                  const ledgerEntry = findSkuLedgerEntry(
                                    skuLedger,
                                    t.demandId,
                                    o.salesOrder,
                                    l.materialNorm || l.materialCode,
                                    l.itemNo,
                                    o.drCode
                                  );
                                  const isBalanceLine = Boolean(
                                    ledgerEntry && ledgerEntry.punchedQty > 0 && ledgerEntry.remainingQty > 0
                                  );
                                  return (
                                    <span
                                      key={`${o.jobId}_${l.materialNorm}_${l.itemNo || ''}`}
                                      className={
                                        isBalanceLine
                                          ? 'text-indigo-900 font-bold bg-indigo-50 border border-indigo-200 px-1 rounded'
                                          : l.isPartial
                                          ? 'text-amber-900 font-bold'
                                          : ''
                                      }
                                    >
                                      {l.itemNo ? `#${l.itemNo} ` : ''}
                                      {l.materialCode}: {l.qty}
                                      {isBalanceLine
                                        ? ` BAL (${ledgerEntry!.punchedQty}/${ledgerEntry!.demandQty} → ${ledgerEntry!.remainingQty} baaki)`
                                        : l.isPartial
                                        ? `/${l.openQty} (PART)`
                                        : ''}
                                    </span>
                                  );
                                })}
                              </div>

                              {/* DC 10 Auto SKU Rule + Optional Manual Multi-OBD Override */}
                              {isDc10 && o.lines.length >= 2 && (
                                <div className="mt-1.5 pt-1.5 border-t border-slate-200/80 space-y-1.5">
                                  <div className="flex flex-wrap items-center justify-between gap-2">
                                    <div className="flex flex-wrap items-center gap-1.5">
                                      <span className="text-[10px] font-bold text-slate-700">
                                        DC 10 OBD Mode:
                                      </span>
                                      <button
                                        type="button"
                                        onClick={() => resetDc10ToAutoRule(o.jobId)}
                                        className={`px-2 h-5 rounded text-[10px] font-bold border transition-colors ${
                                          !cfg
                                            ? 'bg-indigo-700 text-white border-indigo-800'
                                            : 'bg-white text-indigo-900 border-indigo-300 hover:bg-indigo-50'
                                        }`}
                                      >
                                        Auto Rule
                                      </button>
                                      {[1, 2, 3, 4].map((n) => (
                                        <button
                                          key={n}
                                          type="button"
                                          onClick={() => updateDc10Count(o, n)}
                                          className={`px-2 h-5 rounded text-[10px] font-bold border transition-colors ${
                                            cfg && draftCount === n
                                              ? 'bg-amber-700 text-white border-amber-800'
                                              : 'bg-white text-amber-900 border-amber-300 hover:bg-amber-100'
                                          }`}
                                        >
                                          {n === 1 ? 'Force 1 OBD' : n}
                                        </button>
                                      ))}
                                    </div>
                                    {!cfg ? (
                                      (() => {
                                        const autoJobs = planAutoDc10OrderJobs(o, dc10SeparateSkus);
                                        return autoJobs.length > 1 ? (
                                          <span className="px-2 py-0.5 rounded text-[10px] font-bold bg-indigo-100 text-indigo-900 border border-indigo-300">
                                            ✓ Auto Rule ({autoJobs.length} OBDs)
                                          </span>
                                        ) : (
                                          <span className="px-2 py-0.5 rounded text-[10px] font-bold bg-emerald-100 text-emerald-900 border border-emerald-300">
                                            ✓ 1 Combined OBD (Auto)
                                          </span>
                                        );
                                      })()
                                    ) : draftCount === 1 ? (
                                      <span className="px-2 py-0.5 rounded text-[10px] font-bold bg-emerald-100 text-emerald-900 border border-emerald-300">
                                        ✓ Forced 1 OBD
                                      </span>
                                    ) : isConfirmed ? (
                                      <button
                                        type="button"
                                        onClick={() => unconfirmDc10Config(o.jobId)}
                                        className="px-2 py-0.5 rounded text-[10px] font-bold bg-emerald-100 text-emerald-900 border border-emerald-300 hover:bg-emerald-200"
                                      >
                                        ✓ Manual ({draftCount} OBD) · Edit
                                      </button>
                                    ) : (
                                      <button
                                        type="button"
                                        onClick={() => confirmDc10Config(o)}
                                        className="px-2.5 py-0.5 rounded text-[10px] font-bold bg-amber-700 text-white hover:bg-amber-800"
                                      >
                                        Confirm Split
                                      </button>
                                    )}
                                  </div>

                                  {!cfg && splitPreview.length > 1 && (
                                    <div className="flex flex-wrap gap-1">
                                      {splitPreview.map((sp, spIdx) => {
                                        const isSep =
                                          sp.lines.length === 1 &&
                                          matchesDc10SeparateObdRule(
                                            sp.lines[0].materialCode,
                                            dc10SeparateSkus
                                          );
                                        return (
                                          <span
                                            key={sp.jobId}
                                            className={`px-2 py-0.5 rounded border text-[10px] font-mono-num ${
                                              isSep
                                                ? 'bg-indigo-50 border-indigo-200 text-indigo-900 font-bold'
                                                : 'bg-emerald-50 border-emerald-200 text-emerald-900'
                                            }`}
                                          >
                                            OBD {spIdx + 1}:{' '}
                                            {sp.lines
                                              .map((l) => `${l.materialCode}(${l.qty})`)
                                              .join(' + ')}{' '}
                                            {isSep ? '[Separate]' : '[Combined]'}
                                          </span>
                                        );
                                      })}
                                    </div>
                                  )}

                                  {cfg && draftCount >= 2 && (
                                    <div className="grid grid-cols-1 sm:grid-cols-2 gap-1">
                                      {o.lines.map((l) => {
                                        const assigned =
                                          cfg?.lineAssignments[l.materialNorm] || draftCount;
                                        return (
                                          <div
                                            key={`${o.jobId}_assign_${l.materialNorm}`}
                                            className="flex items-center justify-between gap-2 bg-white border border-amber-200 rounded px-2 py-1 text-[10px]"
                                          >
                                            <span className="font-mono-num font-bold text-slate-800 truncate">
                                              {l.itemNo ? `#${l.itemNo} ` : ''}
                                              {l.materialCode} ({l.qty})
                                            </span>
                                            <select
                                              aria-label={`Assign ${l.materialCode} to OBD`}
                                              value={assigned}
                                              onChange={(e) =>
                                                updateDc10LineBucket(
                                                  o,
                                                  l.materialNorm,
                                                  Number(e.target.value) || 1
                                                )
                                              }
                                              className="px-1.5 py-0.5 rounded border border-amber-400 bg-amber-50 text-amber-950 font-bold text-[10px]"
                                            >
                                              {Array.from({ length: draftCount }, (_, b) => b + 1).map(
                                                (b) => (
                                                  <option key={b} value={b}>
                                                    OBD {b}
                                                  </option>
                                                )
                                              )}
                                            </select>
                                          </div>
                                        );
                                      })}
                                    </div>
                                  )}
                                </div>
                              )}
                            </div>
                          );
                        })}
                      </div>
                    </div>
                  );
                })
              )}
            </div>
          </div>

          {skippedInBase.length > 0 && (
            <div className="p-3 rounded-lg border border-rose-200 bg-rose-50/60 space-y-1.5">
              <div className="flex items-center justify-between gap-2 text-[11px] font-bold text-rose-900">
                <span>Skipped Sales Orders ({skippedInBase.length}) — Run All me excluded</span>
              </div>
              <div className="flex flex-wrap gap-1.5 max-h-28 overflow-y-auto">
                {skippedInBase.map((sk, idx) => (
                  <div
                    key={`${sk.demandId}_${sk.salesOrder}_${idx}`}
                    className="inline-flex items-center gap-1.5 px-2 py-1 rounded bg-white border border-rose-200 text-[10.5px]"
                  >
                    <span className="font-mono-num font-bold text-slate-900">
                      {sk.vehicleNo || sk.demandId} · SO {sk.salesOrder}
                    </span>
                    <span className="text-slate-600 truncate max-w-[140px]">{sk.partyName}</span>
                    {onSetOrderSkip && (
                      <button
                        type="button"
                        onClick={() => onSetOrderSkip(sk.demandId, sk.salesOrder, false)}
                        className="px-1.5 py-0.5 rounded bg-slate-100 hover:bg-slate-200 text-slate-800 font-semibold text-[10px]"
                      >
                        Unskip
                      </button>
                    )}
                    {onRunTargetedOrder && (
                      <button
                        type="button"
                        onClick={() => {
                          onSetOrderSkip?.(sk.demandId, sk.salesOrder, false);
                          onRunTargetedOrder(sk.demandId, sk.salesOrder);
                        }}
                        className="px-1.5 py-0.5 rounded bg-indigo-700 hover:bg-indigo-800 text-white font-bold text-[10px]"
                      >
                        Retry SO
                      </button>
                    )}
                  </div>
                ))}
              </div>
            </div>
          )}

          {/* Step C: Paste Back Captured OBDs */}
          <div className="p-3.5 rounded-lg border border-emerald-200 bg-emerald-50/50 space-y-2">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="font-bold text-emerald-950 flex items-center gap-1.5">
                <ClipboardCheck className="w-4 h-4 text-emerald-700" />
                <span>Step C · Paste Back Captured OBDs (from Extension)</span>
              </div>
              {onOpenBulkObdModal && (
                <button
                  type="button"
                  onClick={() => {
                    onClose();
                    onOpenBulkObdModal();
                  }}
                  className="text-[11px] font-semibold text-emerald-800 hover:underline"
                >
                  Open Full Bulk Paste OBDs →
                </button>
              )}
            </div>
            <textarea
              value={capturedRaw}
              onChange={(e) => setCapturedRaw(e.target.value)}
              rows={2}
              placeholder="Extension se 'Copy Captured OBDs' karke yahan paste karein (e.g. DEMAND_ID [Tab] VEHICLE [Tab] SO [Tab] PNL8126xxx)"
              className="w-full px-2.5 py-1.5 text-[11px] font-mono-num border border-emerald-300 rounded-md bg-white focus:outline-none focus:ring-2 focus:ring-emerald-600"
            />
            <div className="flex flex-wrap items-center justify-between gap-2">
              <span className="text-[11px] text-slate-600">
                {parsedCaptured.length > 0
                  ? `${parsedCaptured.length} OBD line(s) detected & ready to mark punched.`
                  : 'Extension PGI ke baad OBD auto-sync karta hai (fallback ke liye paste bhi kar sakte hain).'}
              </span>
              <div className="flex flex-wrap items-center gap-2">
                <button
                  type="button"
                  disabled={demandSummaries.length === 0 && archive.length === 0 && !currentMatrix}
                  onClick={handleExportShiftSummaryCsv}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-bold text-slate-800 bg-white hover:bg-slate-100 border border-slate-300 disabled:opacity-50 rounded-md transition-colors"
                  title="Din bhar ki sabhi demands, punched qty, balance qty aur OBD numbers ka Shift Summary CSV download karein"
                >
                  <Download className="w-3.5 h-3.5 text-slate-700" />
                  Export Shift Summary (.csv)
                </button>
                <button
                  type="button"
                  disabled={parsedCaptured.length === 0 || !onApplyCapturedObds}
                  onClick={handleApplyObds}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-bold text-white bg-emerald-700 hover:bg-emerald-800 disabled:opacity-50 rounded-md"
                >
                  <CheckCircle2 className="w-3.5 h-3.5" />
                  Mark {parsedCaptured.length || ''} OBD Punched
                </button>
              </div>
            </div>
            {applyFeedback && (
              <div className="text-[11px] font-semibold text-emerald-900 bg-white border border-emerald-300 rounded px-2.5 py-1">
                {applyFeedback}
              </div>
            )}
          </div>

          {/* End-of-Shift Pending Checklist (OBD, Balance Bags & Printed Bills) */}
          <div className="border border-slate-300 rounded-lg overflow-hidden">
            <div className="px-3.5 py-2 bg-slate-900 text-white flex flex-wrap items-center justify-between gap-2">
              <div className="font-bold flex items-center gap-1.5">
                <ClipboardCheck className="w-3.5 h-3.5 text-amber-400" />
                <span>End-of-Shift Pending Checklist ({shiftChecklist.todayIso})</span>
              </div>
              <div className="flex flex-wrap items-center gap-1.5">
                <button
                  type="button"
                  onClick={() => void handleCopyShiftChecklist()}
                  disabled={shiftChecklist.items.length === 0}
                  className="inline-flex items-center gap-1 px-2 py-0.5 text-[10.5px] font-bold bg-slate-700 hover:bg-slate-600 disabled:opacity-40 text-white rounded"
                >
                  {copiedChecklist ? <Check className="w-3 h-3 text-emerald-400" /> : <Copy className="w-3 h-3" />}
                  {copiedChecklist ? 'Copied Checklist!' : 'Copy Pending Report'}
                </button>
              </div>
            </div>
            <div className="grid grid-cols-2 sm:grid-cols-5 gap-2 p-2.5 bg-slate-50 border-b border-slate-200 font-mono-num text-center">
              <div className="bg-white border border-slate-200 rounded py-1.5 px-2">
                <div className="text-sm font-bold text-amber-700">{shiftChecklist.obdPendingCount}</div>
                <div className="text-[10px] font-sans text-slate-600">OBD Pending Trucks</div>
              </div>
              <div className="bg-white border border-slate-200 rounded py-1.5 px-2">
                <div
                  className={`text-sm font-bold ${
                    shiftChecklist.tallyShortCount > 0 ? 'text-rose-700' : 'text-emerald-700'
                  }`}
                >
                  {shiftChecklist.tallyShortCount}
                </div>
                <div className="text-[10px] font-sans text-slate-600">Tally Short Trucks</div>
              </div>
              <div className="bg-white border border-slate-200 rounded py-1.5 px-2">
                <div className="text-sm font-bold text-indigo-700">{shiftChecklist.partialBalanceTotal}</div>
                <div className="text-[10px] font-sans text-slate-600">Partial Balance Bags</div>
              </div>
              <div className="bg-white border border-slate-200 rounded py-1.5 px-2">
                <div className="text-sm font-bold text-rose-700">{shiftChecklist.billPendingCount}</div>
                <div className="text-[10px] font-sans text-slate-600">OBD Done · Bill Pending</div>
              </div>
              <div className="bg-white border border-slate-200 rounded py-1.5 px-2">
                <div className="text-sm font-bold text-emerald-700">{shiftChecklist.billPrintedCount}</div>
                <div className="text-[10px] font-sans text-slate-600">Bills Printed &amp; Synced</div>
              </div>
            </div>
            <div className="max-h-48 overflow-y-auto">
              {shiftChecklist.items.length === 0 ? (
                <div className="p-3 text-center text-slate-500 text-[11px]">
                  Aaj ke liye koi pending ya printed demand record abhi nahi hai.
                </div>
              ) : (
                <table className="w-full text-[11px] border-collapse">
                  <thead>
                    <tr className="bg-slate-100 border-b border-slate-200 text-left text-slate-700">
                      <th className="px-2.5 py-1.5">Demand / Truck</th>
                      <th className="px-2.5 py-1.5">Party</th>
                      <th className="px-2.5 py-1.5">Truck Tally (Ordered/Punched)</th>
                      <th className="px-2.5 py-1.5">OBD / Balance</th>
                      <th className="px-2.5 py-1.5">Bill Print Status</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-200 bg-white">
                    {shiftChecklist.items.map((item) => (
                      <tr key={item.demandId}>
                        <td className="px-2.5 py-1.5 font-mono-num">
                          <span className="font-bold text-slate-900">{item.vehicleNo}</span>{' '}
                          <span className="text-[10px] text-slate-500">{item.demandId}</span>
                        </td>
                        <td className="px-2.5 py-1.5 text-slate-700 max-w-[160px] truncate" title={item.partyName}>
                          {item.partyName}
                        </td>
                        <td className="px-2.5 py-1.5 font-mono-num whitespace-nowrap">
                          {item.tallyStatus === 'MATCH' ? (
                            <span className="px-1.5 py-0.5 rounded bg-emerald-100 text-emerald-900 text-[10px] font-bold">
                              ✓ Tally OK · {item.punchedBags}/{item.totalBags}
                            </span>
                          ) : item.tallyStatus === 'SHORT' ? (
                            <span className="px-1.5 py-0.5 rounded bg-amber-100 text-amber-900 text-[10px] font-bold">
                              ⚠ Short -{item.shortBags} ({item.punchedBags}/{item.totalBags})
                            </span>
                          ) : (
                            <span className="px-1.5 py-0.5 rounded bg-slate-100 text-slate-600 text-[10px]">
                              0/{item.totalBags} CS
                            </span>
                          )}
                        </td>
                        <td className="px-2.5 py-1.5 font-mono-num">
                          {item.obdNos.length > 0 ? (
                            <span className="text-emerald-800 font-semibold">{item.obdNos.join(', ')}</span>
                          ) : (
                            <span className="text-amber-800 font-bold">{item.obdState}</span>
                          )}
                          {item.balanceBags > 0 && (
                            <span className="ml-1.5 px-1 py-0.5 rounded bg-amber-100 text-amber-900 text-[9.5px] font-bold">
                              BAL {item.balanceBags}
                            </span>
                          )}
                        </td>
                        <td className="px-2.5 py-1.5 font-mono-num">
                          {item.billState === 'PRINTED' ? (
                            <span className="px-1.5 py-0.5 rounded bg-emerald-100 text-emerald-900 text-[10px] font-bold">
                              ✓ {item.billNos.join(', ')}
                            </span>
                          ) : item.billState === 'BILL_PENDING' ? (
                            <span className="px-1.5 py-0.5 rounded bg-rose-100 text-rose-900 text-[10px] font-bold">
                              Bill Print Pending
                            </span>
                          ) : (
                            <span className="px-1.5 py-0.5 rounded bg-slate-100 text-slate-600 text-[10px]">
                              Waiting OBD
                            </span>
                          )}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              )}
            </div>
          </div>
            </>
          )}
        </div>
      </div>
    </div>
  );
};
